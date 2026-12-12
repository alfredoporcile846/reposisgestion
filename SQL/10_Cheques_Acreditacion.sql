-- Instalar después de 08_Cheques_Consultas.sql y antes del nuevo extracto.
SET XACT_ABORT ON;
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
IF DB_NAME() <> N'BDSISGestion' OR OBJECT_ID(N'dbo.v_Cheques_EstadoActual', N'V') IS NULL
    THROW 51200, 'Seleccione BDSISGestion e instale las consultas de cheques.', 1;
IF NOT EXISTS (SELECT 1 FROM dbo.Cheq_Estados WHERE Id=2)
   OR NOT EXISTS (SELECT 1 FROM dbo.Cheq_Estados WHERE Id=3)
    THROW 51201, 'Faltan estados de deposito o acreditacion.', 1;

BEGIN TRY
    BEGIN TRANSACTION;
    IF COL_LENGTH(N'dbo.OperacionesBancarias',N'IdDepositoOrigen') IS NULL
    BEGIN
        IF EXISTS (SELECT 1 FROM dbo.OperacionesBancarias WHERE DepExt=N'AC')
            THROW 51202, 'El codigo AC ya esta en uso. Revise su significado.', 1;
        ALTER TABLE dbo.OperacionesBancarias ADD IdDepositoOrigen int NULL;
    END;
    IF COL_LENGTH(N'dbo.OperacionesBancarias',N'ReferenciaAcreditacion') IS NULL
        ALTER TABLE dbo.OperacionesBancarias ADD ReferenciaAcreditacion nvarchar(100) NULL;
    IF COL_LENGTH(N'dbo.OperacionesBancarias',N'ObservacionAcreditacion') IS NULL
        ALTER TABLE dbo.OperacionesBancarias ADD ObservacionAcreditacion nvarchar(250) NULL;
    IF COL_LENGTH(N'dbo.OperacionesBancarias',N'UsuarioAcreditacion') IS NULL
        ALTER TABLE dbo.OperacionesBancarias ADD UsuarioAcreditacion nvarchar(128) NULL;
    IF COL_LENGTH(N'dbo.OperacionesBancarias',N'FechaRegistroAcreditacion') IS NULL
        ALTER TABLE dbo.OperacionesBancarias ADD FechaRegistroAcreditacion datetime2(0) NULL;

    EXEC(N'CREATE OR ALTER TRIGGER dbo.tr_OperacionesBancarias_EstadoCheque
    ON dbo.OperacionesBancarias AFTER INSERT, UPDATE, DELETE AS
    BEGIN
        SET NOCOUNT ON;
        IF EXISTS (SELECT 1 FROM deleted d
                   WHERE d.DepExt=N''AC'' OR (d.DepExt=N''DE'' AND ISNULL(d.ImpCheque,0)>0
                   AND EXISTS (SELECT 1 FROM dbo.Cheq_Mov m WHERE m.IdCheque=d.idcheque
                               AND m.IdEstado=2 AND m.IdOperacion=d.id)))
            THROW 51203, ''El movimiento de cheque requiere una reversion documentada.'', 1;

        IF EXISTS (
            SELECT i.idcheque FROM inserted i
            WHERE i.DepExt=N''DE'' AND ISNULL(i.ImpCheque,0)>0
            GROUP BY i.idcheque HAVING COUNT(*)>1
        )
            THROW 51204, ''El cheque se repite en el deposito.'',1;

        -- El bloqueo por cheque serializa depósitos y acreditaciones concurrentes.
        IF EXISTS (
            SELECT 1 FROM inserted i
            LEFT JOIN dbo.ChequexReci c WITH (UPDLOCK,HOLDLOCK) ON c.ID=i.idcheque
            OUTER APPLY (SELECT TOP (1) IdEstado FROM dbo.Cheq_Mov
                         WHERE IdCheque=c.ID ORDER BY Id DESC) m
            WHERE i.DepExt=N''DE'' AND ISNULL(i.ImpCheque,0)>0
              AND (c.ID IS NULL OR ISNULL(m.IdEstado,0)<>1 OR ISNULL(c.Utilizado,N'''')<>N''N''
                   OR ISNULL(c.Rechazado,0)=1 OR c.Tipo IS NULL OR c.Tipo NOT IN (N''Tercero'',N''Echeq'')
                   OR i.flato IS NULL OR c.flato IS NULL OR c.flato<>i.flato
                   OR i.FechaOperacion IS NULL OR c.Importe IS NULL
                   OR CONVERT(money,i.ImpCheque)<>c.Importe
                   OR NOT EXISTS (SELECT 1 FROM dbo.CuentasBancarias a
                                  WHERE a.Codigo=i.IDcta AND a.CodigoBanco=i.IDbco))
        )
            THROW 51205, ''El cheque no esta disponible o el deposito no coincide con sus datos.'',1;

        INSERT dbo.Cheq_Mov (IdCheque,TipoCheq,Fec_mov,IdOperacion,IdEstado)
        SELECT c.ID,CASE c.Tipo WHEN N''Tercero'' THEN 1 ELSE 2 END,i.FechaOperacion,i.id,2
        FROM inserted i JOIN dbo.ChequexReci c ON c.ID=i.idcheque
        WHERE i.DepExt=N''DE'' AND ISNULL(i.ImpCheque,0)>0;
    END;');

    EXEC(N'CREATE OR ALTER PROCEDURE dbo.sp_Cheques_PendientesAcreditacion
        @Banco int,@Cuenta int,@Flato int,@Desde date=NULL,@Hasta date=NULL,
        @Tipo nvarchar(50)=NULL,@Boleta nvarchar(50)=NULL,@Cheque nvarchar(30)=NULL,@Interno int=NULL
    AS
    BEGIN
        SET NOCOUNT ON;
        SELECT c.IdCheque,d.id AS IdDeposito,c.NroInterno,c.Tipo,c.Cliente,c.Banco,c.NroCheque,c.Fecha,c.FechaPagDif,
               d.FechaOperacion AS FechaDeposito,d.NroBoleta,d.BancoOperacion,
               a.NumeroDeCuenta AS Cuenta,c.Importe,DATEDIFF(day,d.FechaOperacion,GETDATE()) AS Dias
        FROM dbo.v_Cheques_EstadoActual c
        JOIN dbo.OperacionesBancarias d ON d.id=c.IdOperacion AND d.DepExt=N''DE''
            AND d.idcheque=c.IdCheque AND d.flato=c.flato AND CONVERT(money,d.ImpCheque)=c.Importe
        JOIN dbo.CuentasBancarias a ON a.Codigo=d.IDcta AND a.CodigoBanco=d.IDbco
        WHERE c.IdEstado=2 AND c.flato=@Flato AND d.IDbco=@Banco AND d.IDcta=@Cuenta
          AND (@Desde IS NULL OR d.FechaOperacion>=@Desde)
          AND (@Hasta IS NULL OR d.FechaOperacion<DATEADD(day,1,CONVERT(datetime,@Hasta)))
          AND (@Tipo IS NULL OR c.Tipo=@Tipo) AND (@Boleta IS NULL OR d.NroBoleta=@Boleta)
          AND (@Cheque IS NULL OR c.NroCheque=@Cheque) AND (@Interno IS NULL OR c.NroInterno=@Interno)
        ORDER BY d.FechaOperacion,d.id;
    END;');

    EXEC(N'CREATE OR ALTER PROCEDURE dbo.sp_Cheques_Acreditar
        @Banco int,@Cuenta int,@Flato int,@Fecha date,@Seleccion nvarchar(max),
        @Referencia nvarchar(100)=NULL,@Observacion nvarchar(250)=NULL,@Usuario nvarchar(128)=NULL
    AS
    BEGIN
        SET NOCOUNT ON;
        SET XACT_ABORT ON;
        SET ANSI_WARNINGS ON;
        SET ARITHABORT ON;
        SET NUMERIC_ROUNDABORT OFF;
        IF @Fecha IS NULL OR @Fecha>CONVERT(date,GETDATE()) OR @Flato IS NULL OR @Flato NOT IN (0,1)
            THROW 51206, ''Fecha o circuito de acreditacion invalido.'',1;
        DECLARE @Xml xml=CONVERT(xml,@Seleccion);
        DECLARE @Elegidos table (IdCheque int PRIMARY KEY,IdDeposito int UNIQUE);
        INSERT @Elegidos SELECT x.n.value(''@c'',''int''),x.n.value(''@d'',''int'')
        FROM @Xml.nodes(''/seleccion/item'') x(n);
        IF NOT EXISTS (SELECT 1 FROM @Elegidos) THROW 51207,''Seleccione al menos un cheque.'',1;
        DECLARE @Altas table (IdOperacion int,IdCheque int PRIMARY KEY);
        BEGIN TRY
            BEGIN TRANSACTION;
            IF NOT EXISTS (SELECT 1 FROM dbo.CuentasBancarias WITH (HOLDLOCK) WHERE Codigo=@Cuenta AND CodigoBanco=@Banco)
                THROW 51208,''La cuenta no corresponde al banco.'',1;
            IF EXISTS (
                SELECT 1 FROM @Elegidos e
                LEFT JOIN dbo.ChequexReci c WITH (UPDLOCK,HOLDLOCK) ON c.ID=e.IdCheque
                LEFT JOIN dbo.OperacionesBancarias d ON d.id=e.IdDeposito
                      AND d.DepExt=N''DE'' AND d.idcheque=c.ID AND d.IDbco=@Banco AND d.IDcta=@Cuenta AND d.flato=@Flato
                OUTER APPLY (SELECT TOP (1) IdEstado,IdOperacion FROM dbo.Cheq_Mov
                             WHERE IdCheque=c.ID ORDER BY Id DESC) m
                WHERE c.ID IS NULL OR c.flato IS NULL OR c.flato<>@Flato
                  OR c.Tipo IS NULL OR c.Tipo NOT IN(N''Tercero'',N''Echeq'') OR ISNULL(c.Rechazado,0)=1
                  OR d.id IS NULL OR d.FechaOperacion IS NULL OR CONVERT(date,d.FechaOperacion)>@Fecha
                  OR c.Importe IS NULL OR c.Importe<=0 OR ISNULL(CONVERT(money,d.ImpCheque),0)<>c.Importe
                  OR ISNULL(m.IdEstado,0)<>2 OR ISNULL(m.IdOperacion,0)<>d.id
                  OR EXISTS (SELECT 1 FROM dbo.OperacionesBancarias ac WHERE ac.DepExt=N''AC'' AND ac.idcheque=e.IdCheque)
            )
                THROW 51209,''Uno o mas cheques dejaron de estar pendientes o el deposito no coincide.'',1;
            INSERT dbo.OperacionesBancarias (DepExt,FechaOperacion,BancoOperacion,Cuenta,NroBoleta,NroCheque,
                FechaCheque,FechaPagDif,BancoCheque,ImpCheque,ImpEfectivo,IDbco,IDcta,idcheque,NroInterno,flato,
                IdDepositoOrigen,ReferenciaAcreditacion,ObservacionAcreditacion,UsuarioAcreditacion,FechaRegistroAcreditacion)
            OUTPUT inserted.id,inserted.idcheque INTO @Altas
            SELECT N''AC'',@Fecha,d.BancoOperacion,d.Cuenta,d.NroBoleta,c.NroCheque,c.Fecha,c.FechaPagDif,c.Banco,
                c.Importe,0,@Banco,@Cuenta,c.ID,c.NroInterno,@Flato,d.id,@Referencia,@Observacion,
                COALESCE(NULLIF(@Usuario,N''''),ORIGINAL_LOGIN()),SYSDATETIME()
            FROM @Elegidos e JOIN dbo.ChequexReci c ON c.ID=e.IdCheque
            JOIN dbo.OperacionesBancarias d ON d.id=e.IdDeposito;
            INSERT dbo.Cheq_Mov (IdCheque,TipoCheq,Fec_mov,IdOperacion,IdEstado)
            SELECT c.ID,CASE c.Tipo WHEN N''Tercero'' THEN 1 ELSE 2 END,@Fecha,a.IdOperacion,3
            FROM @Altas a JOIN dbo.ChequexReci c ON c.ID=a.IdCheque;
            UPDATE c SET Utilizado=N''S'' FROM dbo.ChequexReci c JOIN @Altas a ON a.IdCheque=c.ID;
            COMMIT TRANSACTION;
        END TRY
        BEGIN CATCH
            IF XACT_STATE()<>0 ROLLBACK TRANSACTION;
            THROW;
        END CATCH;
    END;');

    -- Revisar manualmente depósitos anteriores sin un movimiento verificable.
    SELECT d.id AS DepositoSinHistorial,d.idcheque FROM dbo.OperacionesBancarias d
    WHERE d.DepExt=N'DE' AND ISNULL(d.ImpCheque,0)>0
      AND NOT EXISTS (SELECT 1 FROM dbo.Cheq_Mov m WHERE m.IdCheque=d.idcheque AND m.IdEstado=2 AND m.IdOperacion=d.id);
    COMMIT TRANSACTION;
END TRY
BEGIN CATCH
    IF XACT_STATE()<>0 ROLLBACK TRANSACTION;
    THROW;
END CATCH;
