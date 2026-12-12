-- Consultas de solo lectura. Ejecutar el archivo completo en BDSISGestion.
SET XACT_ABORT ON;
IF DB_NAME() <> N'BDSISGestion' OR OBJECT_ID(N'dbo.ChequexReci', N'U') IS NULL
   OR OBJECT_ID(N'dbo.Cheq_Mov', N'U') IS NULL OR OBJECT_ID(N'dbo.Cheq_Estados', N'U') IS NULL
   OR OBJECT_ID(N'dbo.Ctacte', N'U') IS NULL
BEGIN
    THROW 51000, N'Seleccione BDSISGestion con las tablas del circuito de cheques.', 1;
END;
BEGIN TRY
    BEGIN TRANSACTION;
    EXEC(N'CREATE OR ALTER VIEW dbo.v_Cheques_EstadoActual AS
    SELECT c.Id AS IdCheque, c.Tipo, c.NroInterno, c.Banco, c.NroCheque, c.Importe,
           c.Fecha, c.FechaPagDif, c.FechaRecibo, c.NroReci, c.NroSuc, c.IDrecibo,
           c.Cliente, c.Cuit, c.CargaInicial, c.Utilizado, c.flato, c.AQuien, c.FechaSalida,
           m.Id AS IdUltimoMovimiento, m.TipoCheq, m.Fec_mov AS FechaUltimoMovimiento,
           m.IdOperacion, m.IdEstado,
           CONVERT(bit, CASE WHEN m.IdEstado = 1 AND c.Utilizado = N''N''
                                  AND ISNULL(c.Rechazado, 0) = 0 THEN 1 ELSE 0 END) AS CarteraDisponible,
           CASE WHEN m.Id IS NULL THEN N''Sin movimiento''
                WHEN m.IdEstado = 1 AND (ISNULL(c.Utilizado, N'''') <> N''N'' OR c.Rechazado = 1)
                     THEN N''Cartera: disponibilidad inconsistente''
                WHEN m.IdEstado = 1 THEN N''En cartera''
                WHEN m.IdEstado = 2 THEN N''Depositado pendiente de acreditación''
                WHEN m.IdEstado = 3 THEN N''Acreditado en banco''
                WHEN m.IdEstado = 4 THEN N''Cheque rechazado''
                WHEN m.IdEstado = 5 THEN N''Endosado a proveedor''
                ELSE COALESCE(e.Descripcion, N''Estado no identificado'') END AS EstadoActual
    FROM dbo.ChequexReci c
    OUTER APPLY (
        SELECT TOP (1) Id, TipoCheq, Fec_mov, IdOperacion, IdEstado
        FROM dbo.Cheq_Mov WHERE IdCheque = c.Id ORDER BY Id DESC
    ) m
    LEFT JOIN dbo.Cheq_Estados e ON e.Id = m.IdEstado;');

    EXEC(N'CREATE OR ALTER PROCEDURE dbo.sp_Cheques_Consultar
          @Flato int, @Desde date = NULL, @Hasta date = NULL, @Diferida date = NULL,
          @Cuit nvarchar(50) = NULL, @Banco nvarchar(50) = NULL, @Cheque nvarchar(30) = NULL,
          @Interno int = NULL, @Importe money = NULL, @Tipo nvarchar(50) = NULL,
          @Estado int = NULL, @Cliente nvarchar(80) = NULL,
          @IngresoDesde date = NULL, @IngresoHasta date = NULL, @SoloDisponible bit = 0
    AS
    BEGIN
        SET NOCOUNT ON;
        SELECT v.* FROM dbo.v_Cheques_EstadoActual v
        WHERE v.flato = @Flato
          AND (@Desde IS NULL OR v.Fecha >= @Desde)
          AND (@Hasta IS NULL OR v.Fecha < DATEADD(day, 1, CONVERT(datetime, @Hasta)))
          AND (@Diferida IS NULL OR (v.FechaPagDif >= @Diferida
                               AND v.FechaPagDif < DATEADD(day, 1, CONVERT(datetime, @Diferida))))
          AND (@Cuit IS NULL OR v.Cuit LIKE @Cuit)
          AND (@Banco IS NULL OR v.Banco LIKE @Banco)
          AND (@Cheque IS NULL OR v.NroCheque LIKE @Cheque)
          AND (@Interno IS NULL OR v.NroInterno = @Interno)
          AND (@Importe IS NULL OR v.Importe = @Importe)
          AND (@Tipo IS NULL OR v.Tipo = @Tipo)
          AND (@Estado IS NULL OR v.IdEstado = @Estado
               OR (@Estado = -1 AND v.IdUltimoMovimiento IS NULL))
          AND (@SoloDisponible = 0 OR v.CarteraDisponible = 1)
          AND (@Cliente IS NULL OR v.Cliente LIKE @Cliente)
          AND (@IngresoDesde IS NULL OR v.FechaRecibo >= @IngresoDesde)
          AND (@IngresoHasta IS NULL OR v.FechaRecibo < DATEADD(day, 1, CONVERT(datetime, @IngresoHasta)))
        ORDER BY v.Fecha, v.IdCheque;
    END;');

    EXEC(N'CREATE OR ALTER PROCEDURE dbo.sp_Cheques_Historial @IdCheque int, @Flato int
    AS
    BEGIN
        SET NOCOUNT ON;
        SELECT m.Id AS IdMovimiento, m.Fec_mov AS FechaMovimiento, m.IdEstado,
               COALESCE(e.Descripcion, N''Estado no identificado'') AS Estado, m.IdOperacion,
               CASE WHEN banco.id IS NOT NULL THEN banco.NroBoleta
                    WHEN rc.Id IS NOT NULL
                     AND NULLIF(LTRIM(RTRIM(c.NroReci)), N'''') IS NOT NULL
                    THEN N''RC '' + COALESCE(NULLIF(c.NroSuc, N'''') + N''-'', N'''') + c.NroReci END AS Comprobante,
               rc.Id AS IdRecibo,
               CASE WHEN rc.Id IS NOT NULL THEN N''Ingreso por recibo''
                    WHEN banco.DepExt=N''DE'' THEN N''Deposito bancario''
                    WHEN banco.DepExt=N''AC'' THEN N''Acreditacion bancaria'' END AS Operacion
        FROM dbo.Cheq_Mov m
        INNER JOIN dbo.ChequexReci c ON c.Id = m.IdCheque AND c.flato = @Flato
        LEFT JOIN dbo.Cheq_Estados e ON e.Id = m.IdEstado
        LEFT JOIN dbo.Ctacte rc ON m.IdEstado = 1 AND rc.Id = m.IdOperacion
                               AND rc.Id = c.IDrecibo AND rc.Tipo = 7 AND rc.flato = c.flato
        LEFT JOIN dbo.OperacionesBancarias banco ON banco.id=m.IdOperacion AND banco.idcheque=c.Id
             AND banco.flato=c.flato AND ((m.IdEstado=2 AND banco.DepExt=N''DE'')
                                      OR (m.IdEstado=3 AND banco.DepExt=N''AC''))
        WHERE m.IdCheque = @IdCheque
        ORDER BY m.Id;
    END;');

    -- Reutilizar un indice activo que cubra las columnas y permita recorrer por Id.
    IF NOT EXISTS (
        SELECT 1 FROM sys.indexes i
        JOIN sys.index_columns a ON a.object_id=i.object_id AND a.index_id=i.index_id AND a.key_ordinal=1
        JOIN sys.index_columns b ON b.object_id=i.object_id AND b.index_id=i.index_id AND b.key_ordinal=2
        WHERE i.object_id=OBJECT_ID(N'dbo.Cheq_Mov') AND i.is_disabled=0 AND i.has_filter=0
          AND COL_NAME(i.object_id,a.column_id)=N'IdCheque' AND COL_NAME(i.object_id,b.column_id)=N'Id'
          AND 4=(SELECT COUNT(*) FROM sys.index_columns x
                 WHERE x.object_id=i.object_id AND x.index_id=i.index_id AND x.column_id>0
                   AND COL_NAME(x.object_id,x.column_id) IN (N'IdEstado',N'Fec_mov',N'IdOperacion',N'TipoCheq'))
    )
    AND NOT EXISTS (SELECT 1 FROM sys.indexes WHERE object_id=OBJECT_ID(N'dbo.Cheq_Mov') AND name=N'IX_Cheq_Mov_Ultimo')
        CREATE INDEX IX_Cheq_Mov_Ultimo ON dbo.Cheq_Mov (IdCheque, Id DESC)
        INCLUDE (IdEstado, Fec_mov, IdOperacion, TipoCheq);

    -- Validar cardinalidad y visibilidad de los registros sin historial.
    IF EXISTS (SELECT IdCheque FROM dbo.v_Cheques_EstadoActual GROUP BY IdCheque HAVING COUNT(*) > 1)
        THROW 51001, N'La vista devolvio cheques duplicados.', 1;
    SELECT COUNT(*) AS Cheques, COUNT(*) - COUNT(IdUltimoMovimiento) AS SinMovimiento
    FROM dbo.v_Cheques_EstadoActual;
    COMMIT TRANSACTION;
END TRY
BEGIN CATCH
    IF XACT_STATE() <> 0 ROLLBACK TRANSACTION;
    THROW;
END CATCH;
