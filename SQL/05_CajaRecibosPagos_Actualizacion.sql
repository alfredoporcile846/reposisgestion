SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO
CREATE OR ALTER PROCEDURE dbo.sp_caja_registrar_componentes
    @Origen varchar(32), @Id int, @Fecha datetime,
    @Numero nvarchar(100), @Concepto nvarchar(200),
    @Flato int, @Anulado bit,
    @Efectivo decimal(19,4), @Terceros decimal(19,4),
    @Propios decimal(19,4), @Banco decimal(19,4)
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    SET ANSI_WARNINGS ON;
    SET ARITHABORT ON;
    SET NUMERIC_ROUNDABORT OFF;

    IF @Flato IS NULL OR @Flato NOT IN (0,1) OR @Fecha IS NULL
        THROW 50012, 'Fecha o flato invalido para Caja.', 1;
    IF @Origen NOT IN ('Recibo','OrdenPago')
        THROW 50013, 'Origen invalido para Caja.', 1;

    -- Called from the source trigger, under the source row transaction lock.
    DECLARE @Actual TABLE (Medio varchar(32), Importe decimal(19,4));
    INSERT @Actual VALUES ('Efectivo',@Efectivo),('ChequesTerceros',@Terceros),
                          ('ChequesPropios',@Propios),('Bancos',@Banco);
    IF EXISTS (SELECT 1 FROM @Actual WHERE Importe < 0 OR Importe IS NULL)
        THROW 50014, 'Importes invalidos para Caja.', 1;

    IF @Anulado = 0 AND NOT EXISTS (
        SELECT Medio, Importe FROM @Actual WHERE Importe > 0
        EXCEPT
        SELECT m.MedioFinanciero, m.Entrada + m.Salida
        FROM dbo.CajaMovimiento m
        WHERE m.Origen=@Origen AND m.IdComprobante=@Id AND m.IdMovimientoOriginal IS NULL
          AND m.FechaEfectiva=CONVERT(datetime2(0),@Fecha) AND m.flato=@Flato
          AND NOT EXISTS (SELECT 1 FROM dbo.CajaMovimiento r WHERE r.IdMovimientoOriginal=m.IdMovimiento)
    ) AND NOT EXISTS (
        SELECT m.MedioFinanciero,m.Entrada+m.Salida FROM dbo.CajaMovimiento m
        WHERE m.Origen=@Origen AND m.IdComprobante=@Id AND m.IdMovimientoOriginal IS NULL
          AND NOT EXISTS (SELECT 1 FROM dbo.CajaMovimiento r WHERE r.IdMovimientoOriginal=m.IdMovimiento)
        EXCEPT SELECT Medio,Importe FROM @Actual WHERE Importe>0
    )
        RETURN;

    INSERT dbo.CajaMovimiento (FechaEfectiva,Origen,IdComprobante,NumeroComprobante,
        Concepto,TipoEvento,Renglon,MedioFinanciero,Entrada,Salida,IdMovimientoOriginal,flato)
    SELECT SYSDATETIME(),m.Origen,m.IdComprobante,m.NumeroComprobante,
           N'Reversion de '+m.Concepto,'Reversion',m.Renglon,m.MedioFinanciero,
           m.Salida,m.Entrada,m.IdMovimiento,m.flato
    FROM dbo.CajaMovimiento m
    WHERE m.Origen=@Origen AND m.IdComprobante=@Id AND m.IdMovimientoOriginal IS NULL
      AND NOT EXISTS (SELECT 1 FROM dbo.CajaMovimiento r WHERE r.IdMovimientoOriginal=m.IdMovimiento);

    IF @Anulado=1 RETURN;
    DECLARE @Base int=COALESCE((SELECT MAX(Renglon) FROM dbo.CajaMovimiento
                               WHERE Origen=@Origen AND IdComprobante=@Id),0);
    INSERT dbo.CajaMovimiento (FechaEfectiva,Origen,IdComprobante,NumeroComprobante,
        Concepto,TipoEvento,Renglon,MedioFinanciero,Entrada,Salida,flato)
    SELECT @Fecha,@Origen,@Id,@Numero,@Concepto,'Registro',
           @Base+CONVERT(int,ROW_NUMBER() OVER(ORDER BY Medio)),Medio,
           CASE WHEN @Origen='Recibo' THEN Importe ELSE 0 END,
           CASE WHEN @Origen='OrdenPago' THEN Importe ELSE 0 END,@Flato
    FROM @Actual WHERE Importe>0;
END;
GO

CREATE OR ALTER TRIGGER dbo.tr_Ctacte_CajaRecibos ON dbo.Ctacte
AFTER INSERT,UPDATE
AS
BEGIN
    SET NOCOUNT ON;
    IF EXISTS (
        SELECT 1 FROM inserted i JOIN deleted d ON d.id=i.id
        JOIN dbo.ChequexReci c WITH (UPDLOCK,HOLDLOCK) ON c.IDrecibo=i.id
        WHERE i.Tipo=7 AND EXISTS (
            SELECT i.Anulado,i.EFECTIVO,i.CHEQUES,i.BANCOENT,i.Fecha,i.flato
            EXCEPT
            SELECT d.Anulado,d.EFECTIVO,d.CHEQUES,d.BANCOENT,d.Fecha,d.flato
        ) AND (c.Utilizado='S' OR c.Rechazado=1
            OR EXISTS(SELECT 1 FROM dbo.Chequexreciprov p WHERE p.Idcheque=c.ID AND p.Tipo='Terceros')
            OR EXISTS(SELECT 1 FROM dbo.OperacionesBancarias b WHERE b.idcheque=c.ID AND b.DepExt='DE'))
    )
        THROW 50015, 'El recibo tiene cheques afectados por operaciones de salida.', 1;

    DECLARE @id int,@fecha datetime,@numero nvarchar(100),@flato int,@anulado bit,
            @ef decimal(19,4),@ch decimal(19,4),@bco decimal(19,4);
    DECLARE recibos CURSOR LOCAL FAST_FORWARD FOR
        SELECT id,Fecha,COALESCE(NroCompbte,N''),flato,Anulado,
               COALESCE(EFECTIVO,0),COALESCE(CHEQUES,0),COALESCE(BANCOENT,0)
        FROM inserted WHERE Tipo=7;
    OPEN recibos;
    FETCH NEXT FROM recibos INTO @id,@fecha,@numero,@flato,@anulado,@ef,@ch,@bco;
    WHILE @@FETCH_STATUS=0
    BEGIN
        EXEC dbo.sp_caja_registrar_componentes 'Recibo',@id,@fecha,@numero,N'Recibo',
             @flato,@anulado,@ef,@ch,0,@bco;
        FETCH NEXT FROM recibos INTO @id,@fecha,@numero,@flato,@anulado,@ef,@ch,@bco;
    END;
    CLOSE recibos;
    DEALLOCATE recibos;
END;
GO
CREATE OR ALTER TRIGGER dbo.tr_Altas_CajaPagos ON dbo.altas_de_datos
AFTER INSERT,UPDATE
AS
BEGIN
    SET NOCOUNT ON;
    DECLARE @id int,@fecha datetime,@numero nvarchar(100),@flato int,@anulado bit,
            @ef decimal(19,4),@ter decimal(19,4),@pro decimal(19,4),@bco decimal(19,4);
    IF EXISTS(SELECT 1 FROM inserted WHERE Tipo=7 AND
        ABS(COALESCE(CHEQUES,0)-COALESCE(ChequesPropios,0)-COALESCE(ChequesTerceros,0))>0.0001)
        THROW 50016, 'El total de cheques de la orden no coincide con sus componentes.',1;
    DECLARE pagos CURSOR LOCAL FAST_FORWARD FOR
        SELECT ID,Fecha,COALESCE(NUMERO,N''),flato,Anulado,COALESCE(EFECTIVO,0),
               COALESCE(ChequesTerceros,0),COALESCE(ChequesPropios,0),COALESCE(EntBanco,0)
        FROM inserted WHERE Tipo=7;
    OPEN pagos;
    FETCH NEXT FROM pagos INTO @id,@fecha,@numero,@flato,@anulado,@ef,@ter,@pro,@bco;
    WHILE @@FETCH_STATUS=0
    BEGIN
        EXEC dbo.sp_caja_registrar_componentes 'OrdenPago',@id,@fecha,@numero,N'Orden de pago',
             @flato,@anulado,@ef,@ter,@pro,@bco;
        FETCH NEXT FROM pagos INTO @id,@fecha,@numero,@flato,@anulado,@ef,@ter,@pro,@bco;
    END;
    CLOSE pagos;
    DEALLOCATE pagos;
END;
GO
CREATE OR ALTER PROCEDURE dbo.sp_caja_validar_recibo
    @IdRecibo int
AS
BEGIN
    SET NOCOUNT ON;
    IF EXISTS (
        SELECT 1 FROM dbo.Ctacte r
        OUTER APPLY (
            SELECT SUM(CONVERT(decimal(19,4),c.Importe)) AS Total
            FROM dbo.ChequexReci c WHERE c.IDrecibo=r.id
        ) ch
        WHERE r.id=@IdRecibo AND r.Tipo=7 AND r.Anulado=0
          AND ABS(COALESCE(r.CHEQUES,0)-COALESCE(ch.Total,0))>0.0001
    )
        THROW 50021,'Los cheques del recibo no coinciden con el total de cabecera.',1;
END;
GO

