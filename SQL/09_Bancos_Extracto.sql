-- Extracto de fondos acreditados. Instalar después de los scripts 10 y 11.
SET XACT_ABORT ON;
IF DB_NAME() <> N'BDSISGestion' OR OBJECT_ID(N'dbo.OperacionesBancarias', N'U') IS NULL
   OR OBJECT_ID(N'dbo.Ctacte', N'U') IS NULL OR OBJECT_ID(N'dbo.altas_de_datos', N'U') IS NULL
   OR OBJECT_ID(N'dbo.ChequexReci', N'U') IS NULL
   OR COL_LENGTH(N'dbo.OperacionesBancarias',N'IdDepositoOrigen') IS NULL
   OR COL_LENGTH(N'dbo.OperacionesBancarias',N'EsDebitoGasto') IS NULL
BEGIN
    THROW 51010, N'Seleccione BDSISGestion con las tablas del extracto bancario.', 1;
END;

BEGIN TRY
    BEGIN TRANSACTION;
    EXEC(N'CREATE OR ALTER PROCEDURE dbo.sp_Bancos_Extracto
    @Banco int, @Cuenta int, @Flato int, @Desde date, @Hasta date
AS
BEGIN
    SET NOCOUNT ON;
    IF @Banco IS NULL OR @Cuenta IS NULL OR @Banco <= 0 OR @Cuenta <= 0
       OR @Flato IS NULL OR @Desde IS NULL OR @Hasta IS NULL OR @Desde > @Hasta
        THROW 51011, N''Seleccione banco, cuenta y un periodo valido.'', 1;

    -- Usar los importes de cada operacion. Un recibo mixto solo aporta su parte bancaria.
    SELECT ob.id, ob.FechaOperacion, ob.DepExt, ob.idop, ob.idcheque,
           CASE WHEN rc.flato = @Flato THEN rc.Id WHEN op.FLATO = @Flato THEN op.ID END AS IdComprobante,
           CASE WHEN rc.flato = @Flato THEN N''RC'' WHEN op.FLATO = @Flato THEN N''OP'' END AS TipoComprobante,
           CASE WHEN f.Flato IS NULL OR ob.FechaOperacion IS NULL THEN N''Operacion sin imputacion verificable''
                WHEN ob.DepExt = N''RC'' THEN N''Cobranza bancaria''
                WHEN ob.DepExt = N''OP'' AND NULLIF(LTRIM(RTRIM(ob.NroCheque)), N'''') IS NOT NULL THEN N''Pago con cheque propio''
                WHEN ob.DepExt = N''OP'' THEN N''Pago bancario a proveedor''
                WHEN ob.DepExt = N''Ex'' THEN N''Extraccion bancaria''
                WHEN ob.DepExt = N''G'' AND ob.EsDebitoGasto=1 THEN N''Débito bancario por gastos''
                WHEN ob.DepExt = N''G'' THEN N''Gastos y comisiones bancarias''
                WHEN ob.DepExt = N''DE'' THEN N''Deposito de efectivo''
                WHEN ob.DepExt = N''AC'' AND c.Tipo = N''Echeq'' THEN N''Acreditacion de ECHEQ''
                WHEN ob.DepExt = N''AC'' THEN N''Acreditacion de cheque de terceros''
                ELSE CONCAT(N''Codigo no clasificado: '', COALESCE(ob.DepExt, N''(nulo)'')) END AS Concepto,
           CASE WHEN rc.NroCompbte IS NOT NULL THEN
                     N''RC '' + COALESCE(NULLIF(CONVERT(nvarchar(20), rc.Nrosuc), N'''') + N''-'', N'''') + CONVERT(nvarchar(25), rc.NroCompbte)
                WHEN op.NUMERO IS NOT NULL THEN
                     N''OP '' + COALESCE(NULLIF(CONVERT(nvarchar(20), op.NROSUC), N'''') + N''-'', N'''') + CONVERT(nvarchar(25), op.NUMERO) END AS Comprobante,
           COALESCE(rc.Nombre, op.RAZONSOCIAL, NULLIF(ob.NroCheque, N'''')) AS Detalle,
           CASE WHEN ob.DepExt=N''AC'' AND NULLIF(ob.ReferenciaAcreditacion,N'''') IS NOT NULL
                THEN CONCAT(ob.NroBoleta,N'' / '',ob.ReferenciaAcreditacion)
                WHEN ob.EsDebitoGasto=1 THEN ob.ReferenciaDebito ELSE ob.NroBoleta END AS Referencia,
           CASE WHEN f.Flato IS NULL OR ob.FechaOperacion IS NULL THEN NULL
                WHEN ob.DepExt IN (N''RC'', N''DE'', N''AC'') THEN m.Importe
                WHEN ob.DepExt IN (N''Ex'', N''G'', N''OP'') THEN 0 END AS Debe,
           CASE WHEN f.Flato IS NULL OR ob.FechaOperacion IS NULL THEN NULL
                WHEN ob.DepExt IN (N''Ex'', N''G'', N''OP'') THEN m.Importe
                WHEN ob.DepExt IN (N''RC'', N''DE'', N''AC'') THEN 0 END AS Haber
    INTO #Movimientos
    FROM dbo.OperacionesBancarias ob
    LEFT JOIN dbo.Ctacte rc ON ob.DepExt = N''RC'' AND rc.id = ob.idop AND rc.Tipo = 7
                           AND (ob.flato IS NULL OR rc.flato = ob.flato)
    LEFT JOIN dbo.altas_de_datos op ON (ob.DepExt=N''OP'' OR (ob.DepExt=N''G'' AND ob.EsDebitoGasto=1))
                                   AND op.ID = ob.idop AND op.TIPO = 7
                                   AND (ob.flato IS NULL OR op.FLATO = ob.flato)
    CROSS APPLY (VALUES (COALESCE(ob.flato, rc.flato, op.FLATO))) f(Flato)
    LEFT JOIN dbo.ChequexReci c ON ob.DepExt = N''AC'' AND c.ID = ob.idcheque AND c.flato = f.Flato
    CROSS APPLY (VALUES (CONVERT(decimal(19,4), CASE WHEN ob.DepExt=N''DE'' THEN 0 ELSE COALESCE(ob.ImpCheque,0) END) +
                         CONVERT(decimal(19,4), COALESCE(ob.ImpEfectivo,0)))) m(Importe)
    WHERE ob.IDbco = @Banco AND ob.IDcta = @Cuenta AND (f.Flato = @Flato OR f.Flato IS NULL)
      AND (ob.FechaOperacion < DATEADD(day, 1, CONVERT(datetime, @Hasta)) OR ob.FechaOperacion IS NULL)
      AND (ob.DepExt IS NULL OR ob.DepExt<>N''DE'' OR ISNULL(ob.ImpEfectivo,0)<>0);

    DECLARE @Corte datetime=DATEADD(day,1,CONVERT(datetime,@Hasta)), @Pendientes decimal(28,4);
    SELECT @Pendientes=COALESCE(SUM(CONVERT(decimal(19,4),d.ImpCheque)),0)
    FROM dbo.OperacionesBancarias d
    CROSS APPLY (SELECT TOP (1) m.IdEstado,m.IdOperacion FROM dbo.Cheq_Mov m
                 WHERE m.IdCheque=d.idcheque AND m.Fec_mov<@Corte ORDER BY m.Id DESC) estado
    WHERE d.DepExt=N''DE'' AND d.IDbco=@Banco AND d.IDcta=@Cuenta AND d.flato=@Flato
          AND d.FechaOperacion<@Corte AND d.ImpCheque>0
          AND estado.IdEstado=2 AND estado.IdOperacion=d.id;

    -- Un importe no clasificado invalida el saldo desde ese punto en adelante.
    DECLARE @Anterior decimal(28,4), @SinClasificar int;
    SELECT @Anterior = COALESCE(SUM(Debe - Haber), 0), @SinClasificar = COUNT(*) - COUNT(Debe)
    FROM #Movimientos WHERE FechaOperacion < @Desde OR FechaOperacion IS NULL;

    SELECT CASE WHEN @SinClasificar = 0 THEN @Anterior END AS SaldoAnterior,
           CASE WHEN COUNT(*) = COUNT(Debe) THEN COALESCE(SUM(Debe),0) END AS Ingresos,
           CASE WHEN COUNT(*) = COUNT(Haber) THEN COALESCE(SUM(Haber),0) END AS Egresos,
           CASE WHEN @SinClasificar = 0 AND COUNT(*) = COUNT(Debe)
                THEN @Anterior + COALESCE(SUM(Debe - Haber),0) END AS SaldoFinal,
           @SinClasificar + COUNT(*) - COUNT(Debe) AS Inconsistencias,
           @Pendientes AS Pendientes,
           CASE WHEN @SinClasificar=0 AND COUNT(*)=COUNT(Debe)
                THEN @Anterior+COALESCE(SUM(Debe-Haber),0)+@Pendientes END AS Proyectado
    FROM #Movimientos WHERE FechaOperacion >= @Desde;

    SELECT id, FechaOperacion, Concepto, Comprobante, Detalle, Referencia, Debe, Haber,
           IdComprobante, TipoComprobante,
           CASE WHEN @SinClasificar = 0 AND
                     SUM(CASE WHEN Debe IS NULL THEN 1 ELSE 0 END) OVER (
                         ORDER BY FechaOperacion, id ROWS UNBOUNDED PRECEDING) = 0
                THEN @Anterior + SUM(Debe-Haber) OVER (
                         ORDER BY FechaOperacion, id ROWS UNBOUNDED PRECEDING) END AS Saldo
    FROM #Movimientos
    WHERE FechaOperacion >= @Desde
    ORDER BY FechaOperacion, id;
END;');

    IF OBJECT_ID(N'dbo.sp_Bancos_Extracto', N'P') IS NULL
        THROW 51012, N'No se encontro el procedimiento del extracto.', 1;
    COMMIT TRANSACTION;
END TRY
BEGIN CATCH
    IF XACT_STATE() <> 0 ROLLBACK TRANSACTION;
    THROW;
END CATCH;
