IF OBJECT_ID(N'dbo.CajaMovimiento', N'U') IS NULL
    THROW 50000, 'Instale CajaMovimiento antes de actualizar la consulta.', 1;
GO

CREATE OR ALTER PROCEDURE dbo.sp_caja_financiera_consultar
    @Desde date,
    @Hasta date,
    @Flato int
AS
BEGIN
    SET NOCOUNT ON;

    IF @Desde IS NULL OR @Hasta IS NULL OR @Desde > @Hasta OR @Hasta = '99991231'
        THROW 50001, 'El rango de fechas es inválido.', 1;

    IF @Flato IS NULL OR @Flato NOT IN (0,1)
        THROW 50020, 'Seleccione comprobantes formales o informales.', 1;

    DECLARE @FinExclusivo date = DATEADD(day, 1, @Hasta);

    -- Una sola lectura consistente para el detalle y la apertura.
    SELECT IdMovimiento, FechaEfectiva, Origen, IdComprobante,
           NumeroComprobante, Concepto, TipoEvento, MedioFinanciero,
           Entrada, Salida, IdMovimientoOriginal
    INTO #Movimientos
    FROM dbo.CajaMovimiento WITH (HOLDLOCK)
    WHERE FechaEfectiva < @FinExclusivo AND flato = @Flato;

    SELECT MedioFinanciero,
           SUM(CASE WHEN FechaEfectiva < @Desde THEN Entrada - Salida ELSE 0 END)
               AS SaldoInicial,
           SUM(CASE WHEN FechaEfectiva >= @Desde THEN Entrada ELSE 0 END) AS Entradas,
           SUM(CASE WHEN FechaEfectiva >= @Desde THEN Salida ELSE 0 END) AS Salidas,
           SUM(Entrada - Salida) AS SaldoFinal
    INTO #Totales
    FROM #Movimientos
    GROUP BY MedioFinanciero;

    SELECT m.FechaEfectiva, m.Origen, m.IdComprobante, m.NumeroComprobante,
           m.Concepto, m.TipoEvento, m.MedioFinanciero, m.Entrada, m.Salida,
           CAST(t.SaldoInicial AS decimal(28,4)) +
           CAST(SUM(m.Entrada - m.Salida) OVER (
               PARTITION BY m.MedioFinanciero
               ORDER BY m.FechaEfectiva, m.IdMovimiento
               ROWS UNBOUNDED PRECEDING
           ) AS decimal(28,4)) AS Saldo,
           m.IdMovimiento, m.IdMovimientoOriginal
    FROM #Movimientos AS m
    JOIN #Totales AS t ON t.MedioFinanciero = m.MedioFinanciero
    WHERE m.FechaEfectiva >= @Desde
    ORDER BY m.FechaEfectiva, m.IdMovimiento;

    SELECT MedioFinanciero, SaldoInicial, Entradas, Salidas, SaldoFinal
    FROM #Totales
    ORDER BY MedioFinanciero;
END;
GO

