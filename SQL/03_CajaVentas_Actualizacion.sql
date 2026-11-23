SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO
CREATE OR ALTER TRIGGER dbo.tr_Ctacte_CajaVentas
ON dbo.Ctacte
AFTER INSERT, UPDATE
AS
BEGIN
    SET NOCOUNT ON;
    SET ANSI_WARNINGS ON;
    SET ARITHABORT ON;
    SET NUMERIC_ROUNDABORT OFF;

    -- A cancellation uses the original amounts even if Ctacte was zeroed.
    INSERT dbo.CajaMovimiento (
        FechaEfectiva, Origen, IdComprobante, NumeroComprobante, Concepto,
        TipoEvento, Renglon, MedioFinanciero, Entrada, Salida, IdMovimientoOriginal, flato
    )
    SELECT SYSDATETIME(), m.Origen, m.IdComprobante, m.NumeroComprobante,
           N'Anulación de ' + m.Concepto, 'Anulacion', m.Renglon,
           m.MedioFinanciero, m.Salida, m.Entrada, m.IdMovimiento, m.flato
    FROM inserted AS i
    JOIN deleted AS d ON d.id = i.id AND d.Anulado = 0
    JOIN dbo.CajaMovimiento AS m
      ON m.Origen = 'Ctacte' AND m.IdComprobante = i.id AND m.TipoEvento = 'Emision'
    WHERE i.Anulado = 1
      AND NOT EXISTS (
          SELECT 1 FROM dbo.CajaMovimiento AS r
          WHERE r.IdMovimientoOriginal = m.IdMovimiento
      );

    -- Preserve the posted movement. Financial corrections require a reversal.
    IF EXISTS (
        SELECT 1
        FROM inserted AS i
        JOIN dbo.CajaMovimiento AS m
          ON m.Origen = 'Ctacte' AND m.IdComprobante = i.id AND m.TipoEvento = 'Emision'
        WHERE i.Anulado = 0
          AND (i.Autorizado <> 1 OR i.Tipo IS NULL OR i.Tipo NOT IN (1, 2, 3)
               OR i.CondVta IS NULL OR i.CondVta <> 'Efectivo'
               OR i.flato IS NULL OR i.flato <> m.flato
               OR i.Fecha IS NULL OR CONVERT(datetime2(0), i.Fecha) <> m.FechaEfectiva
               OR ABS(COALESCE(i.EFECTIVO, 0)) <> m.Entrada + m.Salida
               OR (i.Tipo = 3 AND m.Salida = 0)
               OR (i.Tipo IN (1, 2) AND m.Entrada = 0)
               OR EXISTS (SELECT 1 FROM dbo.CajaMovimiento AS r
                          WHERE r.IdMovimientoOriginal = m.IdMovimiento))
    )
        THROW 50002, 'El comprobante tiene un movimiento de Caja registrado.', 1;

    INSERT dbo.CajaMovimiento (
        FechaEfectiva, Origen, IdComprobante, NumeroComprobante, Concepto,
        TipoEvento, Renglon, MedioFinanciero, Entrada, Salida, flato
    )
    SELECT i.Fecha, 'Ctacte', i.id, COALESCE(i.NroCompbte, N''),
           CASE i.Tipo WHEN 1 THEN N'Factura' WHEN 2 THEN N'Nota de débito'
                       WHEN 3 THEN N'Nota de crédito' END,
           'Emision', 1, 'Efectivo',
           CASE WHEN i.Tipo IN (1, 2) THEN ABS(i.EFECTIVO) ELSE 0 END,
           CASE WHEN i.Tipo = 3 THEN ABS(i.EFECTIVO) ELSE 0 END, i.flato
    FROM inserted AS i
    LEFT JOIN deleted AS d ON d.id = i.id
    WHERE i.Tipo IN (1, 2, 3)
      AND i.Autorizado = 1 AND i.CondVta = 'Efectivo' AND i.Anulado = 0
      AND i.EFECTIVO <> 0
      AND (d.id IS NULL OR d.Autorizado = 0)
      AND NOT EXISTS (
          SELECT 1 FROM dbo.CajaMovimiento AS m
          WHERE m.Origen = 'Ctacte' AND m.IdComprobante = i.id
            AND m.TipoEvento = 'Emision' AND m.Renglon = 1
      );
END;
GO


