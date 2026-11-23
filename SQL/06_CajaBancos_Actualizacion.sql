SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO
CREATE OR ALTER TRIGGER dbo.tr_OperacionesBancarias_Caja ON dbo.OperacionesBancarias
AFTER INSERT, UPDATE, DELETE
AS
BEGIN
    SET NOCOUNT ON;
    SET ANSI_WARNINGS ON;
    SET ARITHABORT ON;
    SET NUMERIC_ROUNDABORT OFF;

    IF EXISTS (
        SELECT 1 FROM inserted i JOIN deleted d ON d.id=i.id
        WHERE (i.DepExt IN ('DE','Ex') OR d.DepExt IN ('DE','Ex'))
          AND EXISTS (
              SELECT i.DepExt,i.FechaOperacion,i.flato,i.ImpEfectivo,i.ImpCheque,i.idcheque,i.IDcta,i.IDbco
              EXCEPT
              SELECT d.DepExt,d.FechaOperacion,d.flato,d.ImpEfectivo,d.ImpCheque,d.idcheque,d.IDcta,d.IDbco
          )
    )
        THROW 50017, 'La operacion bancaria requiere una reversion antes de cambiar sus datos financieros.',1;

    IF EXISTS (
        SELECT 1 FROM inserted i LEFT JOIN deleted d ON d.id=i.id
        WHERE d.id IS NULL AND i.DepExt IN ('DE','Ex')
          AND (i.flato IS NULL OR i.flato NOT IN(0,1) OR i.FechaOperacion IS NULL
               OR COALESCE(i.ImpEfectivo,0)<0 OR COALESCE(i.ImpCheque,0)<0
               OR (i.DepExt='Ex' AND COALESCE(i.ImpCheque,0)<>0))
    )
        THROW 50018,'Fecha, flato o importe bancario invalido.',1;

    IF EXISTS (
        SELECT 1 FROM inserted i LEFT JOIN deleted d ON d.id=i.id
        LEFT JOIN dbo.ChequexReci c WITH(UPDLOCK,HOLDLOCK) ON c.ID=i.idcheque
        WHERE d.id IS NULL AND i.DepExt='DE' AND COALESCE(i.ImpCheque,0)>0
          AND (c.ID IS NULL OR c.Utilizado='S' OR c.Rechazado=1
               OR c.flato IS NULL OR c.flato<>i.flato
               OR ABS(CONVERT(decimal(19,4),i.ImpCheque)-c.Importe)>0.0001)
    )
        THROW 50019,'El cheque no esta disponible o no coincide con el deposito.',1;

    -- RC and OP already have their financial components in their source headers.
    INSERT dbo.CajaMovimiento (FechaEfectiva,Origen,IdComprobante,NumeroComprobante,
        Concepto,TipoEvento,Renglon,MedioFinanciero,Entrada,Salida,flato)
    SELECT i.FechaOperacion,'OperacionesBancarias',i.id,COALESCE(i.NroBoleta,N''),
           CASE WHEN i.DepExt='DE' THEN N'Deposito' ELSE N'Extraccion' END,
           'Registro',v.Renglon,v.Medio,v.Entrada,v.Salida,i.flato
    FROM inserted i LEFT JOIN deleted d ON d.id=i.id
    CROSS APPLY (VALUES
        (1,'Efectivo',
            CASE WHEN i.DepExt='Ex' THEN CONVERT(decimal(19,4),COALESCE(i.ImpEfectivo,0)) ELSE 0 END,
            CASE WHEN i.DepExt='DE' THEN CONVERT(decimal(19,4),COALESCE(i.ImpEfectivo,0)) ELSE 0 END),
        (2,'Bancos',
            CASE WHEN i.DepExt='DE' THEN CONVERT(decimal(19,4),COALESCE(i.ImpEfectivo,0)) ELSE 0 END,
            CASE WHEN i.DepExt='Ex' THEN CONVERT(decimal(19,4),COALESCE(i.ImpEfectivo,0)) ELSE 0 END),
        (3,'ChequesTerceros',CONVERT(decimal(19,4),0),CONVERT(decimal(19,4),COALESCE(i.ImpCheque,0))),
        (4,'PendientesCheques',CONVERT(decimal(19,4),COALESCE(i.ImpCheque,0)),CONVERT(decimal(19,4),0))
    ) v(Renglon,Medio,Entrada,Salida)
    WHERE d.id IS NULL AND i.DepExt IN('DE','Ex') AND v.Entrada+v.Salida>0;

    INSERT dbo.CajaMovimiento (FechaEfectiva,Origen,IdComprobante,NumeroComprobante,
        Concepto,TipoEvento,Renglon,MedioFinanciero,Entrada,Salida,IdMovimientoOriginal,flato)
    SELECT SYSDATETIME(),m.Origen,m.IdComprobante,m.NumeroComprobante,
           N'Reversion de '+m.Concepto,'Reversion',m.Renglon,m.MedioFinanciero,
           m.Salida,m.Entrada,m.IdMovimiento,m.flato
    FROM deleted d LEFT JOIN inserted i ON i.id=d.id
    JOIN dbo.CajaMovimiento m ON m.Origen='OperacionesBancarias' AND m.IdComprobante=d.id
        AND m.IdMovimientoOriginal IS NULL
    WHERE i.id IS NULL
      AND NOT EXISTS(SELECT 1 FROM dbo.CajaMovimiento r WHERE r.IdMovimientoOriginal=m.IdMovimiento);
END;
GO
