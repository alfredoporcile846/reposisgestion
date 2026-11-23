SET XACT_ABORT ON;
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO
BEGIN TRANSACTION;
IF OBJECT_ID(N'dbo.CajaMovimiento', N'U') IS NULL
    THROW 50010, 'Instale primero CajaMovimiento.', 1;
IF COL_LENGTH('dbo.CajaMovimiento', 'flato') IS NULL
    ALTER TABLE dbo.CajaMovimiento ADD flato int NULL;
IF COL_LENGTH('dbo.OperacionesBancarias', 'flato') IS NULL
    ALTER TABLE dbo.OperacionesBancarias ADD flato int NULL;
GO

UPDATE m SET flato = c.flato
FROM dbo.CajaMovimiento m JOIN dbo.Ctacte c ON m.Origen = 'Ctacte' AND c.id = m.IdComprobante
WHERE m.flato IS NULL;
IF EXISTS (SELECT 1 FROM dbo.CajaMovimiento WHERE flato IS NULL OR flato NOT IN (0,1))
    THROW 50011, 'Hay movimientos sin clasificacion formal/informal verificable.', 1;
ALTER TABLE dbo.CajaMovimiento ALTER COLUMN flato int NOT NULL;
IF OBJECT_ID('dbo.CK_CajaMovimiento_Flato', 'C') IS NULL
    ALTER TABLE dbo.CajaMovimiento ADD CONSTRAINT CK_CajaMovimiento_Flato CHECK (flato IN (0,1));
IF OBJECT_ID('dbo.CK_OperacionesBancarias_Flato', 'C') IS NULL
    ALTER TABLE dbo.OperacionesBancarias ADD CONSTRAINT CK_OperacionesBancarias_Flato CHECK (flato IN (0,1));
COMMIT;
GO

