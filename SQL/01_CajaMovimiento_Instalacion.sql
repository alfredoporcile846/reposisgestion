SET ANSI_NULLS ON;
SET ANSI_PADDING ON;
SET ANSI_WARNINGS ON;
SET ARITHABORT ON;
SET CONCAT_NULL_YIELDS_NULL ON;
SET QUOTED_IDENTIFIER ON;
SET NUMERIC_ROUNDABORT OFF;
SET XACT_ABORT ON;
BEGIN TRANSACTION;

IF OBJECT_ID(N'dbo.CajaMovimiento', N'U') IS NOT NULL
    THROW 50000, 'CajaMovimiento ya existe. Use el script de actualización.', 1;

CREATE TABLE dbo.CajaMovimiento (
    IdMovimiento bigint IDENTITY PRIMARY KEY,
    FechaEfectiva datetime2(0) NOT NULL,
    Origen varchar(32) NOT NULL,
    IdComprobante int NOT NULL,
    NumeroComprobante nvarchar(100) NOT NULL,
    Concepto nvarchar(200) NOT NULL,
    TipoEvento varchar(32) NOT NULL,
    Renglon int NOT NULL CHECK (Renglon > 0),
    MedioFinanciero varchar(32) NOT NULL,
    flato int NOT NULL CONSTRAINT CK_CajaMovimiento_Flato CHECK (flato IN (0,1)),
    Entrada decimal(19,4) NOT NULL,
    Salida decimal(19,4) NOT NULL,
    IdMovimientoOriginal bigint NULL REFERENCES dbo.CajaMovimiento(IdMovimiento),
    CONSTRAINT CK_CajaMovimiento_Importe CHECK (
        (Entrada > 0 AND Salida = 0) OR (Salida > 0 AND Entrada = 0)
    ),
    CONSTRAINT UQ_CajaMovimiento_Evento UNIQUE (Origen, IdComprobante, TipoEvento, Renglon)
);

CREATE UNIQUE INDEX UX_CajaMovimiento_Reversion
    ON dbo.CajaMovimiento(IdMovimientoOriginal)
    WHERE IdMovimientoOriginal IS NOT NULL;

CREATE INDEX IX_CajaMovimiento_Fecha
    ON dbo.CajaMovimiento(FechaEfectiva, IdMovimiento)
    INCLUDE (MedioFinanciero, Entrada, Salida);

COMMIT;


