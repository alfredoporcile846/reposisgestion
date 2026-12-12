-- Debito reconocido por una OP existente. El comprobante de compra solo crea deuda.
SET XACT_ABORT ON;
SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
IF DB_NAME()<>N'BDSISGestion' OR OBJECT_ID(N'dbo.ComprobantesXOP',N'U') IS NULL
    THROW 51300,'Seleccione BDSISGestion con el circuito de ordenes de pago.',1;
IF EXISTS (SELECT 1 FROM dbo.altas_de_datos
           WHERE TIPO=6 AND (ISNULL(COMPBTE,N'')<>N'Extracto' OR ISNULL(GOC,N'')<>N'Gasto bancario'))
    THROW 51310,'El tipo de compra 6 ya tiene otro uso. Revise la configuracion de esta instalacion.',1;
BEGIN TRY
    BEGIN TRANSACTION;
    IF COL_LENGTH(N'dbo.OperacionesBancarias',N'EsDebitoGasto') IS NULL
        ALTER TABLE dbo.OperacionesBancarias ADD EsDebitoGasto bit NULL;
    IF COL_LENGTH(N'dbo.OperacionesBancarias',N'ReferenciaDebito') IS NULL
        ALTER TABLE dbo.OperacionesBancarias ADD ReferenciaDebito nvarchar(100) NULL;
    IF COL_LENGTH(N'dbo.OperacionesBancarias',N'ObservacionDebito') IS NULL
        ALTER TABLE dbo.OperacionesBancarias ADD ObservacionDebito nvarchar(250) NULL;

    EXEC(N'CREATE OR ALTER PROCEDURE dbo.sp_Bancos_RegistrarDebitoGasto
          @Orden int,@Banco int,@Cuenta int,@Flato int,@Fecha date,@Importe money,
          @Referencia nvarchar(100)=NULL,@Observacion nvarchar(250)=NULL
    AS
    BEGIN
        SET NOCOUNT ON;
        SET XACT_ABORT ON;
        -- Comparte la transacción de cabecera, imputaciones y pago en VB6.
        IF @@TRANCOUNT=0 THROW 51301,''El debito debe grabarse dentro de la orden de pago.'',1;
        IF @Fecha IS NULL OR @Fecha>CONVERT(date,GETDATE()) OR ISNULL(@Importe,0)<=0
           OR @Flato IS NULL OR @Flato NOT IN(0,1)
           OR NOT EXISTS (SELECT 1 FROM dbo.CuentasBancarias WITH(HOLDLOCK)
                          WHERE Codigo=@Cuenta AND CodigoBanco=@Banco)
            THROW 51302,''Cuenta, fecha o importe de debito invalido.'',1;

        DECLARE @Proveedor int;
        SELECT @Proveedor=o.Idprov FROM dbo.altas_de_datos o WITH(UPDLOCK,HOLDLOCK)
        JOIN dbo.Proveedores p ON p.Id=o.Idprov
        WHERE o.ID=@Orden AND o.TIPO=7 AND o.FLATO=@Flato AND ISNULL(o.Anulado,0)=0
          AND CONVERT(money,o.EntBanco)=@Importe AND ISNULL(o.EFECTIVO,0)=0
          AND ISNULL(o.CHEQUES,0)=0;
        IF @Proveedor IS NULL
            THROW 51303,''La orden debe pagar exclusivamente por debito bancario.'',1;
        IF EXISTS (SELECT 1 FROM dbo.OperacionesBancarias WITH(UPDLOCK,HOLDLOCK)
                   WHERE idop=@Orden AND (DepExt=N''OP'' OR EsDebitoGasto=1))
            THROW 51304,''La orden ya tiene un movimiento bancario.'',1;

        IF ISNULL((SELECT SUM(Pagado) FROM dbo.ComprobantesXOP WHERE IDOP=@Orden),0)<>@Importe
            THROW 51305,''El debito debe coincidir con las imputaciones de la orden.'',1;
        IF EXISTS (
            SELECT 1 FROM dbo.ComprobantesXOP x
            LEFT JOIN dbo.altas_de_datos c WITH(UPDLOCK,HOLDLOCK) ON c.ID=x.Idcompbte
            OUTER APPLY (SELECT SUM(y.Pagado) Total
                         FROM dbo.ComprobantesXOP y WITH(UPDLOCK,HOLDLOCK) WHERE y.Idcompbte=x.Idcompbte) p
            WHERE x.IDOP=@Orden AND (c.ID IS NULL OR ISNULL(c.Idprov,0)<>@Proveedor OR ISNULL(c.FLATO,-1)<>@Flato
                OR ISNULL(c.GOC,N'''')<>N''Gasto bancario'' OR ISNULL(c.TIPO,0) NOT IN(1,2,4,5,6)
                OR ISNULL(c.Anulado,0)=1 OR ISNULL(x.Pagado,0)<=0 OR c.TOTAL IS NULL
                OR ISNULL(p.Total,0)>CONVERT(money,c.TOTAL))
        )
            THROW 51306,''Hay comprobantes no habilitados o el pago excede el saldo pendiente.'',1;

        INSERT dbo.OperacionesBancarias (idop,DepExt,FechaOperacion,ImpEfectivo,ImpCheque,IDbco,IDcta,flato,
                                        EsDebitoGasto,ReferenciaDebito,ObservacionDebito)
        VALUES (@Orden,N''G'',@Fecha,@Importe,0,@Banco,@Cuenta,@Flato,1,@Referencia,@Observacion);
    END;');
    EXEC(N'CREATE OR ALTER TRIGGER dbo.tr_ComprobantesXOP_DebitoGasto
    ON dbo.ComprobantesXOP AFTER INSERT,UPDATE,DELETE AS
    BEGIN
        SET NOCOUNT ON;
        IF EXISTS (SELECT 1 FROM dbo.OperacionesBancarias b WHERE b.EsDebitoGasto=1
                   AND (EXISTS(SELECT 1 FROM deleted d WHERE d.IDOP=b.idop)
                     OR EXISTS(SELECT 1 FROM inserted i WHERE i.IDOP=b.idop)))
            THROW 51309,''Las imputaciones del debito requieren una correccion documentada.'',1;
    END;');

    EXEC(N'CREATE OR ALTER TRIGGER dbo.tr_OperacionesBancarias_DebitoGasto
    ON dbo.OperacionesBancarias AFTER UPDATE,DELETE AS
    BEGIN
        SET NOCOUNT ON;
        IF EXISTS (SELECT 1 FROM deleted WHERE EsDebitoGasto=1)
            THROW 51307,''El debito bancario requiere una correccion documentada.'',1;
    END;');

    EXEC(N'CREATE OR ALTER TRIGGER dbo.tr_AltasDeDatos_DebitoGasto
    ON dbo.altas_de_datos AFTER UPDATE,DELETE AS
    BEGIN
        SET NOCOUNT ON;
        IF EXISTS (
            SELECT 1 FROM deleted d LEFT JOIN inserted i ON i.ID=d.ID
            WHERE (i.ID IS NULL OR ISNULL(i.Anulado,0)<>ISNULL(d.Anulado,0)
                   OR ISNULL(i.TOTAL,0)<>ISNULL(d.TOTAL,0)
                   OR ISNULL(i.Idprov,0)<>ISNULL(d.Idprov,0)
                   OR ISNULL(i.FLATO,-1)<>ISNULL(d.FLATO,-1))
              AND EXISTS (
                  SELECT 1 FROM dbo.OperacionesBancarias b
                  WHERE b.EsDebitoGasto=1 AND
                        (b.idop=d.ID OR EXISTS(SELECT 1 FROM dbo.ComprobantesXOP x
                                               WHERE x.IDOP=b.idop AND x.Idcompbte=d.ID))
              )
        )
            THROW 51308,''Resuelva el debito asociado antes de modificar o anular el comprobante.'',1;
    END;');
    COMMIT TRANSACTION;
END TRY
BEGIN CATCH
    IF XACT_STATE()<>0 ROLLBACK TRANSACTION;
    THROW;
END CATCH;
