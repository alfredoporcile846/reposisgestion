SET NOCOUNT ON;
SET XACT_ABORT ON;
IF DB_NAME() <> 'LaguiSA_Caja_QA' THROW 51000,'Pruebas exclusivas de LaguiSA_Caja_QA.',1;
BEGIN TRY
    BEGIN TRAN;
    DECLARE @empresa int=(SELECT TOP(1) cod_empresa FROM dbo.Ctacte),
            @fecha datetime=CONVERT(date,SYSDATETIME()), @recibo int,@informal int,@op int,@cheque int;
    DECLARE @inicio bigint=COALESCE((SELECT MAX(IdMovimiento) FROM dbo.CajaMovimiento),0);
    INSERT dbo.Ctacte(cod_empresa,Tipo,CondVta,Autorizado,Anulado,Fecha,flato,EFECTIVO,CHEQUES,BANCOENT,NroCompbte)
    VALUES(@empresa,7,'Cta.Cte.',0,0,@fecha,0,400,350,50,'QA-RC');
    SET @recibo=SCOPE_IDENTITY();
    INSERT dbo.ChequexReci(IDrecibo,Fecha,FechaPagDif,flato,Importe,Utilizado,Tipo,Rechazado,NroCheque)
    VALUES(@recibo,@fecha,@fecha,0,300,'N','Terceros',0,'QA-300'),
          (@recibo,@fecha,@fecha,0,50,'N','Terceros',0,'QA-50');
    SET @cheque=SCOPE_IDENTITY();
    EXEC dbo.sp_caja_validar_recibo @recibo;
    UPDATE dbo.Ctacte SET Nombre='QA sin cambio financiero' WHERE id=@recibo;
    IF(SELECT COUNT(*) FROM dbo.CajaMovimiento WHERE Origen='Recibo' AND IdComprobante=@recibo)<>3
        THROW 51001,'Recibo duplicado o con medios incorrectos.',1;

    INSERT dbo.Ctacte(cod_empresa,Tipo,CondVta,Autorizado,Anulado,Fecha,flato,EFECTIVO,CHEQUES,BANCOENT,NroCompbte)
    VALUES(@empresa,7,'Cta.Cte.',0,0,@fecha,1,100,0,0,'QA-RC-INFORMAL');
    SET @informal=SCOPE_IDENTITY();
    IF NOT EXISTS(SELECT 1 FROM dbo.CajaMovimiento WHERE Origen='Recibo' AND IdComprobante=@informal AND flato=1)
        THROW 51002,'Falta flato informal.',1;
    UPDATE dbo.Ctacte SET Anulado=1,EFECTIVO=0 WHERE id=@informal;
    UPDATE dbo.Ctacte SET Anulado=1 WHERE id=@informal;
    IF(SELECT COUNT(*) FROM dbo.CajaMovimiento WHERE Origen='Recibo' AND IdComprobante=@informal)<>2
        THROW 51003,'Reversion informal duplicada.',1;

    INSERT dbo.altas_de_datos(adelanto,Tipo,Fecha,flato,Anulado,EFECTIVO,CHEQUES,ChequesPropios,ChequesTerceros,EntBanco,NUMERO)
    VALUES(0,7,@fecha,0,0,345,55,50,5,100,'QA-OP');
    SET @op=SCOPE_IDENTITY();
    IF(SELECT SUM(Salida) FROM dbo.CajaMovimiento WHERE Origen='OrdenPago' AND IdComprobante=@op)<>500
        THROW 51004,'La orden no suma 500.',1;

    INSERT dbo.OperacionesBancarias(DepExt,idop,FechaOperacion,ImpEfectivo,flato)
    VALUES('RC',@recibo,@fecha,50,0),('OP',@op,@fecha,100,0);
    IF EXISTS(SELECT 1 FROM dbo.CajaMovimiento WHERE Origen='OperacionesBancarias' AND IdMovimiento>@inicio)
        THROW 51005,'RC u OP bancaria duplico la cabecera.',1;
    INSERT dbo.OperacionesBancarias(DepExt,FechaOperacion,ImpEfectivo,ImpCheque,idcheque,flato,NroBoleta)
    VALUES('DE',@fecha,40,0,NULL,0,'QA-DE-EF'),
          ('DE',@fecha,0,50,@cheque,0,'QA-DE-CH'),
          ('Ex',@fecha,20,0,NULL,0,'QA-EX');
    UPDATE dbo.ChequexReci SET Utilizado='S' WHERE ID=@cheque;
    IF(SELECT SUM(Entrada-Salida) FROM dbo.CajaMovimiento WHERE Origen='OperacionesBancarias' AND IdMovimiento>@inicio)<>0
        THROW 51006,'Las transferencias internas no compensan.',1;
    IF NOT EXISTS(SELECT 1 FROM dbo.CajaMovimiento WHERE MedioFinanciero='PendientesCheques' AND Entrada=50 AND IdMovimiento>@inicio)
        THROW 51007,'El deposito no ingreso a pendientes.',1;
    IF EXISTS(SELECT 1 FROM dbo.CajaMovimiento WHERE MedioFinanciero='Bancos' AND Entrada=50 AND Origen='OperacionesBancarias' AND IdMovimiento>@inicio)
        THROW 51008,'El cheque fue acreditado al depositar.',1;

    UPDATE dbo.altas_de_datos SET Anulado=1,EFECTIVO=0,CHEQUES=0,ChequesPropios=0,ChequesTerceros=0 WHERE ID=@op;
    IF(SELECT SUM(Entrada-Salida) FROM dbo.CajaMovimiento WHERE Origen='OrdenPago' AND IdComprobante=@op)<>0
        THROW 51009,'La anulacion de orden no compensa.',1;
    EXEC dbo.sp_caja_financiera_consultar @fecha,@fecha,0;
    EXEC dbo.sp_caja_financiera_consultar @fecha,@fecha,1;
    ROLLBACK;
    PRINT 'OK: medios, flato, reintentos, anulación y transferencias. Datos revertidos.';
END TRY
BEGIN CATCH
    IF @@TRANCOUNT>0 ROLLBACK;
    THROW;
END CATCH;
GO

-- This failure must roll back both the cancellation and its movements.
IF DB_NAME() <> 'LaguiSA_Caja_QA' THROW 51000,'Base incorrecta.',1;
BEGIN TRY
    BEGIN TRAN;
    DECLARE @r int,@c int,@empresa int=(SELECT TOP(1) cod_empresa FROM dbo.Ctacte);
    INSERT dbo.Ctacte(cod_empresa,Tipo,CondVta,Autorizado,Anulado,Fecha,flato,EFECTIVO,CHEQUES,BANCOENT)
    VALUES(@empresa,7,'Cta.Cte.',0,0,GETDATE(),0,0,50,0);
    SET @r=SCOPE_IDENTITY();
    INSERT dbo.ChequexReci(IDrecibo,Fecha,flato,Importe,Utilizado,Tipo,Rechazado)
    VALUES(@r,GETDATE(),0,50,'S','Terceros',0);
    SET @c=SCOPE_IDENTITY();
    UPDATE dbo.Ctacte SET Anulado=1,CHEQUES=0 WHERE id=@r;
    THROW 51010,'No se bloqueo el recibo con cheque utilizado.',1;
END TRY
BEGIN CATCH
    DECLARE @error int=ERROR_NUMBER();
    IF @@TRANCOUNT>0 ROLLBACK;
    IF @error<>50015 THROW;
    PRINT 'OK: anulacion bloqueada por cheque utilizado. Datos revertidos.';
END CATCH;
GO

IF DB_NAME() <> 'LaguiSA_Caja_QA' THROW 51000,'Base incorrecta.',1;
BEGIN TRY
    BEGIN TRAN;
    DECLARE @rc int,@op int,@fecha datetime=GETDATE();
    EXEC dbo.sp_ingreso_recibos @Fecha=@fecha,@NroSuc=N'9999',@NroCompbte=N'QA-SP',
         @Total=100,@Efectivo=100,@Flato=0,@IdComprobante=@rc OUTPUT;
    EXEC dbo.sp_caja_validar_recibo @rc;
    IF NOT EXISTS(SELECT 1 FROM dbo.CajaMovimiento WHERE Origen='Recibo' AND IdComprobante=@rc AND Entrada=100 AND flato=0)
        THROW 51011,'El SP real de recibos no registro Caja.',1;
    EXEC dbo.sp_ingreso_ordpago
         @Flato=1,@Fecha=@fecha,@Numero=N'QA-SP-OP',@NumeroIIBB=N'',
         @Adelanto=0,@NroSucAdelanto=N'',@NroFactAdelanto=N'',@ImpuestosoNGAto=0,
         @TipoProve=N'',@Codigo=0,@IdProv=0,@RazonSocial=N'QA',
         @Total=500,@Cuit=N'',@Efectivo=345,@Cheques=55,@ChequesPropios=50,
         @ChequesTerceros=5,@RetenIbr=0,@Rg2784=0,@EntBanco=100,@PDMas=0,
         @CoefIIBB=0,@NetoIIBB=0,@TgAcumulado=0,@TgActual=0,@TgRetenido=0,
         @ModifId=0,@IdOrden=@op OUTPUT;
    IF (SELECT SUM(Salida) FROM dbo.CajaMovimiento WHERE Origen='OrdenPago' AND IdComprobante=@op AND flato=1)<>500
        THROW 51012,'El SP real de OP no registro Caja.',1;
    IF @@TRANCOUNT<>1 THROW 51013,'Los SP alteraron la transaccion exterior.',1;
    ROLLBACK;
    PRINT 'OK: procedimientos reales de recibos y OP, con transaccion exterior. Datos revertidos.';
END TRY
BEGIN CATCH
    IF @@TRANCOUNT>0 ROLLBACK;
    THROW;
END CATCH;
GO

