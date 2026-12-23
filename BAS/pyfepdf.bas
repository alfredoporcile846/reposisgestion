Attribute VB_Name = "BASparaPDF"
' Ejemplo de Uso de Interface COM para generar Facturas Electrónica en formato PDF
' Según AFIP Resolición General 2485/2006 y normativa relacionada (RG1415/03 y RG1361), aplicable a:
'  * merado interno (WSFEv1 y WSMTXCA, incluyendo importación, con y sin detalle)
'  * exportación (WSFEX)
'  * bono fiscal electrónico (WSBFE)
' 2011 (C) Mariano Reingart <reingart@gmail.com>
' Licencia: GPLv3






Sub generaPDFfactura(idfac As Long, PPRINT As Boolean, p As Boolean)



'Para PyFEPDF:
'Deben informar el campo categoría ( "CONSUMIDOR FINAL", "EXENTO", ETC), sin abreviacion (igual incluimos ahora id_impositivo)
'Deben informar la tasa de IVA por cada item del detalle (iva_id = 5 para 21%)
'Deben informar los subtotales de IVA por tasa y el importe de iva final (como en las Facturas A)
'igual incluimos un calculo de IVA estimado, pero no tiene en cuenta los descuentos
'En el instalador va una plantilla nueva que contempla los cambios, si no utilizas nuestra plantilla estandar, deberías aplicar los cambios de la misma en tu modelo.

Dim netob As Double
Dim iva21b As Double
Dim compbteFE As String
Dim cpteFcc As Integer
Dim RazonSocialn As String

Dim PyFEPDF As Object
Dim oEmp As CEmpresas
Dim conn As ADODB.Connection
Set conn = New ADODB.Connection
Dim rs As ADODB.Recordset
Set rs = New ADODB.Recordset

conn.ConnectionString = Connect
conn.Open

Dim sSQL As String


Dim BL As String

BL$ = "                                                                                                            "

netob = 0
iva21b = 0

compbteFE = ""
RazonSocialn = ""


sSQL = " Select * from " & IIf(p = False, "ctacte", "Proforma") & " where id= " & idfac
rs.Open sSQL, conn, adOpenDynamic

If (rs.BOF And rs.EOF) = False Then
    On Error GoTo ManejoError
    ' Crear objeto interface para generación de F.E. en PDF
    Set PyFEPDF = CreateObject("PyFEPDF")
    
    ' Empresa emisora desde la tabla empresas (clase CEmpresas):
    Set oEmp = New CEmpresas
    oEmp.Cargar
    PyFEPDF.CUIT = oEmp.CuitSinGuiones
    RazonSocialn = rs.Fields!Nombre
    
    
    If rs.Fields!tipo = 1 Then
        If rs.Fields!letra = "A" Then
            tipo_cbte = 1
            compbteFE = "FC A"
        Else
            tipo_cbte = 6
            compbteFE = "FC B"
        End If
    ElseIf rs.Fields!tipo = 2 Then
        If rs.Fields!letra = "A" Then
            tipo_cbte = 2
            compbteFE = "ND A"
        Else
            tipo_cbte = 7
            compbteFE = "ND B"
        End If
    ElseIf rs.Fields!tipo = 3 Then
        If rs.Fields!letra = "A" Then
            tipo_cbte = 3
            compbteFE = "NC A"
        Else
            tipo_cbte = 8
            compbteFE = "NC B"
        End If
    End If
    
    cpteFcc = rs.Fields!tipo
    compbteFE = compbteFE & " " & CStr(Format(rs.Fields!NroSuc, "0000")) & "-" & IIf(IsNull(rs.Fields!NrocpteFE), CStr(Format(rs.Fields!nrocompbte, "00000000")), CStr(Format(rs.Fields!NrocpteFE, "00000000"))) & " " & RazonSocialn & ".PDF"
    punto_vta = CStr(Format(rs.Fields!NroSuc, "0000"))
    
    If IsNull(rs.Fields!NrocpteFE) Then
        cbte_nro = CStr(Format(rs.Fields!nrocompbte, "00000000"))
    Else
        cbte_nro = CStr(Format(rs.Fields!NrocpteFE, "00000000"))
    End If
    
    fecha = CStr(rs.Fields!fecha)
    Concepto = 1
    tipo_doc = 80
    Dim cuitx As String
    cuitx = cuitarba(rs.Fields!NroCuit)
    nro_doc = cuitx
    nombre_cliente = CStr(rs.Fields!Nombre) & " Nro " & CStr(rs.Fields!codigo)
    domicilio_cliente = CStr(rs.Fields!Domicilio)
    'pais_dst_cmp = 16 ' Codigo para exportación
    id_impositivo = CStr(rs.Fields!CondIVA)
    ' totales del comprobante:
    'custom-nro-cli'
    'Cliente.Nombre'
    If rs.Fields!letra = "B" Then
        netob = rs.Fields!neto / 1.21
        iva21b = netob * 0.21
    Else
        netob = CStr(rs.Fields!neto)
        iva21b = CStr(rs.Fields!iva21)
    End If
    
    imp_total = CStr(Format(rs.Fields!total, "###0.00"))
    imp_tot_conc = CStr(Format(rs.Fields!NetoNoGrav, "###0.00"))
    imp_neto = CStr(Format(netob, "###0.00"))
    imp_iva = CStr(Format(iva21b, "###0.00"))
    imp_trib = CStr(Format(rs.Fields!retenibr, "###0.00"))
    imp_op_ex = "0.00"     'CStr(Format(rs.Fields!NetoNoGrav, "###0.00"))
    imp_subtotal = CStr(Format(rs.Fields!Neto2desc, "###0.00"))
    Descuento = CStr(Format(rs.Fields!Descuento, "###0.00"))
    fecha_cbte = CStr(rs.Fields!fecha)
    
    fecha_venc_pago = CStr(rs.Fields!FVtodepago)
    ' Fechas del período del servicio facturado
    fecha_serv_desde = CStr(rs.Fields!FServDesde)
    fecha_serv_hasta = CStr(rs.Fields!FSerHasta)
    
    moneda_id = "PES"
    moneda_ctz = "1.000"
    obs_generales = ""
    obs_comerciales = ""
    moneda_id = "012"
    moneda_ctz = 0.5
    forma_pago = CStr(rs.Fields!CondPago)
    
    ''incoterms = "FOB" ' termino de comercio exterior para exportación
    ''idioma_cbte = 1   ' idioma para exportación (no usado por el momento)
    ''motivo_obs = "11"
    'motivo de observación (F136 y otros - RG2485/08 Art. 30 inc. c):
    'motivo_obs = "10063: Factura individual, DocTipo: 80, " & _
        "DocNro 30000000007 no se encuentra inscripto en condicion ACTIVA en el impuesto."
    ' Codigo de Autorización Electrónica y fecha de vencimiento:
    ' (para facturas tradicionales, no imprimir el CAE ni Codigo de barras)
    
    If IsNull(rs.Fields!cae) Then
        cae = ""
        fecha_vto_cae = ""
    Else
        cae = IIf(IsNull(rs.Fields!cae), "", CStr(rs.Fields!cae))
        fecha_vto_cae = IIf(IsNull(rs.Fields!fvtocae), "", CStr(rs.Fields!fvtocae))
    End If
    ''cae = ""     'IIf(IsNull(rs.Fields!cae), "", CStr(rs.Fields!cae))
    ''fecha_vto_cae = ""     'IIf(IsNull(rs.Fields!fvtocae), "", CStr(rs.Fields!fvtocae))
    ' Creo la factura (internamente en la interfaz)
    
    ok = PyFEPDF.CrearFactura( _
         Concepto, tipo_doc, nro_doc, tipo_cbte, punto_vta, _
         cbte_nro, imp_total, imp_tot_conc, imp_neto, _
         imp_iva, imp_trib, imp_op_ex, fecha_cbte, fecha_venc_pago, _
         fecha_serv_desde, fecha_serv_hasta, _
         moneda_id, moneda_ctz, cae, fecha_vto_cae, id_impositivo, _
         nombre_cliente, domicilio_cliente, pais_dst_cmp, _
         obs_comerciales, obs_generales, forma_pago, incoterms, _
         idioma_cbte, motivo_obs, Descuento)
    
        ' Agregar comprobantes asociados (si es una NC/ND):
        'tipo = 19
        'pto_vta = 2
        'nro = 1234
        'pyfepdf.AgregarCmpAsoc(tipo, pto_vta, nro)
        'ok = PyFEPDF.EstablecerParametro("localidad_cliente", CStr(rs.Fields!Localidad) & " Codigo postal " & CStr(rs.Fields!CodigoPos))
        
        ok = PyFEPDF.EstablecerParametro("localidad_cliente", CStr(rs.Fields!Localidad) & "     CP: " & CStr(rs.Fields!CodigoPos))
        ok = PyFEPDF.EstablecerParametro("provincia_cliente", CStr(rs.Fields!Provincia))
        
        If IsNull(rs.Fields!Orddecompra) = False Then
            ok = PyFEPDF.EstablecerParametro("custom-pedido", CStr(rs.Fields!Orddecompra))
        End If
        If IsNull(rs.Fields!NroRemit) = False Then
            ok = PyFEPDF.EstablecerParametro("custom-remito", CStr(rs.Fields!NroRemit))
        End If
        If IsNull(rs.Fields!CodigoPos) = False Then
            ok = PyFEPDF.EstablecerParametro("motivos_ds1", CStr(rs.Fields!CodigoPos))
        End If
        'ok = PyFEPDF.EstablecerParametro("motivos_ds2", "(" & fechaaltacliente(rs.Fields!idcliente) & ")")
        ok = PyFEPDF.EstablecerParametro("motivos_ds3", Format(CStr(rs.Fields!Neto2desc), fmtIMPORTE2))
        
        ok = PyFEPDF.EstablecerParametro("custom-transporte", CStr(rs.Fields!VendFact))
        
        If Left$(rs.Fields!CondIVA, 1) = "4" Then
            ok = PyFEPDF.EstablecerParametro("custom-nota10", "El crédito fiscal discriminado en el presente comprobante, sólo podrá ser computado a efectos del Régimen")
            ok = PyFEPDF.EstablecerParametro("custom-nota11", "de Sostenimiento e Inclusión Fiscal para Pequeños Contribuyentes de la Ley Nº 27.618")
        End If
        
        
        If Left(compbteFE, 2) = "NC" Or Left(compbteFE, 2) = "ND" Then
            Select Case rs.Fields!AsocTipo
                Case 1:
                    ok = PyFEPDF.EstablecerParametro("cpteasoc", "Cbte. Asoc.: FC " & rs.Fields!AsocNroSuc & "-" & rs.Fields!AsocNroCpte)
                Case 2
                    ok = PyFEPDF.EstablecerParametro("cpteasoc", "Cbte. Asoc.: ND " & rs.Fields!AsocNroSuc & "-" & rs.Fields!AsocNroCpte)
             End Select
        End If
        
        If Left(compbteFE, 2) = "FC" Then
               ok = PyFEPDF.EstablecerParametro("custom-nota40", "NO SE ACEPTAN RECLAMOS NI DEVOLUCIONES PASADAS LAS 72HS DE RECIBIDA LA MERCADERIA")
               ok = PyFEPDF.EstablecerParametro("custom-nota41", "Las notas de credito que se realicen por devolucion de mercaderia que no estén en garantia seran del 90% del valor")
               ok = PyFEPDF.EstablecerParametro("custom-nota42", "debido a gastos administrativos y de embalaje")
               ok = PyFEPDF.EstablecerParametro("custom-nota1", "Los precios pedidos no incluyen IVA")
        End If
        
        If rs.Fields!letra <> "B" Then
            netob = CStr(rs.Fields!neto)
            iva21b = CStr(rs.Fields!iva21)
        End If
        
        ' Agrego subtotales de IVA (uno por alicuota)
        iva_id = 5      ' Codigo para alícuota del 21%
        base_imp = CStr(Format(netob, "###0.00"))
        importe = CStr(Format(iva21b, "###0.00"))
        ok = PyFEPDF.AgregarIva(iva_id, base_imp, importe)
    
        'iva_id = 4      ' Codigo para alícuota del 21%
        'base_imp = CStr(Format(netob, "###0.00"))
        'Importe = CStr(Format(iva21b, "###0.00"))
        'ok = PyFEPDF.AgregarIva(iva_id, base_imp, Importe)
        'netob
        
        iva_id = 4      ' Codigo para alícuota del 21%
        'base_imp = CStr(Format(rs.Fields("Neto105"), "###0.00"))
        base_imp = CStr(Format(netob, "###0.00"))
        importe = CStr(Format(rs.Fields!iva105, "###0.00"))
        ok = PyFEPDF.AgregarIva(iva_id, base_imp, importe)

        
        ' Agregar cada impuesto (por ej. IIBB, retenciones, percepciones, etc.):
        tributo_id = 99         ' codigo para 99-otros tributos
        Desc = "Percepciones"
        base_imp = CStr(Format(netob, "###0.00"))
        alic = CStr(Format(rs.Fields!tasaIB, "###0.00"))                  ' alicuota (porcentaje) de este tributo
        importe = CStr(Format(rs.Fields!retenibr, "###0.00"))        ' rs.Fields!Retenibr        ' importe liquidado de este tributo
        ok = PyFEPDF.AgregarTributo(tributo_id, Desc, base_imp, alic, importe)
        
        tributo_id = 99          ' codigo para 99-otros tributo
        Desc = "No Gravado"
        base_imp = ""   'CStr(Format(netob, "###0.00"))
        alic = ""       'CStr(Format(rs.Fields!tasaIB, "###0.00"))                  ' alicuota (porcentaje) de este tributo
        importe = CStr(Format(rs.Fields!NetoNoGrav, "###0.00"))        ' CStr(Format(rs.Fields!Retenibr, "###0.00"))        ' rs.Fields!Retenibr        ' importe liquidado de este tributo
        ok = PyFEPDF.AgregarTributo(tributo_id, Desc, base_imp, alic, importe)
        
        Dim rsaxf As ADODB.Recordset
        Set rsaxf = New ADODB.Recordset
    
        sSQL = " SELECT  * From   " & IIf(p = False, " ArtXFact", "ArtXProforma") & " WHERE  IDCompbte = " & idfac & " order by id "
        rsaxf.Open sSQL, conn, adOpenStatic, adLockOptimistic
        If (rsaxf.BOF And rsaxf.EOF) = False Then
            rsaxf.MoveFirst
            Do While Not rsaxf.EOF
                'rs.MoveNext
                'Loop
                ' Agrego detalles de cada item de la factura:
                'Left(UCase(txtnombredecliente.Text) & "" + BL$, 49);   '13
                u_mtx = ""                                       ' unidades
                cod_mtx = ""                                     ' Codigo de barras
                codigo = CStr(rsaxf.Fields!Codigoart)                  ' codigo interno a imprimir (ej. "articulo")
                Ds = Left$(CStr(rsaxf.Fields!descripcion) & "" & BL$, 38)    '& Left$(CStr(rsaxf.Fields!Color) & "" & BL$, 20) & Left$(CStr(rsaxf.Fields!EnvaseLargo) & "" & BL$, 20)
                qty = CStr(Format(CInt(rsaxf.Fields!cantidad), "###"))                                                       ' cantidad
                'Item.Cant01 = CStr(Format(CInt(rsaxf.Fields!cantidad), "###"))                                                      ' cantidad
                Dato_A01 = CStr(Format(CInt(rsaxf.Fields!cantidad), "###"))
                umed = ""  '7                                         ' Codigo de unidad de medida (ej. 7 para "unidades")
                PRECIO = CStr(Format(rsaxf.Fields!PU, "###0.00"))                                                               ' precio neto (A) o iva incluido (B)
                bonif = CStr(Format(rsaxf.Fields!bonif, "###0.00"))                                                       ' importe de descuentos
                If rsaxf.Fields!Ngrav = 0 Then
                    If rs.Fields!iva105 = 0 Then
                        iva_id = 5                                       ' Codigo para alícuota del 21%
                        imp_iva = ""                                     ' importe liquidado de iva
                    Else
                        iva_id = 4                                       ' Codigo para alícuota del 21%
                        imp_iva = ""                                     ' importe liquidado de iva
                    End If
                Else
                    iva_id = ""                                       ' Codigo para alícuota del 21%
                    imp_iva = ""                                     ' importe liquidado de iva
                End If
                'Importe = CStr(Format(IIf(rs.Fields!letra = "B", rsaxf.Fields!Importe / 1.21, rsaxf.Fields!Importe), "###0.00"))                                                             ' importe total del item
                importe = CStr(Format(rsaxf.Fields!importe, "###0.00"))                                                                 ' importe total del item
                despacho = ""                           ' numero de despacho de importación
                dato_a = CStr(CInt(rsaxf.Fields!cantidad))                                                     ' primer dato adicional del item
                dato_b = ""
                dato_c = ""
                dato_d = ""
                dato_e = ""                                      ' ultimo dato adicional del item
                
                ok = PyFEPDF.AgregarDetalleItem(u_mtx, cod_mtx, codigo, Ds, qty, umed, _
                     PRECIO, bonif, iva_id, imp_iva, importe, despacho, _
                     dato_a, dato_b, dato_c, dato_d, dato_e)
            
                
                rsaxf.MoveNext
            Loop
        End If
        rsaxf.Close
End If
rs.Close
    
    ' Agrego datos adicionales fijos:
    ok = PyFEPDF.AgregarDato("logo", oEmp.Logo)
    ok = PyFEPDF.AgregarDato("EMPRESA", CStr(oEmp.RazonSocial))
    'ok = PyFEPDF.AgregarDato("MEMBRETE1", CStr(oEmp.Domicilio) & " LOC. " & CStr(oEmp.Localidad) & " - CP (" & CStr(oEmp.CP) & ") - " & CStr(oEmp.Provincia))
    'ok = PyFEPDF.AgregarDato("MEMBRETE2", "")    'CStr(oEmp.Localidad) & " - CP (" & CStr(oEmp.CP) & ") - " & CStr(oEmp.Provincia))
    'ok = PyFEPDF.AgregarDato("MEMBRETE3", "Telefono: ")
    
    ok = PyFEPDF.AgregarDato("MEMBRETE1", CStr(oEmp.Membrete1))
    ok = PyFEPDF.AgregarDato("MEMBRETE2", CStr(oEmp.Membrete2))
    ok = PyFEPDF.AgregarDato("MEMBRETE3", CStr(oEmp.Membrete3))
    
    ok = PyFEPDF.AgregarDato("CUIT", CStr(oEmp.CUIT))
    ok = PyFEPDF.AgregarDato("IIBB", CStr(oEmp.IIBBFormateado))
    ok = PyFEPDF.AgregarDato("IVA", CStr(oEmp.CondIVATexto))
    ok = PyFEPDF.AgregarDato("INICIO", CStr(oEmp.InicioActividades))
    
    
    ok = PyFEPDF.AgregarDato("ObservacionesGenerales1", "")
    ok = PyFEPDF.AgregarDato("ObservacionesGenerales2", "")
    ok = PyFEPDF.AgregarDato("ObservacionesGenerales3", "")
    ' Cargo el formato desde el archivo CSV (opcional)
    ' (carga todos los campos a utilizar desde la planilla)
    'ok = PyFEPDF.CargarFormato(PyFEPDF.InstallDir + "\factura.csv")
    If p = False Then
        If cpteFcc = 1 Then
            ok = PyFEPDF.CargarFormato(oEmp.Plantillas & "\factura.csv")
        Else
            'ok = PyFEPDF.CargarFormato(oEmp.Plantillas & "\facturaNCND.csv")
            ok = PyFEPDF.CargarFormato(oEmp.Plantillas & "\factura.csv")
        End If
    Else
        ok = PyFEPDF.CargarFormato(oEmp.Plantillas & "\FCProforma.csv")
    End If
    
    'ok = PyFEPDF.CargarFormato(PyFEPDF.InstallDir + "\plantillas\factura.csv")
    
    ' Agrego campos manualmente (opcional):
    'Nombre = "prueba"
    'Tipo = "T"           ' "T" texto, "L" lineas, "I" imagen, etc.
    'X1 = 50: Y1 = 150: X2 = 150: Y2 = 255   ' coordenadas (en milimetros)
    'Font = "Arial": Size = 20: Bold = 1: Italic = 1: Underline = 1 ' tipo de letra
    'foreground = "000000": background = "FFFFFF"    ' colores de frente y fondo
    'Align = "C" ' Alineación: Centrado, Izquierda, Derecha
    'prioridad = 2 ' Orden Z, menor prioridad se dibuja primero (para superposiciones)
    'Text = ""
    'ok = PyFEPDF.AgregarCampo(Nombre, Tipo, X1, Y1, X2, Y2, _
                        Font, Size, Bold, Italic, Underline, _
                        foreground, background, _
                        Align, Text, priority)

    ' Agrego campos manualmente (opcional):
    'Nombre = "prueba"
    'Tipo = "T"           ' "T" texto, "L" lineas, "I" imagen, etc.
    'X1 = 50: Y1 = 150: X2 = 150: Y2 = 255   ' coordenadas (en milimetros)
    'Font = "Arial": Size = 20: Bold = 1: Italic = 1: Underline = 1 ' tipo de letra
    'foreground = "000000": background = "FFFFFF"    ' colores de frente y fondo
    'Align = "C" ' Alineación: Centrado, Izquierda, Derecha
    'prioridad = 2 ' Orden Z, menor prioridad se dibuja primero (para superposiciones)
    'Text = ""
    'ok = PyFEPDF.AgregarCampo(Nombre, Tipo, X1, Y1, X2, Y2, _
                        Font, Size, Bold, Italic, Underline, _
                        foreground, background, _
                        Align, Text, priority)

    
    ' Creo plantilla para esta factura (papel A4 vertical):
    
    
    papel = "A4" ' o "letter" para carta, "legal" para oficio
    orientacion = "portrait" ' o landscape (apaisado)
    ok = PyFEPDF.CrearPlantilla(papel, orientacion)
    num_copias = oEmp.CondCopias  ' copias segun la empresa (CondCopias)
    lineas_max = 30 ' cantidad de linas de items por página
    qty_pos = "izq" ' (cantidad a la izquierda de la Descripcion del artículo)
    ' Proceso la plantilla
    
    
    
    
    'Dim PyI25 As Object
    'Set PyI25 = CreateObject("PyI25")
    '' cuit, tipo_cbte, punto_vta, cae, fch_venc_cae
    'barras = "20267565393 0240016120303473904220110529"
    '' calculo digito verificador:
    'barras = barras + PyI25.DigitoVerificadorModulo10(barras)
    '' genero imagen en png, aspecto 1x para ver en pantalla o por mail
    'ok = PyI25.GenerarImagen(barras, "C:\barras.png")
    '' formato en jpg, aspecto 3x más ancho para imprimir o incrustar:
    'ok = PyI25.GenerarImagen(barras, "c:\barras.jpg", 9, 0, 90, "JPEG")
    ok = PyFEPDF.ProcesarPlantilla(num_copias, lineas_max, qty_pos)
    
    ' Genero el PDF de salida según la plantilla procesada
    Salida = compbteFE  '    "factura.pdf"
    ok = PyFEPDF.GenerarPDF(oEmp.CarpetaSalida & "\Facturas\" & Salida)
    'ok = PyFEPDF.GenerarPDF(Salida)
    ' Abro el visor de PDF y muestro lo generado
    ' (es necesario tener instalado Acrobat Reader o similar)
    'Imprimir = False ' cambiar a True para que lo envie directo a la impresora
    IMPRIMIR = PPRINT
    ok = PyFEPDF.MostrarPDF(oEmp.CarpetaSalida & "\Facturas\" & Salida, IMPRIMIR)
    Exit Sub
ManejoError:
    ' Si hubo error:
    Debug.Print Err.Description            ' Descripcion error afip
    Debug.Print Err.Number - vbObjectError ' codigo error afip
    Select Case MsgBox(Err.Description, vbCritical + vbRetryCancel, "Error:" & Err.Number - vbObjectError & " en " & Err.Source)
        Case vbRetry
            Debug.Print PyFEPDF.Excepcion
            Debug.Print PyFEPDF.Traceback
            Debug.Assert False
            Resume
        Case vbCancel
            Debug.Print Err.Description
    End Select
    Debug.Assert False




End Sub










Private Function cuitarba(a As String) As String

Dim i As Integer
Dim st As String
st = Trim$(a)

For i = 1 To Len(st)
    If Not Mid$(a, i, 1) = "-" Then
        cuitarba = cuitarba & Mid$(a, i, 1)
    End If
Next i


End Function























Sub GenerarCodigodeBarras(idfac As Long)


Dim i As Integer





Dim conn As ADODB.Connection
Set conn = New ADODB.Connection

Dim rs As ADODB.Recordset
Set rs = New ADODB.Recordset

Dim rsDetalle As ADODB.Recordset
Set rsDetalle = New ADODB.Recordset


Dim aux As String


conn.ConnectionString = Connect
conn.Open

Dim sSQL As String
Dim tipocbte As String
Dim nrodoc As String
Dim puntovta As String
Dim cbtenro As String
Dim fFecha As String
Dim caefact   As String
Dim fechavtocae  As String

Dim tipocbteleyenda As String

Dim txtoriginal As String


sSQL = "select * from ctacte where id= " & idfac
rs.Open sSQL, conn, adOpenDynamic

If (rs.BOF And rs.EOF) = False Then
    
    If rs.Fields!tipo = 1 Then
        If rs.Fields!letra = "A" Then
            tipocbte = 1
        Else
            tipocbte = 6
        End If
    
        tipocbteleyenda = "F A C T U R A"
        
        
    ElseIf rs.Fields!tipo = 2 Then
        If rs.Fields!letra = "A" Then
            tipocbte = 2
        Else
            tipocbte = 7
        End If
        
        tipocbteleyenda = "N O T A   D E   D E B I T O"
    
    ElseIf rs.Fields!tipo = 3 Then
        If rs.Fields!letra = "A" Then
            tipocbte = 3
        Else
            tipocbte = 8
        End If
        
        tipocbteleyenda = "N O T A   D E   C R E D I T O"
        
    End If

    tipocbte = Format(tipocbte, "00")
    puntovta = CStr(Format(rs.Fields!NroSuc, "0000"))
    cbtenro = CStr(Format(rs.Fields!NrocpteFE, "00000000"))
    fFecha = CStr(rs.Fields!fecha)
    Dim cuitx As String
    cuitx = cuitarba(rs.Fields!NroCuit)
    nrodoc = cuitx
    If IsNull(rs.Fields!cae) Then
        caefact = ""
        fechavtocae = ""
    Else
        caefact = IIf(IsNull(rs.Fields!cae), "", CStr(rs.Fields!cae))
        fechavtocae = IIf(IsNull(rs.Fields!fvtocae), "", CStr(rs.Fields!fvtocae))
    End If
    
    'MsgBox Left$(fechavtocae, 4) & "/" & Mid$(fechavtocae, 5, 2) & "/" & Mid$(fechavtocae, 7, 2)
    
    
    
    
    
    
    
    
    Dim PyI25 As Object
    Set PyI25 = CreateObject("PyI25")
    ' cuit, tipo_cbte, punto_vta, cae, fch_venc_cae
    'barras = "20267565393 02 4001 61203034739042 2011 05 29"
    barras = "30714142557" & tipocbte & "0002" & caefact & fechavtocae
    ' calculo digito verificador:
    barras = barras + PyI25.DigitoVerificadorModulo10(barras)
    
    
    
    
    ' genero imagen en png, aspecto 1x para ver en pantalla o por mail
    'ok = PyI25.GenerarImagen(barras, "C:\barrass.png")
    ' formato en jpg, aspecto 3x más ancho para imprimir o incrustar:
    ok = PyI25.GenerarImagen(barras, "c:\barras.jpg", 9, 0, 90, "JPEG")
    frmFACTELETRO.Picture1 = LoadPicture("c:\barras.jpg")
    '.Picture = LoadPicture("c:\paisaje.jpg")
    
    
    For i = 1 To 3

        With Printer
            Printer.PaperSize = vbPRPSA4
            Printer.ScaleMode = vbCentimeters
            Printer.Orientation = 1
            Printer.Font.Underline = False
            'Printer.Font.Bold = False

            Printer.FontName = "Times New Roman"
            Printer.FontSize = 30
            Printer.FontBold = True
            'Printer.Line (0, 0)-(17, 0)
            'Printer.Line (0, 0)-(0, 22)
            .CurrentY = 0.7
            .CurrentX = 10.2
            Printer.Print "A"
            
            Printer.FontSize = 8
            Printer.FontBold = True
        
            .CurrentY = 1.7
            .CurrentX = 10.2
            Printer.Print "Codigo"
            .CurrentY = .CurrentY
            .CurrentX = 10.2
            Printer.Print " N° " & Format(tipocbte, "00")
    
            
            
            
            
            If i = 1 Then
                txtoriginal = "ORIGINAL"
            
            ElseIf i = 2 Then
                txtoriginal = "DUPLICADO"
            
            ElseIf i = 3 Then
                txtoriginal = "TRIPLICADO"
            End If
            
            .CurrentY = 0.8
            .CurrentX = 15
            Printer.Print txtoriginal
            
            
            
            
            Printer.FontSize = 12
            Printer.FontBold = True
            
            .CurrentY = 1.7
            .CurrentX = 13
            Printer.Print tipocbteleyenda
    
            .CurrentY = .CurrentY + 0.1
            .CurrentX = 13
            Printer.Print "N° " & puntovta & " - " & cbtenro
        
        
            .CurrentY = .CurrentY + 0.1
            .CurrentX = 13
            Printer.Print "FECHA " & fFecha
        
            Printer.FontSize = 10
            Printer.FontBold = False
        
            .CurrentY = 5.9
            .CurrentX = 0.8
            Printer.Print "Sres. " & rs.Fields!codigo & " - " & rs.Fields!Nombre
            
            .CurrentY = .CurrentY + 0.3
            
            
            .CurrentX = 0.8
            Printer.Print "DOMICILIO " & rs.Fields!Domicilio;
            
            .CurrentX = 12
            Printer.Print "LOCALIDAD " & rs.Fields!Localidad & "  C.P. " & rs.Fields!CodigoPos
            
            .CurrentY = .CurrentY + 0.3
            
            .CurrentX = 0.8
            Printer.Print "I.V.A: " & rs.Fields!CondIVA;
            .CurrentX = 12
            Printer.Print "C.U.I.T.: " & rs.Fields!NroCuit
            
            .CurrentY = .CurrentY + 0.3
            
            .CurrentX = 0.8
            Printer.Print "CONDICIONES DE VENTA:  CONTADO";
            .CurrentX = 12
            Printer.Print "REMITO N°: "
        
        
            .CurrentY = 9.6
        
        
            sSQL = " SELECT * From ArtXFact Where IDCompbte= " & idfac & " ORDER BY Artxfact.ID "
            rsDetalle.Open sSQL, conn, adOpenDynamic
            If (rsDetalle.BOF And rsDetalle.EOF) = False Then
                rsDetalle.MoveFirst
                Do While Not rsDetalle.EOF
                    
                    aux = Right("00,000", Len(Format(rsDetalle.Fields!cantidad, "#,##0")))
                    Printer.CurrentX = 1 + Printer.TextWidth("00,000") - Printer.TextWidth(aux)
                    Printer.Print Format(rsDetalle.Fields!cantidad, "#,##0");
            
                    .CurrentX = 5
                    Printer.Print rsDetalle.Fields!descripcion;
                
                    aux = Right("00,000.00", Len(Format(rsDetalle.Fields!PU, "#,##0.00")))
                    Printer.CurrentX = 14 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
                    Printer.Print Format(rsDetalle.Fields!PU, "#,##0.00");
                
            
                    aux = Right("00,000.00", Len(Format(rsDetalle.Fields!importe, "#,##0.00")))
                    Printer.CurrentX = 18 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
                    Printer.Print Format(rsDetalle.Fields!importe, "#,##0.00")
                
                
                
                
                    'aux = Right("00,000.00", Len(Format(gridDetalle.TextMatrix(nDesp, 4), "#,##0.00")))
                    'Printer.CurrentX = 1.3 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
                    'Printer.Print Format(gridDetalle.TextMatrix(nDesp, 4), "#,##0.00");
                    
                    rsDetalle.MoveNext
                    
                    
                Loop
            End If
        
            rsDetalle.Close
        
            Printer.FontSize = 12
            Printer.FontBold = False
        
            .CurrentY = 23.2
            
            .CurrentX = 0.8
            
            Printer.Print "Domicilio fiscal "
            
            .CurrentX = 0.8
            
            Printer.Print "Av. Galicia 581  - Avellaneda - Pcia. de BS. AS."
            
            
            Printer.FontSize = 12
            Printer.FontBold = False
        
            .CurrentY = 23.2
            
            .CurrentX = 12
            Printer.Print "SUBTOTAL";
        
            aux = Right("00,000.00", Len(Format(rs.Fields!neto, "#,##0.00")))
            Printer.CurrentX = 18 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
            Printer.Print Format(rs.Fields!neto, "#,##0.00")
        
            
            If tipocbteleyenda = "N O T A   D E   D E B I T O" Then
                .CurrentY = .CurrentY + 0.3
                .CurrentX = 12
                Printer.Print "NO GRAVADO";
                aux = Right("00,000.00", Len(Format(rs.Fields!NetoNoGrav, "#,##0.00")))
                Printer.CurrentX = 18 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
                Printer.Print Format(rs.Fields!NetoNoGrav, "#,##0.00")
            End If
            
            .CurrentY = .CurrentY + 0.3
            .CurrentX = 12
            Printer.Print "IVA INSCRIPTO  21 % ";
            aux = Right("00,000.00", Len(Format(rs.Fields!iva21, "#,##0.00")))
            Printer.CurrentX = 18 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
            Printer.Print Format(rs.Fields!iva21, "#,##0.00")
        
        
        
            .CurrentY = .CurrentY + 0.3
            .CurrentX = 12
            Printer.Print "PERC. IIBB ";
            aux = Right("00,000.00", Len(Format(rs.Fields!retenibr, "#,##0.00")))
            Printer.CurrentX = 18 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
            Printer.Print Format(rs.Fields!retenibr, "#,##0.00")
        
        
        
        
        
            Printer.FontSize = 12
            Printer.FontBold = True
        
            .CurrentY = .CurrentY + 0.3
            .CurrentX = 12
        
            Printer.Print "TOTAL ";
            aux = Right("00,000.00", Len(Format(rs.Fields!total, "#,##0.00")))
            Printer.CurrentX = 18 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
            Printer.Print Format(rs.Fields!total, "#,##0.00")

            
            
            
            
            
            .CurrentY = 26
            .CurrentX = 1
            Printer.FontSize = 11
            Printer.FontBold = True
            Printer.Print "C.A.E. N° " & caefact & " " & " Fecha Vto. CAE:  " & Mid$(fechavtocae, 7, 2) & "/" & Mid$(fechavtocae, 5, 2) & "/" & Left$(fechavtocae, 4)
            Printer.PaintPicture frmFACTELETRO.Picture1.Picture, 1, 26.5, 800, 400, , , 2500, 1400
            .CurrentY = 27.2
            .CurrentX = 3
            Printer.FontSize = 8
            Printer.FontBold = True
            Printer.Print barras
            Printer.FontSize = 10
            Printer.FontBold = False
        
        
        
        
        
            'Printer.PaintPicture ImgVISTA.Picture, 0, .CurrentY, 1700, 700, , , 3000, 1500
        
            .EndDoc
    
        End With
    Next i
End If
rs.Close


    'Exit Sub
'ManejoError:



End Sub





Private Function fechaaltacliente(n As Long) As String
    
    
Dim sql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset
    
    
Dim conn As ADODB.Connection
Set conn = New ADODB.Connection

conn.ConnectionString = Connect
conn.Open
    

sql = " SELECT  *  From Clientes WHERE  id = " & n
rs.Open sql, conn, adOpenStatic, adLockOptimistic

If (rs.BOF And rs.EOF) = False Then
    
    
   'fechaaltacliente = Format(rs.Fields!FIngreso, "MM/YYYY")
    

End If

rs.Close
conn.Close


End Function











Sub generaPDFfacturaPPara()

' Crear objeto interface para generación de F.E. en PDF
Set PyFEPDF = CreateObject("PyFEPDF")
Debug.Print PyFEPDF.Version
Debug.Print PyFEPDF.InstallDir
    
' CUIT del emisor
PyFEPDF.CUIT = "33693450239"

' establezco formatos (cantidad de decimales):
PyFEPDF.FmtCantidad = "0.4"
PyFEPDF.FmtPrecio = "0.2"

' Datos del encabezado de la factura:
tipo_cbte = 1       ' Factura A
punto_vta = 40000    ' prefijo
cbte_nro = 12345678 ' número de factura
fecha = "20110327"
Concepto = 3
' datos del cliente:
tipo_doc = 80: nro_doc = "30000000007"
nombre_cliente = "Joao Da Silva"
domicilio_cliente = "Rua 76 km 34.5 Alagoas"
pais_dst_cmp = 16 ' Codigo para exportación
id_impositivo = "PJ54482221-l"
' totales del comprobante:
imp_total = "122.00": imp_tot_conc = "0.00"
imp_neto = "100.00": imp_iva = "21.00"
imp_trib = "1.00": imp_op_ex = "0.00": imp_subtotal = "100.00"



fecha_cbte = fecha
fecha_venc_pago = fecha
' Fechas del período del servicio facturado
fecha_serv_desde = fecha

fecha_serv_hasta = fecha



moneda_id = "PES": moneda_ctz = "1.000"
obs_generales = "Observaciones Generales, texto libre"
obs_comerciales = "Observaciones Comerciales, texto libre"
moneda_id = "012"
moneda_ctz = 0.5
forma_pago = "30 dias"
incoterms = "FOB" ' termino de comercio exterior para exportación
idioma_cbte = 1   ' idioma para exportación (no usado por el momento)
motivos_obs = "11" ' motivo de observación (F136 y otros)

' Codigo de Autorización Electrónica y fecha de vencimiento:
' (para facturas tradicionales, no imprimir el CAE ni Codigo de barras)
cae = "61123022925855"
fecha_vto_cae = "20110320"

' Creo la factura (internamente en la interfaz)
ok = PyFEPDF.CrearFactura( _
    Concepto, tipo_doc, nro_doc, tipo_cbte, punto_vta, _
    cbte_nro, imp_total, imp_tot_conc, imp_neto, _
    imp_iva, imp_trib, imp_op_ex, fecha_cbte, fecha_venc_pago, _
    fecha_serv_desde, fecha_serv_hasta, _
    moneda_id, moneda_ctz, cae, fecha_vto_cae, id_impositivo, _
    nombre_cliente, domicilio_cliente, pais_dst_cmp, _
    obs_comerciales, obs_generales, forma_pago, incoterms, _
    idioma_cbte, motivos_obs)

' Parametros adicionales del encabezado:

ok = PyFEPDF.EstablecerParametro("localidad_cliente", "Hurlingham")
ok = PyFEPDF.EstablecerParametro("provincia_cliente", "Buenos Aires")

' Leyenda "Comprobante Autorizado" (verificar previamente con WSCDC o similar)

ok = PyFEPDF.EstablecerParametro("resultado", "A")

' Agregar comprobantes asociados (si es una NC/ND):
'tipo = 19
'pto_vta = 2
'nro = 1234
'pyfepdf.AgregarCmpAsoc(tipo, pto_vta, nro)

' Agrego subtotales de IVA (uno por alicuota)
iva_id = 5      ' Codigo para alícuota del 21%
base_imp = 100  ' importe neto sujeto a esta alícuota
importe = 21    ' importe liquidado de iva
ok = PyFEPDF.AgregarIva(iva_id, base_imp, importe)

' Agregar cada impuesto (por ej. IIBB, retenciones, percepciones, etc.):
tributo_id = 99         ' codigo para 99-otros tributos
Desc = "Impuesto Municipal Matanza"
base_imp = "100.00"     ' importe sujeto a este tributo
alic = "1.00"           ' alicuota (porcentaje) de este tributo
importe = "1.00"        ' importe liquidado de este tributo
ok = PyFEPDF.AgregarTributo(tributo_id, Desc, base_imp, alic, importe)

' Agrego detalles de cada item de la factura:
u_mtx = 123456              ' unidades
cod_mtx = 1234567890123#    ' Codigo de barras
codigo = "P0001"            ' codigo interno a imprimir (ej. "articulo")
Ds = "Descripcion del producto P0001"
qty = 2                     ' cantidad
umed = 7                    ' Codigo de unidad de medida (ej. 7 para "unidades")
PRECIO = 100                ' precio neto (A) o iva incluido (B)
bonif = 0                   ' importe de descuentos
iva_id = 5                  ' Codigo para alícuota del 21%
imp_iva = 42                ' importe liquidado de iva
importe = 242               ' importe total del item
despacho = "Nº 123456"      ' numero de despacho de importación
ok = PyFEPDF.AgregarDetalleItem(u_mtx, cod_mtx, codigo, Ds, qty, umed, _
        PRECIO, bonif, iva_id, imp_iva, importe, despacho)




'Ds = "Descuento general"
'umed = 99
'PRECIO = -100
'imp_iva = -21
'Importe = -121
'ok = PyFEPDF.AgregarDetalleItem("", "", "", Ds, 0, umed, _
'         PRECIO, 0, iva_id, imp_iva, Importe)
'



            



' Agrego datos adicionales fijos:
ok = PyFEPDF.AgregarDato("logo", PyFEPDF.InstallDir + "\fpdf.png")
ok = PyFEPDF.AgregarDato("EMPRESA", "Empresa de Prueba")
ok = PyFEPDF.AgregarDato("MEMBRETE1", "Direccion de Prueba")
ok = PyFEPDF.AgregarDato("MEMBRETE2", "Capital Federal")
ok = PyFEPDF.AgregarDato("ObservacionesGenerales1", "Nota al pie1")

' Cargo el formato desde el archivo CSV (opcional)
' (carga todos los campos a utilizar desde la planilla)
ok = PyFEPDF.CargarFormato(PyFEPDF.InstallDir + "\factura.csv")

' Agrego campos manualmente (opcional):
Nombre = "prueba": tipo = "T"           ' "T" texto, "L" lineas, "I" imagen, etc.
X1 = 50: Y1 = 150: X2 = 150: Y2 = 255   ' coordenadas (en milimetros)
Font = "Arial": Size = 20: Bold = 1: Italic = 1: Underline = 1 ' tipo de letra
foreground = "000000": Background = "FFFFFF"    ' colores de frente y fondo
Align = "C" ' Alineación: Centrado, Izquierda, Derecha
prioridad = 2 ' Orden Z, menor prioridad se dibuja primero (para superposiciones)
Text = "¡prueba!"
ok = PyFEPDF.AgregarCampo(Nombre, tipo, X1, Y1, X2, Y2, _
                    Font, Size, Bold, Italic, Underline, _
                    foreground, Background, _
                    Align, Text, Priority)

' completo campos personalizados de la plantilla:
ok = PyFEPDF.AgregarDato("custom-nro-cli", "Cod.123")
ok = PyFEPDF.AgregarDato("custom-pedido", "1234")
ok = PyFEPDF.AgregarDato("custom-remito", "12345")
ok = PyFEPDF.AgregarDato("custom-transporte", "Camiones Ej. SRL")

' Creo plantilla para esta factura (papel A4 vertical):
papel = "A4" ' o "letter" para carta, "legal" para oficio
orientacion = "portrait" ' o landscape (apaisado)
ok = PyFEPDF.CrearPlantilla(papel, orientacion)
num_copias = 3  ' original, duplicado y triplicado
lineas_max = 24 ' cantidad de linas de items por página
qty_pos = "izq" ' (cantidad a la izquierda de la Descripcion del artículo)
' Proceso la plantilla
ok = PyFEPDF.ProcesarPlantilla(num_copias, lineas_max, qty_pos)
' Genero el PDF de salida según la plantilla procesada
Salida = "factura.pdf"
ok = PyFEPDF.GenerarPDF(Salida)

' Abro el visor de PDF y muestro lo generado
' (es necesario tener instalado Acrobat Reader o similar)
IMPRIMIR = False ' cambiar a True para que lo envie directo a la impresora
ok = PyFEPDF.MostrarPDF(Salida, IMPRIMIR)

End Sub






