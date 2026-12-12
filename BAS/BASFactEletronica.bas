Attribute VB_Name = "FactEletronica"


Private Function cuitsolonumeros(a As String) As String
Dim i As Integer
Dim st As String

st = Trim$(a)
For i = 1 To Len(st)
    If Not Mid$(st, i, 1) = "-" Then
        cuitsolonumeros = cuitsolonumeros & Mid$(a, i, 1)
    End If
Next i
End Function

Public Sub ControlarExcepcion(Obj As Object)
    ' Nueva funcion para verificar que no haya habido errores:
    On Error GoTo 0
    If Obj.Excepcion <> "" Then
        ' Depuración (grabar a un archivo los detalles del error)
        fd = FreeFile
        Open "c:\excepcion.txt" For Append As fd
        Print #fd, Obj.Excepcion
        Print #fd, Obj.Traceback
        Print #fd, Obj.XmlRequest
        Print #fd, Obj.XmlResponse
        Close fd
        MsgBox Obj.Excepcion, vbExclamation, "Excepción"
        End
    End If
End Sub

Private Function CUITFE(a As String) As String
Dim i As Integer
Dim st As String
st = Trim$(a)
For i = 1 To Len(st)
    If Not Mid$(a, i, 1) = "-" Then
        CUITFE = CUITFE & Mid$(a, i, 1)
    End If
Next i
End Function

Public Sub PRODUCCIONPIDOCAEWSFEv1(idfac As Long)
    Dim netob As Double
    Dim iva21b As Double
    Dim tasn As Boolean
    Dim autorizadocae As Boolean
    Dim caefact As String
    Dim nrocptecae As String
    Dim ffactcae As String
    Dim fvtocae As String
    Dim compbteFE As String
    
    Dim WSAA As Object
    Dim WSFEv1 As Object
    Dim conn As ADODB.Connection
    Set conn = New ADODB.Connection
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim sSQL As String
    
    iva21b = 0
    netob = 0
    tasn = False
    autorizadocae = False
    caefact = ""
    nrocptecae = ""
    ffactcae = ""
    fvtocae = ""
    
    conn.ConnectionString = Connect
    conn.Open
    
    sSQL = "select * from ctacte where id=" & idfac
    rs.Open sSQL, conn, adOpenDynamic
    
    If (rs.BOF And rs.EOF) = False Then

        On Error GoTo ManejoError
        
        Dim tipoPuesto As Long
        Dim sucursalActual As Long
        Dim flatoActual As Long
        Dim esTipoValido As Boolean

        esTipoValido = True

        ' Obtener sucursal y modalidad del comprobante.
        sucursalActual = CLng(rs.Fields!NroSuc)
        flatoActual = CLng(rs.Fields!flato)

        ' Traducir el tipo interno al tipo de la tabla
        ' PuestosVentaXComprobantes.
        Select Case CLng(rs.Fields!tipo)
            Case 1
                If UCase$(Trim$(rs.Fields!letra)) = "A" Then
                    tipoPuesto = 1
                Else
                    tipoPuesto = 6
                End If

            Case 2
                If UCase$(Trim$(rs.Fields!letra)) = "A" Then
                    tipoPuesto = 2
                Else
                    tipoPuesto = 7
                End If
            Case 3
                If UCase$(Trim$(rs.Fields!letra)) = "A" Then
                    tipoPuesto = 3
                Else
                    tipoPuesto = 8
                End If

            Case Else
                esTipoValido = False
        End Select

    ' Si es un tipo de comprobante que manejamos,
    ' verificamos si pertenece al puesto del usuario.
    If esTipoValido Then

        If Not EsComprobantePropio( _
                    conn, _
                    nIdGLOBAL_ActualUser, _
                    nIdGLOBAL_ActualPuesto, _
                    sucursalActual, _
                    tipoPuesto, _
                    flatoActual) Then

            ' No existe relación: comprobante externo.
            If AutorizarComprobanteManual(conn, idfac) Then
                Debug.Print "Comprobante autorizado manualmente. ID: "; idfac
            End If

            rs.Close
            conn.Close

            Exit Sub

        End If

    End If

    '--------------------------------------------------
    ' A PARTIR DE ACÁ CONTINÚA TU CÓDIGO ORIGINAL
    ' DE AUTORIZACIÓN MEDIANTE ARCA.
    '--------------------------------------------------
        ' Crear objeto interface Web Service Autenticación y Autorización
        Set WSAA = CreateObject("WSAA")
        'Debug.Print WSAA.Version
        If WSAA.Version < "2.04" Then
            MsgBox "Debe instalar una versión más actualizada "
            End
        End If

        ' deshabilito errores no manejados (version 2.04 o superior)
        WSAA.LanzarExcepciones = False
        
        
        Dim oEmp As CEmpresas
        Set oEmp = New CEmpresas
        oEmp.Cargar
        
        Dest = "C=AR, O=" & oEmp.RazonSocial & ", SERIALNUMBER=CUIT " & oEmp.CuitSinGuiones & ", CN= " & oEmp.persona_ref
        
        token = ""
        Sign = ""

        ' busco un ticket de acceso previamente almacenado:
        If Dir(oEmp.CarpetaSalida & "\ta.xml") <> "" Then
            ' leo el xml almacenado del archivo
            Open oEmp.CarpetaSalida & "\ta.xml" For Input As #1
            Line Input #1, ta_xml
            Close #1
            ' analizo el ticket de acceso previo:
            ok = WSAA.AnalizarXml(ta_xml)
            ' verifico que el destino corresponda (CUIT)
            
            Debug.Assert WSAA.ObtenerTagXml("destination") = Dest
            
            ' verificar CUIT
            If Not WSAA.Expirado() Then
                ' puedo reusar el ticket de acceso:
                token = WSAA.ObtenerTagXml("token")
                Sign = WSAA.ObtenerTagXml("sign")
                
                'MsgBox token
                'MsgBox Sign
                
                tasn = True
                
                
            End If
        End If
        
        If token = "" Or Sign = "" Then
            
            ' Generar un Ticket de Requerimiento de Acceso (TRA) para WSFEv1
            ttl = 36000 ' tiempo de vida = 10hs hasta expiración
            tra = WSAA.CreateTRA("wsfe", ttl)
            ControlarExcepcion WSAA
            Debug.Print tra
    
            ' Especificar la ubicacion de los archivos certificado y clave privada
            Path = Connectrpt & "Certificados\"      ' CurDir() + "\"
            ' Certificado: certificado es el firmado por la AFIP
            ' ClavePrivada: la clave privada usada para crear el certificado
        
            Certificado = "FEcrt.crt" ' certificado de prueba
            ClavePrivada = "FEclave.key" ' clave privada de prueb

        
            ' Generar el mensaje firmado (CMS)
            cms = WSAA.SignTRA(tra, Path + Certificado, Path + ClavePrivada)
            ControlarExcepcion WSAA
            Debug.Print cms
        
            'Ambiente de prueba (Testing/Homologación): WS Autenticación y Autorización:
            'https://wsaahomo.afip.gov.ar/ws/services/LoginCmsWS
            'Facturación Electrónica:
            'https://wswhomo.afip.gov.ar/wsfev1/service.asmx
        
            'Ambiente real (Producción): WS Autenticación y Autorización:
            'https://wsaa.afip.gov.ar/ws/services/LoginCmsWS
            'Facturación Electrónica:
            'https://servicios1.afip.gov.ar/wsfev1/service.asmx
        
            ' Conectarse con el webservice de autenticación:
            cache = ""
            proxy = "" '"usuario:clave@localhost:8000"
            wrapper = "" ' libreria http (httplib2, urllib2, pycurl)
            cacert = WSAA.InstallDir & "\conf\afip_ca_info.crt" ' certificado de la autoridad de certificante
        
            'wsdl = "https://wsaahomo.afip.gov.ar/ws/services/LoginCms?wsdl"
            wsdl = "https://wsaa.afip.gov.ar/ws/services/LoginCms"
        
            'ok = WSAA.Conectar(cache, WSDL, proxy, wrapper, cacert) ' Homologación
            ok = WSAA.Conectar(cache, wsdl, proxy, wrapper, False) ' Homologación
            
            
            
            ControlarExcepcion WSAA
    
            ' Llamar al web service para autenticar:
            ta = WSAA.LoginCMS(cms)
            'ControlarExcepcion WSAA
            
            ta_xml = ta   ' WSAA.LoginCMS(cms)
            If ta_xml <> "" Then
                ' guardo el ticket de acceso en el archivo
                Open oEmp.CarpetaSalida & "\ta.xml" For Output As #1
                Print #1, ta_xml
                Close #1
            End If
            
            ' Imprimir el ticket de acceso, ToKen y Sign de autorización
            Debug.Print ta
            Debug.Print "Token:", WSAA.token
            Debug.Print "Sign:", WSAA.Sign
    
            ' Una vez obtenido, se puede usar el mismo token y sign por 10 horas
            ' (este período se puede cambiar)
            ' revisar WSAA.Expirado() y en dicho caso tramitar nuevo TA
        End If
    
        ' Crear objeto interface Web Service de Factura Electrónica de Mercado Interno
        Set WSFEv1 = CreateObject("WSFEv1")
        Debug.Print WSFEv1.Version
        If WSAA.Version < "1.12" Then
            MsgBox "Debe instalar una versión mas actualizada de WSFEv1!"
            End
        End If
        'Debug.Print WSFEv1.InstallDir
    
        ' Setear tocken y sing de autorización (pasos previos)
        'WSFEv1.token = WSAA.token
        'WSFEv1.Sign = WSAA.Sign
    
        If tasn = True Then
            WSFEv1.token = token
            WSFEv1.Sign = Sign
        Else
            WSFEv1.token = WSAA.token
            WSFEv1.Sign = WSAA.Sign
        End If

        ' CUIT del emisor (debe estar registrado en la AFIP)
        WSFEv1.CUIT = oEmp.CuitSinGuiones
        
        ' deshabilito errores no manejados
        WSFEv1.LanzarExcepciones = False
    
        ' Conectar al Servicio Web de Facturación
        proxy = "" ' "usuario:clave@localhost:8000"
        
        
        'wsdl = "https://wswhomo.afip.gov.ar/wsfev1/service.asmx?WSDL"
        
        wsdl = "https://servicios1.afip.gov.ar/wsfev1/service.asmx?WSDL"
        
        cache = "" 'Path
        wrapper = "" ' libreria http (httplib2, urllib2, pycurl)
        cacert = WSAA.InstallDir & "\conf\afip_ca_info.crt" ' certificado de la autoridad de certificante (solo pycurl)
    
        'ok = WSFEv1.Conectar(cache, WSDL, proxy, wrapper, cacert) ' homologación
        ok = WSFEv1.Conectar(cache, wsdl, proxy, wrapper, False) ' homologación
        
        Debug.Print WSFEv1.Version
        ControlarExcepcion WSFEv1
    
        ' mostrar bitácora de depuración:
        Debug.Print WSFEv1.DebugLog
    
        ' Llamo a un servicio nulo, para obtener el estado del servidor (opcional)
        WSFEv1.Dummy
        ControlarExcepcion WSFEv1
        Debug.Print "appserver status", WSFEv1.AppServerStatus
        Debug.Print "dbserver status", WSFEv1.DbServerStatus
        Debug.Print "authserver status", WSFEv1.AuthServerStatus
       
        
        '<AL> Inicio 20.04.2025
        'TipoCamioAfip = WSFEv1.ParamGetCotizacion("DOL", "20250403")
        'Debug.Print WSFEv1.XmlRequest
        'Debug.Print WSFEv1.XmlResponse
        'MsgBox TipoCambioAfip
        '<AL> FIN 20.04.2025
        
        
        ' Establezco los valores de la factura a autorizar:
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
        
        
        punto_vta = CStr(rs.Fields!NroSuc)
        cbte_nro = WSFEv1.CompUltimoAutorizado(tipo_cbte, punto_vta)
        
        If rs.Fields!nrocompbte <> "00000000" Then
            If CLng(rs.Fields!nrocompbte) - 1 <> CLng(cbte_nro) Then
                
                Dim caeConsulta As String
                Dim cbte_nroConsulta As String
                Dim WTotal As Double
                Dim WFecha As String
                
                Dim WFechaCC As String
                
                
                cbte_nroConsulta = rs.Fields!nrocompbte
                caeConsulta = WSFEv1.CompConsultar(tipo_cbte, punto_vta, cbte_nroConsulta)
                
                'Debug.Print "Fecha Comprobante:", WSFEv1.FechaCbte
                'Debug.Print "Fecha Vencimiento CAE", WSFEv1.Vencimiento
                'Debug.Print "Importe Total:", WSFEv1.ImpTotal
                
                If caeConsulta <> "" Then
                    
                    WTotal = CDbl(WSFEv1.ImpTotal)
                    WFecha = WSFEv1.FechaCbte
                    WFechaCC = Format(rs.Fields!fecha, "yyyymmdd")
                    
                    
                    If WFechaCC = WFecha And rs.Fields!total = WTotal Then
                        
                        sSQL = " UPDATE Ctacte SET Ctacte.Autorizado = 1, Ctacte.cae = '" & caeConsulta & "' , Ctacte.NrocpteFE = '" & CLng(cbte_nroConsulta) & "' ,   Ctacte.FvtoCAE = '" & WSFEv1.vencimiento & "' " & _
                               " WHERE  Ctacte.id = " & idfac
                        conn.Execute sSQL
                        
                        MsgBox " - El CAE de la " & compbteFE & " Nro. " & Format(cbte_nroConsulta, "00000000") & " Recuperado de la AFIP - "
                
                    Else
                        
                        MsgBox " - ATENCION -  Diferencia de datos con el comprobante existente en Afip  " & _
                               "               Nro.  " & punto_vta & " - " & Format(cbte_nroConsulta, "00000000") & "     Fecha " & Mid(WFecha, 7, 2) & "/" & Mid(WFecha, 5, 2) & "/" & Mid(WFecha, 1, 4) & _
                               "     Total " & Format(WTotal, fmtIMPORTE2)
                        
                    
                    End If
                
                
                
                Else
                    MsgBox " - ATENCION - Segun numeros en Afip el comprobante correlativo " & _
                           " que continua es el  Nro. " & punto_vta & " - " & Format(CLng(cbte_nro) + 1, "00000000")
                End If
                
                Exit Sub
            
            End If
        End If
        
        ControlarExcepcion WSFEv1
        For Each v In WSFEv1.errores
            Debug.Print v
        Next
        Debug.Print WSFEv1.errmsg
        Debug.Print WSFEv1.errcode
        If cbte_nro = "" Then
            cbte_nro = 0                ' no hay comprobantes emitidos
        Else
            cbte_nro = CLng(cbte_nro)   ' convertir a entero largo
        End If
        
        fecha = Format(rs.Fields!fecha, "yyyymmdd")
        
        Dim tconcepto As String
        tconcepto = CStr(rs.Fields!TipofactPS)
        Concepto = tconcepto
        
        Dim sDoc As String
        Dim sCondIVA As String
        ' Limpiamos nulos, espacios, guiones y puntos antes de evaluar
        sDoc = Replace(Replace(Trim$(rs.Fields!NroCuit & ""), "-", ""), ".", "")
        sCondIVA = Left$(Trim$(rs.Fields!CondIVA & ""), 1)

        If sCondIVA = "0" And Len(sDoc) < 3 And rs.Fields!total < 10000000 Then
            ' Consumidor Final sin identificar (menor a 10 millones)
            tipo_doc = 99
            nro_doc = "0"
        ElseIf sCondIVA = "0" And Len(sDoc) >= 7 And Len(sDoc) <= 8 Then
            ' Consumidor Final con DNI (sirve para cualquier monto, incluso >= 10 millones)
            tipo_doc = 96
            nro_doc = sDoc
        ElseIf sCondIVA = "0" And Len(sDoc) = 11 Then
            ' Consumidor Final con CUIL o CUIT
            tipo_doc = 86
            nro_doc = sDoc
        ElseIf sCondIVA <> "0" And Len(sDoc) = 11 Then
            ' Responsable Inscripto, Monotributo o Exento (obligatorio CUIT)
            tipo_doc = 80
            nro_doc = CUITFE(sDoc)
        Else
            MsgBox "Error de tipo o nro de documento (verifique longitud o tope de $10.000.000)", vbInformation, "Atencion"
            Exit Sub
        End If
        
        cbte_nro = cbte_nro + 1
        cbt_desde = cbte_nro: cbt_hasta = cbte_nro
        
        If Left$(rs.Fields!CondIVA, 1) = 5 Then
            netob = CStr(rs.Fields!neto)
            iva21b = "0.00"
        Else
            If rs.Fields("IVA105").Value = 0 Then
                If rs.Fields!letra = "B" Then
                    netob = rs.Fields!neto / 1.21
                    iva21b = netob * 0.21
                Else
                    netob = CStr(rs.Fields!neto)
                    iva21b = CStr(rs.Fields!iva21)
                End If
            Else
                If rs.Fields!letra = "B" Then
                    netob = rs.Fields!neto / 1.105
                    iva21b = netob * 0.105
                Else
                    netob = CStr(rs.Fields!neto)
                    iva21b = CStr(rs.Fields("IVA105").Value)
                End If
            End If
        End If
            
        If Left$(rs.Fields!CondIVA, 1) = 5 Then
            imp_total = CStr(Format(rs.Fields!total, "###0.00")): imp_tot_conc = CStr(Format(rs.Fields!NetoNoGrav, "###0.00")): imp_neto = "0.00"
            imp_iva = CStr(Format(iva21b, "###0.00")): imp_trib = CStr(Format(rs.Fields!retenibr, "###0.00")): imp_op_ex = CStr(Format(netob, "###0.00"))       'CStr(Format(rs.Fields!NetoNoGrav, "###0.00"))
        Else
            imp_total = CStr(Format(rs.Fields!total, "###0.00")): imp_tot_conc = CStr(Format(rs.Fields!NetoNoGrav, "###0.00")): imp_neto = CStr(Format(netob, "###0.00"))
            imp_iva = CStr(Format(iva21b, "###0.00")): imp_trib = CStr(Format(rs.Fields!retenibr, "###0.00")): imp_op_ex = "0.00"     'CStr(Format(rs.Fields!NetoNoGrav, "###0.00"))
        End If
        
        'If rs.Fields!letra = "B" Then
        '    netob = rs.Fields!neto
        '    iva21b = CStr(CDbl(rs.Fields!iva21) + CDbl(rs.Fields("IVA10,5").Value))
        ' Else
        '     netob = CStr(rs.Fields!neto)
        '     iva21b = CStr(CDbl(rs.Fields!iva21) + CDbl(rs.Fields("IVA10,5").Value))          ' CStr(rs.Fields!iva21)
        'End If
        'imp_total = CStr(Format(rs.Fields!total, "###0.00")): imp_tot_conc = CStr(Format(rs.Fields!NetoNoGrav, "###0.00")): imp_neto = CStr(Format(netob, "###0.00"))
        'imp_iva = CStr(Format(iva21b, "###0.00")): imp_trib = CStr(Format(rs.Fields!retenibr, "###0.00")): imp_op_ex = "0.00"     'CStr(Format(rs.Fields!NetoNoGrav, "###0.00"))
        
        
        fecha_cbte = fecha
        
        
        ' Fechas del período del servicio facturado (solo si concepto = 1?)
        'fecha_serv_desde = "": fecha_serv_hasta = ""
        
        If tconcepto = 1 Then
            fecha_serv_desde = ""
            fecha_serv_hasta = ""
            fecha_venc_pago = ""
        Else
            fecha_serv_desde = CStr(Format(rs.Fields!FServDesde, "yyyymmdd"))
            fecha_serv_hasta = CStr(Format(rs.Fields!FSerHasta, "yyyymmdd"))
            fecha_venc_pago = CStr(Format(rs.Fields!FVtodepago, "yyyymmdd"))
        End If
        
        
        'Fecha = Format(rs.Fields!Fecha, "yyyymmdd")

        moneda_id = "PES": moneda_ctz = "1.000"

        ok = WSFEv1.CrearFactura(Concepto, tipo_doc, nro_doc, tipo_cbte, punto_vta, _
            cbt_desde, cbt_hasta, imp_total, imp_tot_conc, imp_neto, _
            imp_iva, imp_trib, imp_op_ex, fecha_cbte, fecha_venc_pago, _
            fecha_serv_desde, fecha_serv_hasta, _
            moneda_id, moneda_ctz)
    
        ' Agrego los comprobantes asociados:
        'If False Then ' solo nc/nd
        '    Tipo = 19
        '    pto_vta = 2
        '    nro = 1234
        '    ok = WSFEv1.AgregarCmpAsoc(Tipo, pto_vta, nro)
        'End If
        
        
        ' Agrego los comprobantes asociados:
        If (rs.Fields!tipo = 2 Or rs.Fields!tipo = 3) Then           '      If False Then  solo nc/nd
            tipo = IIf(IsNull(rs.Fields!AsocTipo), "0", rs.Fields!AsocTipo)                          '19
            pto_vta = IIf(IsNull(rs.Fields!AsocNroSuc), "0", rs.Fields!AsocNroSuc)     ' 2
            nro = IIf(IsNull(rs.Fields!AsocNroCpte), "0", rs.Fields!AsocNroCpte)             '1234
            ok = WSFEv1.AgregarCmpAsoc(tipo, pto_vta, nro)
        End If
        
        ' Agrego impuestos varios
        If CDbl(rs.Fields!retenibr) > 0 Then
            Id = 99
            Desc = "Percepcion IIBB"
            base_imp = CStr(Format(netob, "###0.00"))
            alic = CStr(Format(rs.Fields!tasaIB, "###0.00"))
            importe = CStr(Format(rs.Fields!retenibr, "###0.00"))
            ok = WSFEv1.AgregarTributo(Id, Desc, base_imp, alic, importe)
        
        End If
        
        ' Agrego impuestos varios
        ''id = 4
        ''Desc = "Impuestos internos"
        ''base_imp = "100.00"
        ''alic = "0.40"
        ''Importe = "0.40"
        ''ok = WSFEv1.AgregarTributo(id, Desc, base_imp, alic, Importe)

        ' Agrego impuestos varios
        ''id = 1
        ''Desc = "Impuesto nacional"
        ''base_imp = "50.00"
        ''alic = "1.00"
        ''Importe = "0.50"
        ''ok = WSFEv1.AgregarTributo(id, Desc, base_imp, alic, Importe)
        ' Agrego tasas de IVA
        
        Dim xiva1 As Double
        'If CDbl(rs.Fields!iva21) > 0 Then           ' CDbl(iva21b) > 0 Then
        'If CDbl(rs.Fields!iva21) > 0 Then
        
        If rs.Fields!total <> (rs.Fields!NetoNoGrav + rs.Fields!retenibr) Then
            If CDbl(rs.Fields!iva105) = 0 Then
                'xiva1 = ((100 * CDbl(rs.Fields!iva21)) / 21)
                Id = 5 ' 21%
                base_imp = CStr(Format(netob, "###0.00"))                 ' CStr(Format(xiva1, "###0.00"))
                importe = CStr(Format(iva21b, "###0.00"))
                ok = WSFEv1.AgregarIva(Id, base_imp, importe)
            End If
            'Agrego tasas de IVA al 0% (imp_tot_conc, solo para pruebas)
            'If CDbl(rs.Fields("IVA10,5").Value) > 0 Then
            '    xiva1 = Format(((100 * CDbl(rs.Fields("IVA10,5").Value)) / 10.5), fmtIMPORTE2)
            '    'MsgBox Round(xiva1, 1)
            '    xiva1 = Round(xiva1, 1)
            '    id = 4 ' 10.5%
            '    base_imp = CStr(Format(xiva1, "###0.00"))
            '    Importe = CStr(Format(rs.Fields("IVA10,5").Value, "###0.00"))
            '    ok = WSFEv1.AgregarIva(id, base_imp, Importe)
            'End If
            If CDbl(rs.Fields!iva105) > 0 Then
                'xiva1 = ((100 * CDbl(rs.Fields("IVA10,5").Value)) / 10.5)
                'xiva1 = Round(xiva1, 1)
                Id = 4 ' 10.5%
                base_imp = CStr(Format(netob, "###0.00"))        ' CStr(Format(xiva1, "###0.00"))
                importe = CStr(Format(rs.Fields!iva105, "###0.00"))
                ok = WSFEv1.AgregarIva(Id, base_imp, importe)
            End If
        End If
        
        
        ' Agrego datos opcionales  RG 3668 Impuesto al Valor Agregado - Art.12 ("presunci??e no vinculaci??on la actividad gravada", F.8001):
        ''If tipo_cbte = 1 Then  ' solo para facturas A
            ''ok = WSFEv1.AgregarOpcional(5, "02")             ' IVA Excepciones (01: Locador/Prestador, 02: Conferencias, 03: RG 74, 04: Bienes de cambio, 05: Ropa de trabajo, 06: Intermediario).
            ''ok = WSFEv1.AgregarOpcional(61, "80")            ' Firmante Doc Tipo (80: CUIT, 96: DNI, etc.)
            ''ok = WSFEv1.AgregarOpcional(62, "20267565393")   ' Firmante Doc Nro
            ''ok = WSFEv1.AgregarOpcional(7, "01")             ' Car?er del Firmante (01: Titular, 02: Director/Presidente, 03: Apoderado, 04: Empleado)
        ''End If
    
        ' Habilito reprocesamiento automático (predeterminado):
        
        
         'CondIva
        '<AL> Inicio - 10-06-2025 - tema de misma moneda en que se paga y iva receptor
        Select Case Left$(rs.Fields!CondIVA, 1)
            Case 0
                ' Agrego RG 5616
                ok = WSFEv1.EstablecerCampoFactura("cancela_misma_moneda_ext", "N")
                ok = WSFEv1.EstablecerCampoFactura("condicion_iva_receptor_id", "5")
            Case 1
                ' Agrego RG 5616
                ok = WSFEv1.EstablecerCampoFactura("cancela_misma_moneda_ext", "N")
                ok = WSFEv1.EstablecerCampoFactura("condicion_iva_receptor_id", "1")
            Case 2
                ' Agrego RG 5616
                ok = WSFEv1.EstablecerCampoFactura("cancela_misma_moneda_ext", "N")
                ok = WSFEv1.EstablecerCampoFactura("condicion_iva_receptor_id", "7")
            Case 3
                ' Agrego RG 5616
                ok = WSFEv1.EstablecerCampoFactura("cancela_misma_moneda_ext", "N")
                ok = WSFEv1.EstablecerCampoFactura("condicion_iva_receptor_id", "4")
            Case 4
                ' Agrego RG 5616
                ok = WSFEv1.EstablecerCampoFactura("cancela_misma_moneda_ext", "N")
                ok = WSFEv1.EstablecerCampoFactura("condicion_iva_receptor_id", "6")
        
            Case 5
                ' Agrego RG 5616
                ok = WSFEv1.EstablecerCampoFactura("cancela_misma_moneda_ext", "N")
                ok = WSFEv1.EstablecerCampoFactura("condicion_iva_receptor_id", "10")
            Case 6
                ' Agrego RG 5616
                ok = WSFEv1.EstablecerCampoFactura("cancela_misma_moneda_ext", "N")
                ok = WSFEv1.EstablecerCampoFactura("condicion_iva_receptor_id", "9")
        End Select
        '<AL> FIN - 10-06-2025 - tema de misma moneda en que se paga y iva receptor
        
        
        
        
        WSFEv1.Reprocesar = True
        
        '<AL> Inicio 20.04.2025
        ' Agrego RG 5616
        'ok = WSFEv1.EstablecerCampoFactura("cancela_misma_moneda_ext", "N")
        'ok = WSFEv1.EstablecerCampoFactura("condicion_iva_receptor_id", "5")
        '<AL> FIN 20.04.2025
        

        ' Solicito CAE:
        cae = WSFEv1.CAESolicitar()
        ControlarExcepcion WSFEv1
    
        Debug.Print "Resultado", WSFEv1.resultado
        Debug.Print "CAE", WSFEv1.cae
        Debug.Print "Numero de comprobante:", WSFEv1.cbtenro
    
        ' Imprimo pedido y respuesta XML para depuración (errores de formato)
        Debug.Print WSFEv1.XmlRequest
        Debug.Print WSFEv1.XmlResponse
        Debug.Print "Reprocesar:", WSFEv1.Reprocesar
        Debug.Print "Reproceso:", WSFEv1.Reproceso
        Debug.Print "CAE:", WSFEv1.cae
        Debug.Print "EmisionTipo:", WSFEv1.EmisionTipo
        
        'MsgBox "Resultado:" & WSFEv1.Resultado & " CAE: " & cae & " Venc: " & WSFEv1.Vencimiento & " Obs: " & WSFEv1.obs & " Reproceso: " & WSFEv1.Reproceso, vbInformation + vbOKOnly
        
        
        caefact = WSFEv1.cae
        nrocptecae = WSFEv1.cbtenro
        fvtocae = WSFEv1.vencimiento
        
        ' Muestro los errores
        If WSFEv1.errmsg <> "" Then
            MsgBox WSFEv1.errmsg, vbExclamation, "Error"
        End If
        
        ' Muestro los eventos (mantenimiento programados y otros mensajes de la AFIP)
        For Each evento In WSFEv1.eventos:
            MsgBox evento, vbInformation, "Evento"
        Next
    
        ' Buscar la factura
        cae2 = WSFEv1.CompConsultar(tipo_cbte, punto_vta, cbte_nro)
        ControlarExcepcion WSFEv1
        Debug.Print "Fecha Comprobante:", WSFEv1.FechaCbte
        Debug.Print "Fecha Vencimiento CAE", WSFEv1.vencimiento
        Debug.Print "Importe Total:", WSFEv1.ImpTotal
        Debug.Print "Resultado:", WSFEv1.resultado
        
        ffactcae = WSFEv1.FechaCbte
        
        
        If WSFEv1.Version >= "1.12a" Then
            ok = WSFEv1.AnalizarXml("XmlResponse")
            If ok Then
                Debug.Print "CAE:", WSFEv1.ObtenerTagXml("CodAutorizacion"), WSFEv1.cae
                Debug.Print "CbteFch:", WSFEv1.ObtenerTagXml("CbteFch"), WSFEv1.FechaCbte
                Debug.Print "Moneda:", WSFEv1.ObtenerTagXml("MonId")
                Debug.Print "Cotizacion:", WSFEv1.ObtenerTagXml("MonCotiz")
                Debug.Print "DocTIpo:", WSFEv1.ObtenerTagXml("DocTipo")
                Debug.Print "DocNro:", WSFEv1.ObtenerTagXml("DocNro")
            
                ' ejemplos con arreglos (primer elemento = 0):
                Debug.Print "Primer IVA (alci id):", WSFEv1.ObtenerTagXml("Iva", "AlicIva", 0, "Id")
                Debug.Print "Primer IVA (importe):", WSFEv1.ObtenerTagXml("Iva", "AlicIva", 0, "Importe")
                Debug.Print "Segundo IVA (alic id):", WSFEv1.ObtenerTagXml("Iva", "AlicIva", 1, "Id")
                Debug.Print "Segundo IVA (importe):", WSFEv1.ObtenerTagXml("Iva", "AlicIva", 1, "Importe")
                Debug.Print "Primer Tributo (ds):", WSFEv1.ObtenerTagXml("Tributos", "Tributo", 0, "Desc")
                Debug.Print "Primer Tributo (importe):", WSFEv1.ObtenerTagXml("Tributos", "Tributo", 0, "Importe")
                Debug.Print "Segundo Tributo (ds):", WSFEv1.ObtenerTagXml("Tributos", "Tributo", 1, "Desc")
                Debug.Print "Segundo Tributo (importe):", WSFEv1.ObtenerTagXml("Tributos", "Tributo", 1, "Importe")
                Debug.Print "Tercer Tributo (ds):", WSFEv1.ObtenerTagXml("Tributos", "Tributo", 2, "Desc")
                Debug.Print "Tercer Tributo (importe):", WSFEv1.ObtenerTagXml("Tributos", "Tributo", 2, "Importe")
            Else
                ' hubo error, muestro mensaje
                Debug.Print WSFEv1.Excepcion
            End If
        End If
    
        If cae = "" Then
            ' hubo error, no comparo
        ElseIf cae <> cae2 Then
            MsgBox "El CAE  NO concuerda con el recuperado en la AFIP!: " & cae & " vs " & cae2
        Else
            
            
            
            MsgBox " - El CAE de la " & compbteFE & " Nro. " & Format(nrocptecae, "00000000") & " concuerdan con el recuperado de ARCA - "
            autorizadocae = True
            
            
            sSQL = " UPDATE Ctacte SET Ctacte.Autorizado = 1, Ctacte.cae = '" & caefact & "' , Ctacte.NrocpteFE = '" & nrocptecae & "' ,  Ctacte.NroCompbte = '" & Format(nrocptecae, "00000000") & "'  , Ctacte.FvtoCAE = '" & fvtocae & "' " & _
                   " WHERE  Ctacte.id = " & idfac
            
            conn.Execute sSQL
        
        
        End If
    
    End If
    rs.Close
    conn.Close
    
    Exit Sub
ManejoError:
    ' Si hubo error (tradicional, no controlado):
    
    ' Depuración (grabar a un archivo los detalles del error)
    fd = FreeFile
    Open oEmp.CarpetaSalida & "\error.txt" For Append As fd
    If Not WSAA Is Nothing Then
        If WSAA.Version >= "1.02a" Then
            Print #fd, WSAA.Excepcion
            Print #fd, WSAA.Traceback
            Print #fd, WSAA.XmlRequest
            Print #fd, WSAA.XmlResponse
            ' guardo mensaje de error para mostrarlo:
            Excepcion = WSAA.Excepcion
        End If
    End If
    If Not WSFEv1 Is Nothing Then
        If WSFEv1.Version >= "1.10a" Then
            Print #fd, WSFEv1.Excepcion
            Print #fd, WSFEv1.Traceback
            Print #fd, WSFEv1.XmlRequest
            Print #fd, WSFEv1.XmlResponse
            Print #fd, WSFEv1.DebugLog()
            ' guardo mensaje de error para mostrarlo:
            Excepcion = WSFEv1.Excepcion
        End If
    End If
    Close fd
    
    Debug.Print Err.Description            ' Descripcion error afip
    Debug.Print Err.Number - vbObjectError ' codigo error afip
    If Excepcion = "" Then                 ' si no tengo mensaje de excepcion
        Excepcion = Err.Description        ' uso el error de VB
    End If
    
    ' Mostrar el mensaje de error
    Select Case MsgBox(Excepcion, vbCritical + vbRetryCancel, "Error:" & Err.Number - vbObjectError & " en " & Err.Source)
        Case vbRetry
            Debug.Assert False
            Resume
        Case vbCancel
            Debug.Print Err.Description
    End Select


End Sub





'------------------------------------------------------------
' Determina si el comprobante pertenece al puesto del usuario.
'
' Comprueba:
'   Usuario
'   Puesto asignado
'   Sucursal
'   Tipo de comprobante
'   Facturacion formal / informal
'------------------------------------------------------------
Private Function EsComprobantePropio( _
                    ByVal conexion As ADODB.Connection, _
                    ByVal idUser As Long, _
                    ByVal idPuesto As Long, _
                    ByVal sucursal As Long, _
                    ByVal tipoComprobante As Long, _
                    ByVal flato As Long) As Boolean

    On Error GoTo ControlError

    Dim cmd As ADODB.Command
    Dim rsConsulta As ADODB.Recordset

    EsComprobantePropio = False

    Set cmd = New ADODB.Command
    Set cmd.ActiveConnection = conexion

    cmd.CommandType = adCmdText

    cmd.CommandText = _
        "SELECT COUNT(*) AS Cantidad " & _
        "FROM pass u " & _
        "INNER JOIN PuestosVentaXComprobantes p  ON p.IdPuesto = u.IdPuesto " & _
        "INNER JOIN Nrofact n on n.Sucursal = p.sucursal " & _
        "WHERE u.idUser = ? " & _
        "AND u.IdPuesto = ? " & _
        "AND n.Sucursal = ? " & _
        "AND n.Tipo = ? " & _
        "AND n.Flato = ? "
        
    cmd.Parameters.Append cmd.CreateParameter("pUser", adInteger, adParamInput, , idUser)
    cmd.Parameters.Append cmd.CreateParameter("pPuesto", adInteger, adParamInput, , idPuesto)
    cmd.Parameters.Append cmd.CreateParameter("pSucursal", adInteger, adParamInput, , sucursal)
    cmd.Parameters.Append cmd.CreateParameter("pTipo", adInteger, adParamInput, , tipoComprobante)
    cmd.Parameters.Append cmd.CreateParameter("pFlato", adInteger, adParamInput, , flato)

    Set rsConsulta = cmd.Execute
    'Evalúa si la cantidad es mayor que cero. El resultado de esa comparación es directamente un Boolean.
    If Not rsConsulta.EOF Then
        EsComprobantePropio = (CLng(rsConsulta!cantidad) > 0)
    End If

    rsConsulta.Close
    Set rsConsulta = Nothing
    Set cmd = Nothing

    Exit Function

ControlError:

    EsComprobantePropio = False

    On Error Resume Next
    If Not rsConsulta Is Nothing Then
        If rsConsulta.State <> adStateClosed Then rsConsulta.Close
    End If

    Set rsConsulta = Nothing
    Set cmd = Nothing

    Err.Raise Err.Number, "EsComprobantePropio", Err.Description

End Function





'------------------------------------------------------------
' Registra manualmente el CAE de un comprobante externo.
' No realiza ninguna consulta a ARCA.
'------------------------------------------------------------
Private Function AutorizarComprobanteManual( _
                    ByVal conexion As ADODB.Connection, _
                    ByVal idfac As Long) As Boolean

    On Error GoTo ControlError

    Dim caeManual As String
    Dim vencimientoManual As String
    Dim fechaVencimiento As Date
    
    Dim fechaVtoSQL As String
    

    Dim cmd As ADODB.Command
    Dim registrosAfectados As Long

    AutorizarComprobanteManual = False

    Dim frm As frmCAEManual
    ' Abrir formulario de autorización manual.
    Set frm = New frmCAEManual
    frm.Show vbModal
    ' Si el usuario canceló o cerró el formulario,
    ' no se modifica ningún dato en Ctacte.
    If Not frm.Aceptado Then
        gCancelacionAutorizacion = True
        Unload frm
        Set frm = Nothing
        Exit Function
    End If
    ' Recuperar los datos ingresados.
    caeManual = frm.CAEIngresado
    fechaVencimiento = frm.FechaVencimientoIngresada
    vencimientoManual = Format$(fechaVencimiento, "yyyymmdd")
    Unload frm
    Set frm = Nothing
' A partir de acá continúa el UPDATE.
    
    If vencimientoManual = "" Then Exit Function
    If Not IsDate(fechaVencimiento) Then
        MsgBox "La fecha de vencimiento ingresada no es válida.", _
               vbExclamation, "Fecha inválida"
        Exit Function
    End If

    'fechaVencimiento = CDate(vencimientoManual)

    ' Actualizar el comprobante en SQL Server.
    Set cmd = New ADODB.Command
    Set cmd.ActiveConnection = conexion

    cmd.CommandType = adCmdText

    cmd.CommandText = _
        "UPDATE Ctacte SET " & _
        "Autorizado = 1, " & _
        "CAE = ?, " & _
        "FvtoCAE = ?, " & _
        "NrocpteFE = NroCompbte " & _
        "WHERE id = ?"
        
    cmd.Parameters.Append _
        cmd.CreateParameter("pCAE", adVarChar, adParamInput, 14, caeManual)

    cmd.Parameters.Append _
    cmd.CreateParameter("pVencimiento", _
                        adVarWChar, adParamInput, 8, vencimientoManual)
        
    cmd.Parameters.Append _
        cmd.CreateParameter("pId", adInteger, adParamInput, , idfac)

    cmd.Execute registrosAfectados

    If registrosAfectados = 0 Then
        MsgBox "No se encontró el comprobante para actualizar.", _
               vbExclamation, "Autorización manual"
        Exit Function
    End If

    AutorizarComprobanteManual = True

    MsgBox "Comprobante autorizado manualmente." & vbCrLf & vbCrLf & _
           "CAE: " & caeManual & vbCrLf & _
           "Vencimiento: " & Format$(fechaVencimiento, "dd/mm/yyyy"), _
           vbInformation, "Autorización manual"

    Set cmd = Nothing

    Exit Function

ControlError:

    MsgBox "Error al registrar la autorización manual: " & _
           Err.Description, vbCritical, "Error"

    Set cmd = Nothing

End Function



