Attribute VB_Name = "modPadronA5"

Option Explicit

' ============================================================
' MODULO: modPadronA5.bas
'
' Consulta de contribuyentes en ARCA.
' Servicio: ws_sr_constancia_inscripcion
' Metodo: getPersona_v2
'
' Requiere:
'   - modWSAA.bas
'   - Credenciales Token y Sign obtenidas mediante WSAA
'   - MSXML 6.0 (se utiliza CreateObject)
' ============================================================


' ============================================================
' ESTRUCTURA CON LOS DATOS DEL CONTRIBUYENTE
'
' Permite utilizar los datos de ARCA desde cualquier formulario
' sin tener que trabajar directamente con el XML.
' ============================================================

Public Type TPadronA5

    ' Datos generales
    CUIT As String
    RazonSocial As String
    Nombre As String
    Apellido As String
    TipoPersona As String
    TipoClave As String
    EstadoClave As String

    ' Domicilio fiscal
    Domicilio As String
    Localidad As String
    Provincia As String
    IdProvincia As String
    CodigoPostal As String

    ' Datos adicionales
    FechaContratoSocial As String
    MesCierre As String

    ' Situacion impositiva
    IVA As String
    Ganancias As String
    IngresosBrutos As String
    Monotributo As String
    IndiceComboIVA As Integer
    
End Type


Private Const URL_PADRON As String = _
    "https://aws.arca.gob.ar/sr-padron/webservices/personaServiceA5"

Private Const NAMESPACE_PADRON As String = _
    "http://a5.soap.ws.server.puc.sr/"


' ============================================================
' FUNCION PRINCIPAL
'
' Entrada:
'   cuitConsultar: CUIT que queremos consultar.
'
' Salida:
'   respuestaXML: respuesta completa de ARCA.
'   mensaje: descripcion del resultado o error.
'
' Devuelve:
'   True  = consulta realizada correctamente.
'   False = ocurrio algun error.
' ============================================================

Public Function ConsultarPadronA5( _
                    ByVal cuitConsultar As String, _
                    ByRef respuestaXML As String, _
                    ByRef mensaje As String) As Boolean

    On Error GoTo ControlError

    Dim token As String
    Dim firma As String

    Dim xmlSOAP As String
    Dim respuesta As String
    
    Dim oEmp As CEmpresas
    Dim CUIT_REPRESENTADA As String
    
    Dim http As Object
    Dim xml As Object
    Dim nodo As Object

    Dim codigoHTTP As Long

    ConsultarPadronA5 = False

    respuestaXML = ""
    mensaje = ""
    
    
    Set oEmp = New CEmpresas
    oEmp.Cargar
    CUIT_REPRESENTADA = Trim$(oEmp.CuitSinGuiones)
    Set oEmp = Nothing
    
    
    If Not CUIT_REPRESENTADA Like String$(11, "#") Then
        MsgBox "La CUIT de la empresa configurada no es válida.", _
           vbExclamation, "Consulta padrón ARCA"
        Exit Function
    End If
    
    ' --------------------------------------------------------
    ' 1. Limpiar y validar el CUIT
    ' --------------------------------------------------------

    cuitConsultar = Replace(cuitConsultar, "-", "")
    cuitConsultar = Replace(cuitConsultar, " ", "")
    cuitConsultar = Trim$(cuitConsultar)

    If Len(cuitConsultar) <> 11 Then
        mensaje = "El CUIT debe tener 11 digitos."
        Exit Function
    End If

    If Not cuitConsultar Like String$(11, "#") Then
        mensaje = "El CUIT debe contener solamente numeros."
        Exit Function
    End If

    ' --------------------------------------------------------
    ' 2. Obtener Token y Sign del modulo WSAA
    ' --------------------------------------------------------

    Call ObtenerCredencialesWSAA(token, firma)

    If Len(token) = 0 Or Len(firma) = 0 Then
        mensaje = "No hay credenciales WSAA disponibles. " & _
                  "Primero debe ejecutar la autenticacion."
        Exit Function
    End If

    ' --------------------------------------------------------
    ' 3. Construir el mensaje SOAP
    ' --------------------------------------------------------

    xmlSOAP = ""

    xmlSOAP = xmlSOAP & _
        "<soapenv:Envelope " & _
        "xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"" " & _
        "xmlns:a5=""http://a5.soap.ws.server.puc.sr/"">"

    xmlSOAP = xmlSOAP & "<soapenv:Header/>"
    xmlSOAP = xmlSOAP & "<soapenv:Body>"

    xmlSOAP = xmlSOAP & "<a5:getPersona_v2>"

    xmlSOAP = xmlSOAP & "<token>" & token & "</token>"
    xmlSOAP = xmlSOAP & "<sign>" & firma & "</sign>"

    xmlSOAP = xmlSOAP & _
        "<cuitRepresentada>" & CUIT_REPRESENTADA & _
        "</cuitRepresentada>"

    xmlSOAP = xmlSOAP & _
        "<idPersona>" & cuitConsultar & "</idPersona>"

    xmlSOAP = xmlSOAP & "</a5:getPersona_v2>"

    xmlSOAP = xmlSOAP & "</soapenv:Body>"
    xmlSOAP = xmlSOAP & "</soapenv:Envelope>"

    ' --------------------------------------------------------
    ' 4. Enviar la consulta a ARCA
    ' --------------------------------------------------------

    Set http = CreateObject("MSXML2.ServerXMLHTTP.6.0")

    ' Tiempos maximos:
    ' Conexion: 30 segundos.
    ' Envio:    30 segundos.
    ' Recepcion: 60 segundos.

    http.setTimeouts 30000, 30000, 30000, 60000

    http.Open "POST", URL_PADRON, False

    http.setRequestHeader "Content-Type", _
                          "text/xml; charset=utf-8"

    http.setRequestHeader "SOAPAction", """"""

    http.Send xmlSOAP

    codigoHTTP = http.Status
    respuesta = http.responseText

    respuestaXML = respuesta

    ' --------------------------------------------------------
    ' 5. Verificar el codigo HTTP
    ' --------------------------------------------------------

    If codigoHTTP <> 200 Then

        mensaje = "ARCA devolvio HTTP " & _
                  CStr(codigoHTTP) & " - " & http.StatusText

        ' Intentamos identificar si ARCA devolvio un SOAP Fault.
        Set xml = CreateObject("MSXML2.DOMDocument.6.0")

        xml.async = False
        xml.validateOnParse = False

        If xml.LoadXML(respuesta) Then

            Set nodo = xml.SelectSingleNode( _
                "//*[local-name()='faultstring']")

            If Not nodo Is Nothing Then
                mensaje = mensaje & vbCrLf & nodo.Text
            End If

        End If

        Exit Function

    End If

    ' --------------------------------------------------------
    ' 6. Analizar la respuesta XML
    ' --------------------------------------------------------

    Set xml = CreateObject("MSXML2.DOMDocument.6.0")

    xml.async = False
    xml.validateOnParse = False

    If Not xml.LoadXML(respuesta) Then

        mensaje = "ARCA respondio, pero el XML no pudo " & _
                  "ser interpretado."

        Exit Function

    End If

    ' --------------------------------------------------------
    ' 7. Buscar posibles errores SOAP
    ' --------------------------------------------------------

    Set nodo = xml.SelectSingleNode( _
        "//*[local-name()='Fault']")

    If Not nodo Is Nothing Then

        Set nodo = xml.SelectSingleNode( _
            "//*[local-name()='faultstring']")

        If Not nodo Is Nothing Then
            mensaje = nodo.Text
        Else
            mensaje = "ARCA devolvio un error SOAP."
        End If

        Exit Function

    End If

    ' --------------------------------------------------------
    ' 8. Verificar que exista la respuesta del contribuyente
    ' --------------------------------------------------------

    Set nodo = xml.SelectSingleNode( _
        "//*[local-name()='personaReturn']")

    If nodo Is Nothing Then

        mensaje = "No se encontro personaReturn en la respuesta."

        Exit Function

    End If

    ' --------------------------------------------------------
    ' 9. Consulta realizada correctamente
    ' --------------------------------------------------------

    mensaje = "Consulta realizada correctamente."

    ConsultarPadronA5 = True

    Exit Function

ControlError:

    mensaje = "Error en ConsultarPadronA5: " & _
              Err.Number & " - " & Err.Description

    ConsultarPadronA5 = False

End Function




' ============================================================
' FUNCION: ConsultarPadronA5Datos
'
' Consulta un CUIT en ARCA y devuelve los datos organizados
' en una estructura TPadronA5.
'
' Entrada:
'   cuitConsultar: CUIT a consultar.
'
' Salida:
'   datos: estructura con los datos del contribuyente.
'   mensaje: resultado o descripcion del error.
'
' Devuelve:
'   True  = consulta correcta.
'   False = error en la consulta o en la respuesta.
' ============================================================

Public Function ConsultarPadronA5Datos( _
                    ByVal cuitConsultar As String, _
                    ByRef datos As TPadronA5, _
                    ByRef mensaje As String) As Boolean

    On Error GoTo ControlError

    Dim xmlRespuesta As String
    Dim resultado As Boolean
    

    
    Dim xml As Object
    Dim nodo As Object
    Dim nodoDomicilio As Object

    ConsultarPadronA5Datos = False
    
    
    
    
    
    

    ' --------------------------------------------------------
    ' 1. Inicializar la estructura
    ' --------------------------------------------------------

    datos.CUIT = ""
    datos.RazonSocial = ""
    datos.Nombre = ""
    datos.Apellido = ""
    datos.TipoPersona = ""
    datos.TipoClave = ""
    datos.EstadoClave = ""

    datos.Domicilio = ""
    datos.Localidad = ""
    datos.Provincia = ""
    datos.IdProvincia = ""
    datos.CodigoPostal = ""

    datos.FechaContratoSocial = ""
    datos.MesCierre = ""

    datos.IVA = ""
    datos.Ganancias = ""
    datos.IngresosBrutos = ""
    datos.Monotributo = ""

    ' --------------------------------------------------------
    ' 2. Consultar el Padron A5
    ' --------------------------------------------------------

    resultado = ConsultarPadronA5( _
                    cuitConsultar, _
                    xmlRespuesta, _
                    mensaje)

    If Not resultado Then
        Exit Function
    End If

    ' --------------------------------------------------------
    ' 3. Cargar el XML recibido
    ' --------------------------------------------------------

    Set xml = CreateObject("MSXML2.DOMDocument.6.0")

    xml.async = False
    xml.validateOnParse = False

    If Not xml.LoadXML(xmlRespuesta) Then

        mensaje = "No se pudo interpretar el XML de ARCA."
        Exit Function

    End If

    ' --------------------------------------------------------
    ' 4. Leer los datos generales
    ' --------------------------------------------------------

    datos.CUIT = LeerNodoA5(xml, _
                    "//*[local-name()='datosGenerales']/" & _
                    "*[local-name()='idPersona']")

    datos.RazonSocial = LeerNodoA5(xml, _
                    "//*[local-name()='datosGenerales']/" & _
                    "*[local-name()='razonSocial']")

    datos.Nombre = LeerNodoA5(xml, _
                    "//*[local-name()='datosGenerales']/" & _
                    "*[local-name()='nombre']")

    datos.Apellido = LeerNodoA5(xml, _
                    "//*[local-name()='datosGenerales']/" & _
                    "*[local-name()='apellido']")

    datos.TipoPersona = LeerNodoA5(xml, _
                    "//*[local-name()='datosGenerales']/" & _
                    "*[local-name()='tipoPersona']")

    datos.TipoClave = LeerNodoA5(xml, _
                    "//*[local-name()='datosGenerales']/" & _
                    "*[local-name()='tipoClave']")

    datos.EstadoClave = LeerNodoA5(xml, _
                    "//*[local-name()='datosGenerales']/" & _
                    "*[local-name()='estadoClave']")

    ' --------------------------------------------------------
    ' 5. Leer el domicilio fiscal
    ' --------------------------------------------------------

    Set nodoDomicilio = xml.SelectSingleNode( _
        "//*[local-name()='datosGenerales']/" & _
        "*[local-name()='domicilioFiscal']")

    If Not nodoDomicilio Is Nothing Then

        datos.Domicilio = LeerNodoA5(nodoDomicilio, _
                            "*[local-name()='direccion']")

        datos.Localidad = LeerNodoA5(nodoDomicilio, _
                            "*[local-name()='localidad']")

        datos.Provincia = LeerNodoA5(nodoDomicilio, _
                            "*[local-name()='descripcionProvincia']")

        datos.IdProvincia = LeerNodoA5(nodoDomicilio, _
                            "*[local-name()='idProvincia']")

        datos.CodigoPostal = LeerNodoA5(nodoDomicilio, _
                            "*[local-name()='codPostal']")

    End If

    ' --------------------------------------------------------
    ' 6. Leer otros datos generales
    ' --------------------------------------------------------

    datos.FechaContratoSocial = LeerNodoA5(xml, _
                    "//*[local-name()='datosGenerales']/" & _
                    "*[local-name()='fechaContratoSocial']")

    datos.MesCierre = LeerNodoA5(xml, _
                    "//*[local-name()='datosGenerales']/" & _
                    "*[local-name()='mesCierre']")

    ' --------------------------------------------------------
    ' 7. Leer la situacion impositiva
    ' --------------------------------------------------------

    datos.IVA = ObtenerEstadoImpuestoA5(xml, "30")

    datos.Ganancias = ObtenerEstadoImpuestoA5(xml, "10")

    datos.IngresosBrutos = ObtenerEstadoImpuestoA5(xml, "5900")
    
    datos.IndiceComboIVA = ObtenerComboIVA_A5(xml)
    
    
    

    ' --------------------------------------------------------
    ' 8. Verificar si existe informacion de Monotributo
    ' --------------------------------------------------------

    Set nodo = xml.SelectSingleNode( _
        "//*[local-name()='datosMonotributo']")

    If Not nodo Is Nothing Then

        datos.Monotributo = "INFORMADO"

    End If

    ' --------------------------------------------------------
    ' 9. Consulta finalizada correctamente
    ' --------------------------------------------------------

    mensaje = "Datos del contribuyente obtenidos correctamente."

    ConsultarPadronA5Datos = True

    Exit Function

ControlError:

    mensaje = "Error al interpretar los datos de ARCA: " & _
              Err.Number & " - " & Err.Description

    ConsultarPadronA5Datos = False

End Function


' ============================================================
' FUNCION AUXILIAR: LeerNodoA5
'
' Busca un nodo XML y devuelve su contenido.
' Si el nodo no existe, devuelve una cadena vacia.
'
' Se utiliza local-name() para no depender del prefijo
' utilizado por ARCA en los nombres XML.
' ============================================================

Private Function LeerNodoA5( _
                    ByVal nodoPadre As Object, _
                    ByVal ruta As String) As String

    Dim nodo As Object

    LeerNodoA5 = ""

    Set nodo = nodoPadre.SelectSingleNode(ruta)

    If Not nodo Is Nothing Then
        LeerNodoA5 = Trim$(nodo.Text)
    End If

End Function


' ============================================================
' FUNCION AUXILIAR: ObtenerEstadoImpuestoA5
'
' Busca un impuesto por su codigo ARCA.
'
' Ejemplos:
'   30   = IVA
'   10   = Ganancias
'   5900 = Ingresos Brutos Convenio Multilateral
'
' Devuelve la descripcion y el estado del impuesto.
' Ejemplo: IVA - AC
' ============================================================

Private Function ObtenerEstadoImpuestoA5( _
                    ByVal xml As Object, _
                    ByVal codigoImpuesto As String) As String

    Dim nodos As Object
    Dim nodo As Object

    Dim codigo As String
    Dim descripcion As String
    Dim estado As String

    ObtenerEstadoImpuestoA5 = "NO INFORMADO"

    Set nodos = xml.SelectNodes( _
        "//*[local-name()='datosRegimenGeneral']/" & _
        "*[local-name()='impuesto']")

    For Each nodo In nodos

        codigo = LeerNodoA5(nodo, _
                    "*[local-name()='idImpuesto']")

        If codigo = codigoImpuesto Then

            descripcion = LeerNodoA5(nodo, _
                            "*[local-name()='descripcionImpuesto']")

            estado = LeerNodoA5(nodo, _
                            "*[local-name()='estadoImpuesto']")

            ObtenerEstadoImpuestoA5 = descripcion & _
                                      " - " & estado

            Exit Function

        End If

    Next nodo

End Function



' ============================================================
' Determina la condicion de IVA para el ComboIva del sistema.
'
' Devuelve:
'   1 = Inscripto
'   3 = Exento
'   4 = Responsable Monotributo
'  -1 = No se pudo determinar
'
' Codigos de impuestos ARCA:
'   20 = Monotributo
'   30 = IVA
'   32 = IVA Exento
' ============================================================

Private Function ObtenerComboIVA_A5(ByVal xml As Object) As Integer

    Dim nodos As Object
    Dim nodo As Object

    Dim codigo As String
    Dim estado As String

    ObtenerComboIVA_A5 = -1

    Set nodos = xml.SelectNodes( _
        "//*[local-name()='impuesto']")

    For Each nodo In nodos

        codigo = LeerNodoA5(nodo, _
                    "*[local-name()='idImpuesto']")

        estado = LeerNodoA5(nodo, _
                    "*[local-name()='estadoImpuesto']")

        If estado = "AC" Then

            Select Case codigo

                Case "30"
                    ObtenerComboIVA_A5 = 1
                    Exit Function

                Case "32"
                    ObtenerComboIVA_A5 = 3
                    Exit Function

                Case "20"
                    ObtenerComboIVA_A5 = 4
                    Exit Function

            End Select

        End If

    Next nodo

End Function



' ============================================================
' Busca una provincia en SQL Server por su descripcion.
'
' Tabla: Provincias
' Campos: codigo, Descripcion
'
' conexion: conexion ADODB abierta a SQL Server.
' ============================================================

Public Function BuscarProvinciaA5( _
                    ByVal conexion As ADODB.Connection, _
                    ByVal descripcion As String, _
                    ByRef codigo As String, _
                    ByRef descripcionBD As String) As Boolean

    On Error GoTo ControlError

    Dim rs As ADODB.Recordset
    Dim cmd As ADODB.Command

    BuscarProvinciaA5 = False

    codigo = ""
    descripcionBD = ""

    If Trim$(descripcion) = "" Then Exit Function
    
    If Trim$(descripcion) = "CIUDAD AUTONOMA BUENOS AIRES" Then
     descripcion = "CAPITAL FEDERAL"
    End If
    
    Set cmd = New ADODB.Command

    Set cmd.ActiveConnection = conexion

    cmd.CommandType = adCmdText

    cmd.CommandText = _
        "SELECT codigo, Descripcion " & _
        "FROM Provincias " & _
        "WHERE UPPER(LTRIM(RTRIM(Descripcion))) = UPPER(?)"

    ' Parámetro para evitar problemas con comillas
    ' y concatenaciones de texto.

    cmd.Parameters.Append _
    cmd.CreateParameter("pDescripcion", _
                        adVarWChar, adParamInput, 100, Trim$(descripcion))
    
    
    Set rs = New ADODB.Recordset
    rs.Open cmd, , adOpenForwardOnly, adLockReadOnly

    If Not rs.EOF Then

        codigo = Trim$(CStr(rs.Fields("codigo").Value))

        descripcionBD = Trim$(CStr(rs.Fields("Descripcion").Value))

        BuscarProvinciaA5 = True

    End If

    rs.Close

    Set rs = Nothing
    Set cmd = Nothing

    Exit Function

ControlError:

    BuscarProvinciaA5 = False

    On Error Resume Next

    If Not rs Is Nothing Then
        If rs.State <> adStateClosed Then rs.Close
    End If

    Set rs = Nothing
    Set cmd = Nothing

End Function





