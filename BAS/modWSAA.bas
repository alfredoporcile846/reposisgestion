Attribute VB_Name = "modWSAA"
Option Explicit

' ============================================================
' MODULO: modWSAA.bas
'
' OBJETIVO:
'   Autenticar un certificado de cliente contra WSAA de ARCA.
'
' FUNCIONAMIENTO:
'   1. Genera el archivo TRA.
'   2. Firma el TRA utilizando OpenSSL.
'   3. Convierte la firma CMS a Base64.
'   4. Envia la solicitud SOAP a WSAA.
'   5. Recupera Token, Sign y vencimiento.
'
' IMPORTANTE:
'   El Token y el Sign quedan guardados en variables privadas
'   del modulo. No se muestran ni se guardan en archivos.
' ============================================================

' ------------------------------------------------------------
' CONFIGURACION
' ------------------------------------------------------------

Private Const RUTA_OPENSSL As String = _
    "C:\Program Files\OpenSSL-Win64\bin\openssl.exe"

Private Const URL_WSAA As String = _
    "https://wsaa.afip.gov.ar/ws/services/LoginCms"

Private Const NAMESPACE_WSAA As String = _
    "http://wsaa.view.sua.dvadac.desein.afip.gov"

' ------------------------------------------------------------
' DATOS PRIVADOS DEL TICKET DE ACCESO
' ------------------------------------------------------------

Private mToken As String
Private mSign As String
Private mVencimiento As String

' ------------------------------------------------------------
' ESTRUCTURA PARA OBTENER LA FECHA UTC DE WINDOWS
' ------------------------------------------------------------

Private Type SYSTEMTIME
    wYear As Integer
    wMonth As Integer
    wDayOfWeek As Integer
    wDay As Integer
    wHour As Integer
    wMinute As Integer
    wSecond As Integer
    wMilliseconds As Integer
End Type

Private Declare Sub GetSystemTime Lib "kernel32" _
    (ByRef lpSystemTime As SYSTEMTIME)

' ============================================================
' FUNCION PRINCIPAL
'
' Esta es la funcion que llamaremos desde el formulario.
'
' Devuelve:
'   True  = autenticacion exitosa.
'   False = ocurrio algun error.
'
' Parametros:
'   rutaCertificado = archivo CRT del cliente.
'   rutaClave       = archivo KEY del cliente.
'   servicio        = servicio ARCA que queremos utilizar.
'   mensaje         = descripcion del resultado.
' ============================================================

Public Function AutenticarWSAA( _
    ByVal rutaCertificado As String, _
    ByVal rutaClave As String, _
    ByVal servicio As String, _
    ByRef mensaje As String) As Boolean

    Dim rutaTRA As String
    Dim rutaCMS As String

    Dim cmsBase64 As String
    Dim respuestaSOAP As String

    Dim docSOAP As Object
    Dim docTA As Object
    Dim nodoTA As Object

    Dim nodoToken As Object
    Dim nodoSign As Object
    Dim nodoVencimiento As Object

    On Error GoTo ControlError

    ' Limpiamos cualquier ticket anterior.
    mToken = ""
    mSign = ""
    mVencimiento = ""
    mensaje = ""

    ' --------------------------------------------------------
    ' 1. Verificar que existan los archivos necesarios.
    ' --------------------------------------------------------

    If Dir$(RUTA_OPENSSL) = "" Then
        mensaje = "No se encontro OpenSSL: " & RUTA_OPENSSL
        Exit Function
    End If

    If Dir$(rutaCertificado) = "" Then
        mensaje = "No se encontro el certificado: " & rutaCertificado
        Exit Function
    End If

    If Dir$(rutaClave) = "" Then
        mensaje = "No se encontro la clave privada: " & rutaClave
        Exit Function
    End If

    ' Archivos temporales de trabajo.
    rutaTRA = Environ$("TEMP") & "\ARCA_TRA.xml"
    rutaCMS = Environ$("TEMP") & "\ARCA_TRA.cms"

    ' --------------------------------------------------------
    ' 2. Generar el archivo TRA.
    ' --------------------------------------------------------

    If Not GenerarTRA(rutaTRA, servicio, mensaje) Then
        Exit Function
    End If

    ' --------------------------------------------------------
    ' 3. Firmar el TRA con OpenSSL.
    ' --------------------------------------------------------

    If Not FirmarTRA( _
        rutaTRA, _
        rutaCMS, _
        rutaCertificado, _
        rutaClave, _
        mensaje) Then

        Exit Function
    End If
    
    
    
    ' --------------------------------------------------------
    ' 4. Convertir el CMS a Base64.
    ' --------------------------------------------------------

    cmsBase64 = LeerCMSBase64(rutaCMS)

    If Len(cmsBase64) = 0 Then
        mensaje = "No se pudo convertir el archivo CMS a Base64."
        Exit Function
    End If

    ' --------------------------------------------------------
    ' 5. Enviar el CMS a WSAA.
    ' --------------------------------------------------------

    If Not EnviarCMS(cmsBase64, respuestaSOAP, mensaje) Then
        Exit Function
    End If

    ' --------------------------------------------------------
    ' 6. Procesar la respuesta SOAP.
    ' --------------------------------------------------------

    Set docSOAP = CreateObject("MSXML2.DOMDocument.6.0")

    docSOAP.async = False
    docSOAP.validateOnParse = False
    docSOAP.resolveExternals = False

    If Not docSOAP.LoadXML(respuestaSOAP) Then
        mensaje = "La respuesta de WSAA no contiene XML valido."
        Exit Function
    End If

    ' Buscamos el nodo loginCmsReturn.
    Set nodoTA = docSOAP.SelectSingleNode( _
        "//*[local-name()='loginCmsReturn']")

    If nodoTA Is Nothing Then

        mensaje = "WSAA no devolvio loginCmsReturn." & vbCrLf & _
                  docSOAP.documentElement.xml

        Exit Function

    End If

    ' El contenido de loginCmsReturn es otro XML.
    Set docTA = CreateObject("MSXML2.DOMDocument.6.0")

    docTA.async = False

    If Not docTA.LoadXML(CStr(nodoTA.Text)) Then

        mensaje = "No se pudo interpretar el Ticket de Acceso."
        Exit Function

    End If

    ' --------------------------------------------------------
    ' 7. Recuperar Token, Sign y fecha de vencimiento.
    ' --------------------------------------------------------

    Set nodoToken = docTA.SelectSingleNode( _
        "//*[local-name()='token']")

    Set nodoSign = docTA.SelectSingleNode( _
        "//*[local-name()='sign']")

    Set nodoVencimiento = docTA.SelectSingleNode( _
        "//*[local-name()='expirationTime']")

    If nodoToken Is Nothing Or nodoSign Is Nothing Then

        mensaje = "El Ticket de Acceso no contiene Token o Sign."
        Exit Function

    End If

    ' Guardamos los datos en variables privadas.
    mToken = CStr(nodoToken.Text)
    mSign = CStr(nodoSign.Text)

    If Not nodoVencimiento Is Nothing Then
        mVencimiento = CStr(nodoVencimiento.Text)
    End If

    ' --------------------------------------------------------
    ' 8. Autenticacion exitosa.
    ' --------------------------------------------------------

    mensaje = "Autenticacion exitosa."

    AutenticarWSAA = True

    Set docSOAP = Nothing
    Set docTA = Nothing

    Exit Function

ControlError:

    mensaje = "Error en AutenticarWSAA: " & Err.Description

    mToken = ""
    mSign = ""
    mVencimiento = ""

    AutenticarWSAA = False

End Function

' ============================================================
' GENERAR TRA
'
' Genera el XML que indica a ARCA para que servicio solicitamos
' autorizacion.
'
' Se utiliza hora UTC obtenida directamente de Windows.
' ============================================================

Private Function GenerarTRA( _
    ByVal rutaTRA As String, _
    ByVal servicio As String, _
    ByRef mensaje As String) As Boolean

    Dim st As SYSTEMTIME
    Dim fechaUTC As Date

    Dim fechaGeneracion As String
    Dim fechaVencimiento As String

    Dim uniqueId As String
    Dim xmlTRA As String

    On Error GoTo ControlError

    ' Obtener fecha y hora UTC.
    GetSystemTime st

    fechaUTC = DateSerial(st.wYear, st.wMonth, st.wDay) + _
               TimeSerial(st.wHour, st.wMinute, st.wSecond)

    ' Identificador unico basado en Unix Time.
    uniqueId = CStr(DateDiff( _
        "s", DateSerial(1970, 1, 1), Now))

    ' Dejamos un margen de cinco minutos para la generacion.
    fechaGeneracion = Format$( _
        DateAdd("n", -5, fechaUTC), "yyyy-mm-dd") & _
        "T" & Format$(DateAdd("n", -5, fechaUTC), "hh:nn:ss") & "Z"

    ' El TRA vence diez minutos despues de la hora actual.
    fechaVencimiento = Format$( _
        DateAdd("n", 10, fechaUTC), "yyyy-mm-dd") & _
        "T" & Format$(DateAdd("n", 10, fechaUTC), "hh:nn:ss") & "Z"

    ' Construir XML.
    xmlTRA = "<?xml version=""1.0"" encoding=""UTF-8""?>" & vbCrLf

    xmlTRA = xmlTRA & "<loginTicketRequest version=""1.0"">" & vbCrLf

    xmlTRA = xmlTRA & "  <header>" & vbCrLf

    xmlTRA = xmlTRA & "    <uniqueId>" & uniqueId & _
             "</uniqueId>" & vbCrLf

    xmlTRA = xmlTRA & "    <generationTime>" & fechaGeneracion & _
             "</generationTime>" & vbCrLf

    xmlTRA = xmlTRA & "    <expirationTime>" & fechaVencimiento & _
             "</expirationTime>" & vbCrLf

    xmlTRA = xmlTRA & "  </header>" & vbCrLf

    xmlTRA = xmlTRA & "  <service>" & servicio & "</service>" & vbCrLf

    xmlTRA = xmlTRA & "</loginTicketRequest>"

    ' Guardar el XML en UTF-8.
    If Not GuardarTextoUTF8(rutaTRA, xmlTRA) Then

        mensaje = "No se pudo guardar el archivo TRA."
        Exit Function

    End If

    GenerarTRA = True

    Exit Function

ControlError:

    mensaje = "Error generando TRA: " & Err.Description

End Function

' ============================================================
' FIRMAR TRA
'
' Ejecuta OpenSSL para generar el archivo CMS.
'
' Se muestra la ventana de comandos para permitir ingresar
' la contraseña de la clave si esta estuviera protegida.
' ============================================================

Private Function FirmarTRA( _
    ByVal rutaTRA As String, _
    ByVal rutaCMS As String, _
    ByVal rutaCertificado As String, _
    ByVal rutaClave As String, _
    ByRef mensaje As String) As Boolean

    Dim comando As String
    Dim shell As Object
    Dim resultado As Long

    On Error GoTo ControlError

    comando = """" & RUTA_OPENSSL & """ smime -sign"

    comando = comando & " -in """ & rutaTRA & """"

    comando = comando & " -signer """ & rutaCertificado & """"

    comando = comando & " -inkey """ & rutaClave & """"

    comando = comando & " -out """ & rutaCMS & """"

    comando = comando & " -outform DER -nodetach -md sha1"

    Set shell = CreateObject("WScript.Shell")

    ' Ejecutar OpenSSL y esperar a que termine.
    resultado = shell.Run(comando, 1, True)

    Set shell = Nothing

    If resultado <> 0 Then

        mensaje = "OpenSSL no pudo generar la firma CMS." & _
                  " Codigo de salida: " & CStr(resultado)

        Exit Function

    End If

    If Dir$(rutaCMS) = "" Then

        mensaje = "OpenSSL no genero el archivo CMS."

        Exit Function

    End If

    FirmarTRA = True

    Exit Function

ControlError:

    mensaje = "Error ejecutando OpenSSL: " & Err.Description

End Function

' ============================================================
' LEER CMS Y CONVERTIR A BASE64
'
' Lee el archivo binario DER y lo convierte a Base64 utilizando
' MSXML.
' ============================================================

Private Function LeerCMSBase64( _
    ByVal rutaCMS As String) As String

    Dim numeroArchivo As Integer
    Dim cantidadBytes As Long

    Dim datos() As Byte

    Dim documento As Object
    Dim nodo As Object

    On Error GoTo ControlError

    If Dir$(rutaCMS) = "" Then Exit Function

    numeroArchivo = FreeFile

    Open rutaCMS For Binary Access Read As #numeroArchivo

    cantidadBytes = LOF(numeroArchivo)

    If cantidadBytes <= 0 Then

        Close #numeroArchivo
        Exit Function

    End If

    ReDim datos(0 To cantidadBytes - 1)

    Get #numeroArchivo, , datos

    Close #numeroArchivo

    ' Convertir bytes binarios a Base64.
    Set documento = CreateObject("MSXML2.DOMDocument.6.0")

    Set nodo = documento.createElement("base64")

    nodo.DataType = "bin.base64"
    nodo.nodeTypedValue = datos

    LeerCMSBase64 = CStr(nodo.Text)

    ' Eliminar saltos de linea del Base64.
    LeerCMSBase64 = Replace(LeerCMSBase64, vbCr, "")
    LeerCMSBase64 = Replace(LeerCMSBase64, vbLf, "")

    Set nodo = Nothing
    Set documento = Nothing

    Exit Function

ControlError:

    On Error Resume Next

    Close #numeroArchivo

    LeerCMSBase64 = ""

End Function

' ============================================================
' ENVIAR CMS A WSAA
'
' Utiliza MSXML ServerXMLHTTP para enviar el mensaje SOAP.
' ============================================================

Private Function EnviarCMS( _
    ByVal cmsBase64 As String, _
    ByRef respuestaSOAP As String, _
    ByRef mensaje As String) As Boolean

    Dim http As Object
    Dim cuerpoSOAP As String

    On Error GoTo ControlError

    ' Construir el mensaje SOAP.
    cuerpoSOAP = "<?xml version=""1.0"" encoding=""UTF-8""?>" & _
        "<soapenv:Envelope " & _
        "xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"" " & _
        "xmlns:wsaa=""" & NAMESPACE_WSAA & """>" & _
        "<soapenv:Header/>" & _
        "<soapenv:Body>" & _
        "<wsaa:loginCms>" & _
        "<wsaa:in0>" & cmsBase64 & "</wsaa:in0>" & _
        "</wsaa:loginCms>" & _
        "</soapenv:Body>" & _
        "</soapenv:Envelope>"

    ' Crear objeto HTTP.
    Set http = CreateObject("MSXML2.ServerXMLHTTP.6.0")

    ' Tiempos maximos de espera en milisegundos.
    http.setTimeouts 30000, 30000, 60000, 60000

    ' Abrir conexion HTTPS.
    http.Open "POST", URL_WSAA, False

    http.setRequestHeader "Content-Type", _
        "text/xml; charset=utf-8"

    http.setRequestHeader "SOAPAction", "urn:LoginCms"

    ' Enviar solicitud.
    http.Send cuerpoSOAP

    respuestaSOAP = CStr(http.responseText)

    ' Verificar codigo HTTP.
    If http.Status <> 200 Then

        mensaje = "WSAA devolvio HTTP " & CStr(http.Status) & _
                  " - " & http.StatusText & vbCrLf & _
                  respuestaSOAP

        Exit Function

    End If

    EnviarCMS = True

    Set http = Nothing

    Exit Function

ControlError:

    mensaje = "Error de conexion con WSAA: " & Err.Description

    Set http = Nothing

End Function

' ============================================================
' FUNCIONES DE ACCESO AL TICKET
'
' Devuelven los datos almacenados en variables privadas.
' No muestran ni guardan el Token o Sign.
' ============================================================

Public Function ObtenerTokenWSAA() As String

    ObtenerTokenWSAA = mToken

End Function

Public Function ObtenerSignWSAA() As String

    ObtenerSignWSAA = mSign

End Function

Public Function ObtenerVencimientoWSAA() As String

    ObtenerVencimientoWSAA = mVencimiento

End Function

' ============================================================
' FIN DEL MODULO modWSAA.bas
' ============================================================





Private Function GuardarTextoUTF8(ByVal ruta As String, _
                                  ByVal contenido As String) As Boolean

    On Error GoTo ControlError

    Dim archivoTexto As Object
    Dim archivoBinario As Object
    Dim archivoFinal As Object

    Dim rutaTemporal As String

    GuardarTextoUTF8 = False

    ' Archivo temporal que inicialmente tendrá el BOM
    rutaTemporal = ruta & ".tmp"

    ' -------------------------------------------------
    ' 1. Guardamos el contenido como UTF-8
    ' -------------------------------------------------

    Set archivoTexto = CreateObject("ADODB.Stream")

    archivoTexto.Type = 2
    archivoTexto.Charset = "utf-8"
    archivoTexto.Open

    archivoTexto.WriteText contenido
    archivoTexto.SaveToFile rutaTemporal, 2
    archivoTexto.Close

    ' -------------------------------------------------
    ' 2. Abrimos el archivo como binario
    ' -------------------------------------------------

    Set archivoBinario = CreateObject("ADODB.Stream")

    archivoBinario.Type = 1
    archivoBinario.Open
    archivoBinario.LoadFromFile rutaTemporal

    ' -------------------------------------------------
    ' 3. Saltamos los primeros 3 bytes (BOM UTF-8)
    ' -------------------------------------------------

    archivoBinario.Position = 3

    ' -------------------------------------------------
    ' 4. Copiamos el contenido sin BOM
    ' -------------------------------------------------

    Set archivoFinal = CreateObject("ADODB.Stream")

    archivoFinal.Type = 1
    archivoFinal.Open

    archivoBinario.CopyTo archivoFinal

    archivoFinal.SaveToFile ruta, 2

    ' -------------------------------------------------
    ' 5. Cerramos y eliminamos el archivo temporal
    ' -------------------------------------------------

    archivoBinario.Close
    archivoFinal.Close

    Kill rutaTemporal

    GuardarTextoUTF8 = True

    Exit Function

ControlError:

    GuardarTextoUTF8 = False

    On Error Resume Next

    If Not archivoTexto Is Nothing Then archivoTexto.Close
    If Not archivoBinario Is Nothing Then archivoBinario.Close
    If Not archivoFinal Is Nothing Then archivoFinal.Close

End Function


' Devuelve las credenciales obtenidas mediante WSAA.
' Las utiliza el módulo de consulta del Padrón A5.
Public Sub ObtenerCredencialesWSAA(ByRef token As String, ByRef firma As String)
    token = mToken
    firma = mSign
End Sub




'------------------------------------------------------------
' Verifica si el ticket WSAA guardado en memoria sigue vigente.
' Se renueva 5 minutos antes de su vencimiento.
'------------------------------------------------------------
Private Function TicketWSAAVigente() As Boolean

    Dim vencimiento As String
    Dim fechaVencimiento As Date

    TicketWSAAVigente = False

    ' Verificar que tengamos Token y Sign.
    If Trim$(ObtenerTokenWSAA()) = "" Then Exit Function
    If Trim$(ObtenerSignWSAA()) = "" Then Exit Function

    ' Obtener fecha de vencimiento informada por ARCA.
    vencimiento = ObtenerVencimientoWSAA()

    If Len(vencimiento) < 19 Then Exit Function

    On Error GoTo ControlError

    ' Convertir la fecha ISO de ARCA a una fecha de VB6.
    ' Ejemplo: 2026-11-12T13:41:18.312-03:00
    fechaVencimiento = _
        DateSerial(CInt(Left$(vencimiento, 4)), _
                   CInt(Mid$(vencimiento, 6, 2)), _
                   CInt(Mid$(vencimiento, 9, 2))) + _
        TimeSerial(CInt(Mid$(vencimiento, 12, 2)), _
                   CInt(Mid$(vencimiento, 15, 2)), _
                   CInt(Mid$(vencimiento, 18, 2)))

    ' Dejamos un margen de seguridad de 5 minutos.
    TicketWSAAVigente = (Now < DateAdd("n", -5, fechaVencimiento))

    Exit Function

ControlError:
    TicketWSAAVigente = False

End Function


'------------------------------------------------------------
' Autentica solamente cuando no existe un ticket vigente.
' Si el ticket sigue vigente, reutiliza el existente.
'------------------------------------------------------------
Public Function AutenticarWSAASiNecesario( _
                    ByVal pathCrt As String, _
                    ByVal pathKey As String, _
                    ByVal servicio As String, _
                    ByRef mensaje As String) As Boolean

    ' Si ya tenemos un ticket vigente, no volvemos a autenticar.
    If TicketWSAAVigente() Then

        mensaje = "Se reutiliza el ticket WSAA vigente."
        AutenticarWSAASiNecesario = True
        Exit Function

    End If

    ' Si no existe o venció, solicitamos uno nuevo.
    AutenticarWSAASiNecesario = _
        AutenticarWSAA(pathCrt, pathKey, servicio, mensaje)

End Function






