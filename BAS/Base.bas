Attribute VB_Name = "Base"






Private Declare Function GetPrivateProfileString Lib "kernel32" Alias "GetPrivateProfileStringA" ( _
    ByVal lpApplicationName As String, _
    ByVal lpKeyName As Any, _
    ByVal lpDefault As String, _
    ByVal lpReturnedString As String, _
    ByVal nSize As Long, _
    ByVal lpFileName As String) As Long


Public PathAccess As String
Public PathBase As String
Public MatDias(7) As String





Function ConnectPRUEBA() As String
    ConnectPRUEBA = ""
End Function




Function Connect() As String

Dim RutaIni As String
Dim sServidor As String
Dim sBaseDatos As String
Dim sUsuario As String
Dim sClave As String
'Dim Connect As String

' Definimos la ruta del archivo .ini en la misma carpeta del programa
RutaIni = App.Path & "\logehini.ini"

' Leemos cada uno de los parámetros guardados en el archivo .ini
sServidor = LeerIni("CONEXION", "Servidor", RutaIni)
sBaseDatos = LeerIni("CONEXION", "BaseDatos", RutaIni)
sUsuario = LeerIni("CONEXION", "Usuario", RutaIni)
sClave = LeerIni("CONEXION", "Clave", RutaIni)

' Validamos brevemente que se hayan podido leer los datos esenciales
If sServidor = "" Or sBaseDatos = "" Then
    MsgBox "No se pudo leer la configuración de conexión en " & RutaIni, vbCritical, "Error de Configuración"
    End
End If

' Armamos dinámicamente tu cadena de conexión OLE DB
Connect = "Provider=SQLOLEDB.1" _
        & ";Data Source=" & sServidor _
        & ";Initial Catalog=" & sBaseDatos _
        & ";User ID=" & sUsuario _
        & ";Password=" & sClave & ";"


End Function

Function ConnectPRUEBArpt() As String
    ConnectPRUEBArpt = ""
End Function

Function Connectrpt() As String
    Connectrpt = oEmpp.CarpetaSalida & "\"
End Function



Public Function LoadMatSemana()
    MatDias(0) = "Domingo"
    MatDias(1) = "Lunes"
    MatDias(2) = "Martes"
    MatDias(3) = "Miercoles"
    MatDias(4) = "Jueves"
    MatDias(5) = "Viernes"
    MatDias(6) = "Sabado"
End Function



Public Function LeerIni(Seccion As String, Clave As String, Archivo As String) As String
    Dim Buffer As String
    Dim Res As Long
    Buffer = String$(255, 0)
    Res = GetPrivateProfileString(Seccion, Clave, "", Buffer, 255, Archivo)
    If Res > 0 Then
        LeerIni = Left$(Buffer, Res)
    Else
        LeerIni = ""
    End If
End Function



Public Sub ConfigurarConexionCrystalNOOO(ByRef rpt As CRAXDRT.Report)

'    Dim tbl As CRAXDRT.DatabaseTable
'
'    Dim RutaIni As String
'    Dim sServidor As String
'    Dim sBaseDatos As String
'    Dim sUsuario As String
'    Dim sClave As String
'
'    RutaIni = App.Path & "\logehini.ini"
'
'    sServidor = LeerIni("CONEXION", "Servidor", RutaIni)
'    sBaseDatos = LeerIni("CONEXION", "BaseDatos", RutaIni)
'    sUsuario = LeerIni("CONEXION", "Usuario", RutaIni)
'    sClave = LeerIni("CONEXION", "Clave", RutaIni)
'
'    For Each tbl In rpt.Database.Tables
'
'
'        tbl.ConnectBufferString
'
'        tbl.ConnectionProperties("Provider") = "SQLOLEDB"
'        tbl.ConnectionProperties("Data Source") = sServidor
'        tbl.ConnectionProperties("Initial Catalog") = sBaseDatos
'        tbl.ConnectionProperties("User ID") = sUsuario
'        tbl.ConnectionProperties("Password") = sClave
'
'        tbl.SetLogOnInfo _
'            sServidor, _
'            sBaseDatos, _
'            sUsuario, _
'            sClave
'
'    Next

End Sub



Public Sub ConfigurarConexionCrystal(ByRef rpt As CRAXDRT.Report)

    Dim tbl As CRAXDRT.DatabaseTable

    Dim RutaIni As String
    Dim sServidor As String
    Dim sBaseDatos As String
    Dim sUsuario As String
    Dim sClave As String

    RutaIni = App.Path & "\logehini.ini"

    sServidor = LeerIni("CONEXION", "Servidor", RutaIni)
    sBaseDatos = LeerIni("CONEXION", "BaseDatos", RutaIni)
    sUsuario = LeerIni("CONEXION", "Usuario", RutaIni)
    sClave = LeerIni("CONEXION", "Clave", RutaIni)

    For Each tbl In rpt.Database.Tables

        tbl.SetLogOnInfo _
            sServidor, _
            sBaseDatos, _
            sUsuario, _
            sClave

    Next tbl




'For Each tbl In rpt.Database.Tables
'    Debug.Print tbl.Name
'    Debug.Print tbl.ConnectBufferString
'Next



End Sub





