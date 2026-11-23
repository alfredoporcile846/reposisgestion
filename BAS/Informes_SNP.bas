Attribute VB_Name = "Informes_SNP"
Option Explicit

Dim Db As Database
Dim Rs As Recordset
Dim oApp  As Object

' función que permite abrir una clave de registro
' con nivel de permisos
Private Declare Function RegOpenKeyEx Lib "advapi32.dll" _
                Alias "RegOpenKeyExA" _
                (ByVal hKey As Long, _
                ByVal lpSubKey As String, _
                ByVal Reserved As Long, _
                ByVal samDesired As Long, _
                phkResult As Long) As Long
               
' función que permite leer el valor de una clave de registro
Private Declare Function RegQueryValueEx Lib "advapi32.dll" _
                Alias "RegQueryValueExA" _
                (ByVal hKey As Long, _
                ByVal lpValueName As String, _
                ByVal lpReserved As Long, _
                lpType As Long, _
                lpData As Any, _
                lpcbData As Long) As Long

' función para establecer el valor de una clave de registro
Private Declare Function RegSetValueEx Lib "advapi32.dll" _
                Alias "RegSetValueExA" _
                (ByVal hKey As Long, _
                ByVal lpValueName As String, _
                ByVal Reserved As Long, _
                ByVal dwType As Long, _
                lpData As Any, _
                ByVal cbData As Long) As Long
                
' función para cerrar un manipulador de una clave de registro
Private Declare Function RegCloseKey Lib "advapi32.dll" _
                (ByVal hKey As Long) As Long
                
' constantes de claves predefinidas
Public Const HKEY_LOCAL_MACHINE = &H80000002
' constante de permiso de escritura
Private Const KEY_SET_VALUE = &H2
' constante que indica éxito al acceder a una clave
Private Const ERROR_SUCCESS = 0&
' tipo de datos de cadena Unicode terminada en valor nulo
Private Const REG_SZ = 1&

' Función que establece valores del registro
Public Function SetKeyValue(RegKey As Long, _
                             sKey As String, _
                             ValueName As String, _
                             lpData As String) As Boolean
Dim hKey As Long

    ' si se puede abrir la clave de registro para escritura
    If RegOpenKeyEx( _
                    RegKey, _
                    sKey, _
                    0&, _
                    KEY_SET_VALUE, _
                    hKey) = ERROR_SUCCESS Then
        ' si podemos establecer el valor que queremos...
        If RegSetValueEx( _
                         hKey, _
                         ValueName, _
                         0&, _
                         REG_SZ, _
                         ByVal lpData, _
                         Len(lpData)) = ERROR_SUCCESS Then
            ' ... hemos tenido éxito
            SetKeyValue = True
        End If
        ' cerrramos el manipulador de la clave de registro
         Call RegCloseKey(hKey)
    End If
    
End Function

Public Function ChangeReg() As Boolean
Dim RegKey As Long
Dim sKey As String
Dim ValueName As String
Dim CorrectValue As String

    ' clave del registro
    RegKey = HKEY_LOCAL_MACHINE
    ' ruta del valor de registro para Access XP
    sKey = "SOFTWARE\Microsoft\Office\10.0\Access\Report Formats"
    ' nombre del valor
    ValueName = "Snapshot Format"
    ' valor correcto
    CorrectValue = "snp,,1,Snapshot Format (*.snp),0"
    
    If SetKeyValue(RegKey, sKey, ValueName, CorrectValue) Then
        ' cambiado!
        ChangeReg = True
    End If
    ' ruta del valor de registro para Access 2003
    sKey = "SOFTWARE\Microsoft\Office\11.0\Access\Report Formats"
    If SetKeyValue(RegKey, sKey, ValueName, CorrectValue) Then
        ' cambiado!
        ChangeReg = True
    End If
    
End Function


'''''''''''''''''''''''''''''''''''''
'
'FUNCION A SER LLAMADA DESDE AFUERA
'
'''''''''''''''''''''''''''''''''''''
Public Sub InformesAccess(sPathBase As String, sNombreInforme As String, Optional sFiltro As String = "")
Dim ObjectType As Integer
Dim ReportName As String
Dim ExportFormat As String
Dim SNPFile As String
Dim strInSQL As String
Dim OnlyOnce As Boolean
Dim nDesp As Long

    If sNombreInforme = "" Then
        MsgBox "Especifique el nombre del informe...", vbOKOnly + vbInformation, kATENCION
    End If


    
    
    ObjectType = 3                                              ' acOutputReport
    ReportName = sNombreInforme                                 ' Nombre del informe
    ExportFormat = "Snapshot Format (*.snp)"                    ' formato al que se exportará el informe
    'SNPFile = App.Path & "\" & sNombreInforme & ".snp"          ' nombre y ruta del archivo que se exportará
    SNPFile = "c:\" & sNombreInforme & ".snp"          ' nombre y ruta del archivo que se exportará
    
    If Dir(SNPFile) <> "" Then
        Kill SNPFile
    End If
    
    
    Set oApp = GetObject(sPathBase)
    oApp.docmd.OpenReport ReportName, 2, , sFiltro
    
    On Error GoTo ERR_OutputTo
    
    
    Screen.MousePointer = vbHourglass
    ' exportamos el informe seleccionado al formato snapshot
    oApp.docmd.OutputTo ObjectType, ReportName, ExportFormat, SNPFile
    Screen.MousePointer = vbNormal
    
    ' cargamos el formulario donde se visualizarán los informes
    'Load frmInformeVistaPrevia
    'frmInformeVistaPrevia.Caption = sNombreInforme
    'frmInformeVistaPrevia.snpv.SnapshotPath = SNPFile
    'frmInformeVistaPrevia.snpv.Zoom = snapZoomToFit
    'frmInformeVistaPrevia.Show vbModal
    
    
    oApp.Quit
    Set oApp = Nothing
    
    Exit Sub
    
'''''''''''''''''''''''''''''''''''''''''''''''''''''
' Manejo de Errores
'''''''''''''''''''''''''''''''''''''''''''''''''''''
ERR_OutputTo:
    If OnlyOnce = False Then
        ' si el formato snapshot no está disponible
        If Err = 2282 Then
            ' si se han podido cambiar las entradas erróneas del registro
            If ChangeReg() Then
                ' reiniciaremos la aplicación Access para que los cambios
                ' surtan efecto
                Set oApp = Nothing
                Set oApp = GetObject(sPathBase)
                
                ' volvemos a intentarlo
                OnlyOnce = True
                Resume
            Else
                MsgBox "Ha ocurrido un error imprevisto"
            End If
        Else
            MsgBox "Error: " & Err.Number & vbCrLf & vbCrLf & Err.Description
        End If
    Else
        MsgBox "No se puede ejecutar el ejemplo"
    End If
End Sub
