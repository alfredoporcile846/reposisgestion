VERSION 5.00
Begin VB.Form frmLogin 
   Caption         =   "Ingreso al sistema"
   ClientHeight    =   2070
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   5745
   LinkTopic       =   "Form1"
   ScaleHeight     =   2070
   ScaleWidth      =   5745
   StartUpPosition =   3  'Windows Default
   Begin VB.ComboBox cmbUsuario 
      Height          =   315
      Left            =   1080
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   720
      Width           =   2535
   End
   Begin VB.TextBox txtClave 
      Height          =   375
      IMEMode         =   3  'DISABLE
      Left            =   1080
      PasswordChar    =   "*"
      TabIndex        =   2
      Top             =   1200
      Width           =   2415
   End
   Begin VB.CommandButton btnOk 
      Caption         =   "Ingresar"
      Height          =   495
      Left            =   4080
      TabIndex        =   1
      Top             =   480
      Width           =   1215
   End
   Begin VB.CommandButton btnCancel 
      Caption         =   "Cancelar"
      Height          =   495
      Left            =   4080
      TabIndex        =   0
      Top             =   1200
      Width           =   1215
   End
   Begin VB.Label lblUsuario 
      AutoSize        =   -1  'True
      Caption         =   "Usuario:"
      Height          =   195
      Left            =   120
      TabIndex        =   5
      Top             =   720
      Width           =   585
   End
   Begin VB.Label lblClave 
      AutoSize        =   -1  'True
      Caption         =   "Clave:"
      Height          =   195
      Left            =   240
      TabIndex        =   4
      Top             =   1320
      Width           =   450
   End
End
Attribute VB_Name = "frmLogin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================
' frmLogin (20261110)
' Login obligatorio al iniciar el sistema: usuario + clave
' (tabla pass, clave encriptada con CodificarClave) y puesto
' asignado (pass.IdPuesto). Al validar: setea los globals de
' sesion (LoadUser.bas) y registra la sesion en
' UsuariosEnElSistema (IncorporarUsuarioEnCurso).
' La clave puede quedar vacia (en la base NULL/'' = sin clave).
' =============================================================

Private lOk As Boolean

' misma conexion que usa el sistema (LoadUser.bas): Connect o
' ConnectPRUEBA segun el modo de Principal
Private Function ConDeSesion() As String
    If Principal.lblflato.BorderStyle = 0 Then
        ConDeSesion = Connect
    Else
        ConDeSesion = ConnectPRUEBA
    End If
End Function

Private Sub Form_Load()
Dim rs As New ADODB.Recordset
Dim conn As ADODB.Connection

    Set conn = New ADODB.Connection
    conn.ConnectionString = ConDeSesion()
    conn.Open

    rs.Open " SELECT Usuario FROM pass ORDER BY Usuario ", conn, adOpenStatic, adLockReadOnly
    cmbUsuario.Clear
    Do While Not rs.EOF
        cmbUsuario.AddItem rs!Usuario & ""
        rs.MoveNext
    Loop
    rs.Close
    conn.Close

    If cmbUsuario.ListCount > 0 Then cmbUsuario.ListIndex = 0
    txtClave.Text = ""
    lOk = False

    Call CenterWin(Me)
    
    'La clave de Admin es gestion
    
End Sub

Private Sub btnOk_Click()
Dim rs As ADODB.Recordset
Dim conn As ADODB.Connection
Dim sUsuario As String
Dim sClave As String
Dim sClaveDB As String
Dim nIdUser As Long
Dim nIdPuesto As Long
Dim sPuesto As String

    sUsuario = Trim$(cmbUsuario.Text)
    sClave = txtClave.Text

    If sUsuario = "" Then
        MsgBox "Seleccione el usuario.", vbExclamation, "ATENCION"
        Exit Sub
    End If

    Set conn = New ADODB.Connection
    conn.ConnectionString = ConDeSesion()
    conn.Open

    Set rs = New ADODB.Recordset
    rs.Open " SELECT IdUser, Password, IdPuesto FROM pass WHERE Usuario = '" & Replace(sUsuario, Chr(39), Chr(39) & Chr(39)) & "' ", conn, adOpenStatic, adLockReadOnly

    If (rs.BOF And rs.EOF) Then
        rs.Close
        conn.Close
        MsgBox "Usuario inexistente.", vbCritical, "ATENCION"
        Exit Sub
    End If

    nIdUser = Val(rs!idUser & "")
    sClaveDB = rs!Password & ""
    nIdPuesto = Val(rs!idPuesto & "")
    rs.Close

    ' Clave encriptada con CodificarClave (LoadUser.bas).
    ' En la base es NULL o '' si el usuario todavia no definio clave.
    If sClaveDB <> CodificarClave(sClave) Then
        conn.Close
        MsgBox "Clave incorrecta.", vbCritical, "ATENCION"
        txtClave.Text = ""
        txtClave.SetFocus
        Exit Sub
    End If

    If nIdPuesto <= 0 Then
        conn.Close
        MsgBox "El usuario no tiene puesto asignado. Cargue el puesto en el ABM de Usuarios.", vbCritical, "ATENCION"
        Exit Sub
    End If

    Set rs = New ADODB.Recordset
    rs.Open " SELECT Nombre FROM PuestosVenta WHERE IdPuesto = " & nIdPuesto, conn, adOpenStatic, adLockReadOnly
    If (rs.BOF And rs.EOF) Then
        sPuesto = ""
    Else
        sPuesto = rs!Nombre & ""
    End If
    rs.Close
    conn.Close

    ' Empresa emisora (tabla empresas, clase CEmpresas)
    Dim oEmp As CEmpresas
    Set oEmp = New CEmpresas
    oEmp.Cargar
    strGLOBAL_Empresa = oEmp.RazonSocial
    nIdGLOBAL_CODEmpresa = oEmp.codigo
    

    ' Globals de sesion (LoadUser.bas)
    strGLOBAL_ActualUser = sUsuario
    nIdGLOBAL_ActualUser = nIdUser
    nIdGLOBAL_ActualPuesto = nIdPuesto
    strGLOBAL_ActualPuesto = sPuesto
    dGLOBAL_Entrada = Now

    IncorporarUsuarioEnCurso True, sUsuario

    lOk = True
    Unload Me

End Sub

Private Sub btnCancel_Click()
    lOk = False
    Unload Me

End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If Not lOk Then
        ' Sin login no entra al sistema
        Cancel = 1
        End
    End If
End Sub

Private Sub txtClave_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then btnOk_Click
End Sub

Private Sub cmbUsuario_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtClave.SetFocus
End Sub

Private Sub Form_Unload(Cancel As Integer)
    On Error Resume Next
    Set frmLogin = Nothing
End Sub

