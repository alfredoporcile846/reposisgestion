VERSION 5.00
Begin VB.Form frmUsuarios 
   Caption         =   "ABM de Usuarios"
   ClientHeight    =   6960
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   6150
   LinkTopic       =   "Form1"
   ScaleHeight     =   6960
   ScaleWidth      =   6150
   StartUpPosition =   3  'Windows Default
   Begin VB.ListBox lstUsuarios 
      Height          =   2010
      Left            =   0
      TabIndex        =   14
      Top             =   0
      Width           =   4935
   End
   Begin VB.CommandButton btnNuevo 
      Caption         =   "Alta"
      Height          =   600
      Left            =   5040
      Picture         =   "frmUsuarios.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   2760
      Width           =   870
   End
   Begin VB.CommandButton btnEliminar 
      Caption         =   "Eliminar"
      Height          =   600
      Left            =   5040
      Picture         =   "frmUsuarios.frx":058A
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   3720
      Width           =   870
   End
   Begin VB.CommandButton btnSalir 
      Caption         =   "Salir"
      Height          =   600
      Left            =   5040
      Picture         =   "frmUsuarios.frx":06D4
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   5520
      Width           =   870
   End
   Begin VB.CommandButton btnGuardar 
      Caption         =   "Guardar"
      Height          =   600
      Left            =   5040
      Picture         =   "frmUsuarios.frx":081E
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   4320
      Width           =   870
   End
   Begin VB.CommandButton btnCancelar 
      Cancel          =   -1  'True
      Caption         =   "Cerrar"
      Height          =   600
      Left            =   5040
      Picture         =   "frmUsuarios.frx":0968
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   4920
      Width           =   870
   End
   Begin VB.Frame frmDatos 
      Caption         =   "Datos del usuario"
      Height          =   4575
      Left            =   0
      TabIndex        =   0
      Top             =   2040
      Width           =   4935
      Begin VB.TextBox txtUsuario 
         Height          =   285
         Left            =   600
         TabIndex        =   13
         Top             =   480
         Width           =   3015
      End
      Begin VB.ComboBox cmbPuesto 
         Height          =   315
         Left            =   600
         Style           =   2  'Dropdown List
         TabIndex        =   12
         Top             =   1200
         Width           =   3015
      End
      Begin VB.TextBox txtClave2 
         Height          =   285
         Left            =   600
         TabIndex        =   11
         Text            =   "Text"
         Top             =   2520
         Width           =   3015
      End
      Begin VB.TextBox txtClave 
         Height          =   285
         IMEMode         =   3  'DISABLE
         Left            =   600
         PasswordChar    =   "*"
         TabIndex        =   10
         Text            =   "Text"
         Top             =   1920
         Width           =   3015
      End
      Begin VB.CheckBox chkPuedeAdministrar 
         Caption         =   "Puede administrar"
         Height          =   255
         Left            =   120
         TabIndex        =   9
         Top             =   3960
         Width           =   2775
      End
      Begin VB.CheckBox chkPuedeCambiarEstado 
         Caption         =   "Puede cambiar estado"
         Height          =   255
         Left            =   120
         TabIndex        =   8
         Top             =   3720
         Width           =   2775
      End
      Begin VB.CheckBox chkPuedeInhabilitar 
         Caption         =   "Puede inhabilitar"
         Height          =   255
         Left            =   120
         TabIndex        =   7
         Top             =   3480
         Width           =   2775
      End
      Begin VB.CheckBox chkPuedePasarAYaFacturados 
         Caption         =   "Puede pasar autorizados"
         Height          =   255
         Left            =   120
         TabIndex        =   6
         Top             =   3240
         Width           =   2775
      End
      Begin VB.Label lblPuesto 
         AutoSize        =   -1  'True
         Caption         =   "Puesto:"
         Height          =   195
         Left            =   600
         TabIndex        =   17
         Top             =   960
         Width           =   540
      End
      Begin VB.Label lblClave 
         AutoSize        =   -1  'True
         Caption         =   "Clave:"
         Height          =   195
         Left            =   600
         TabIndex        =   16
         Top             =   1680
         Width           =   450
      End
      Begin VB.Label lblClave2 
         Caption         =   "Repetir clave:"
         Height          =   195
         Left            =   600
         TabIndex        =   15
         Top             =   2280
         Width           =   990
      End
   End
End
Attribute VB_Name = "frmUsuarios"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================
' frmUsuarios (20261110)
' ABM de usuarios (tabla pass): Usuario + Puesto asignado
' (pass.IdPuesto, nuevo 20261110) + clave encriptada con
' CodificarClave (LoadUser.bas) + los 4 permisos legacy.
' La clave puede quedar vacia (NULL en la base = sin clave).
' =============================================================

Private lInEdit As Boolean
Private lNew As Boolean
Private nIdEdit As Long

Private Sub Form_Load()
Dim rs As New ADODB.Recordset
Dim conn As ADODB.Connection

    Set conn = New ADODB.Connection
    conn.ConnectionString = Connect
    conn.Open

    rs.Open " SELECT IdPuesto, Nombre FROM PuestosVenta ORDER BY IdPuesto ", conn, adOpenStatic, adLockReadOnly
    cmbPuesto.Clear
    Do While Not rs.EOF
        cmbPuesto.AddItem rs!IdPuesto & " - " & rs!Nombre & ""
        rs.MoveNext
    Loop
    rs.Close
    conn.Close

    lInEdit = False
    lNew = False
    Call CargarUsuarios
    Call Limpio
    Call EnableEdit(False)

    Call PieDeFormulario(Me)

End Sub

Private Sub CargarUsuarios()
Dim rs As New ADODB.Recordset
Dim conn As ADODB.Connection

    Set conn = New ADODB.Connection
    conn.ConnectionString = Connect
    conn.Open

    rs.Open " SELECT IdUser, Usuario FROM pass ORDER BY IdUser ", conn, adOpenStatic, adLockReadOnly
    lstUsuarios.Clear
    Do While Not rs.EOF
        lstUsuarios.AddItem rs!IdUser & " - " & rs!Usuario & ""
        rs.MoveNext
    Loop
    rs.Close
    conn.Close

End Sub

Private Sub Limpio()
    txtUsuario.Text = ""
    cmbPuesto.ListIndex = -1
    txtClave.Text = ""
    txtClave2.Text = ""
    chkPuedeAdministrar.Value = 0
    chkPuedeCambiarEstado.Value = 0
    chkPuedeInhabilitar.Value = 0
    chkPuedePasarAYaFacturados.Value = 0
    nIdEdit = 0
End Sub

Private Sub EnableEdit(lEdit As Boolean)
    frmDatos.Enabled = lEdit
    txtUsuario.Enabled = lEdit
    cmbPuesto.Enabled = lEdit
    txtClave.Enabled = lEdit
    txtClave2.Enabled = lEdit
    chkPuedeAdministrar.Enabled = lEdit
    chkPuedeCambiarEstado.Enabled = lEdit
    chkPuedeInhabilitar.Enabled = lEdit
    chkPuedePasarAYaFacturados.Enabled = lEdit
    btnGuardar.Enabled = lEdit
    btnCancelar.Enabled = lEdit
    btnNuevo.Enabled = Not lEdit
    btnEliminar.Enabled = Not lEdit And lstUsuarios.ListIndex >= 0
End Sub

Private Sub lstUsuarios_Click()
Dim rs As New ADODB.Recordset
Dim conn As ADODB.Connection
Dim nId As Long
Dim nDesp As Long

    If lInEdit Then Exit Sub
    If lstUsuarios.ListIndex < 0 Then Exit Sub

    nId = Val(Left$(lstUsuarios.Text, InStr(lstUsuarios.Text, " - ") - 1))

    Set conn = New ADODB.Connection
    conn.ConnectionString = Connect
    conn.Open

    rs.Open " SELECT IdUser, Usuario, IdPuesto, PuedeAdministrar, PuedeCambiarEstado, PuedeInhabilitar, PuedePasarAYaFacturados FROM pass WHERE IdUser = " & nId, conn, adOpenStatic, adLockReadOnly
    If (rs.BOF And rs.EOF) = False Then
        nIdEdit = rs!IdUser
        txtUsuario.Text = rs!Usuario & ""
        Call MarcarPuesto(Val(rs!IdPuesto & ""))
        chkPuedeAdministrar.Value = IIf(Val(rs!PuedeAdministrar & "") = 1, 1, 0)
        chkPuedeCambiarEstado.Value = IIf(Val(rs!PuedeCambiarEstado & "") = 1, 1, 0)
        chkPuedeInhabilitar.Value = IIf(Val(rs!PuedeInhabilitar & "") = 1, 1, 0)
        chkPuedePasarAYaFacturados.Value = IIf(Val(rs!PuedePasarAYaFacturados & "") = 1, 1, 0)
    End If
    rs.Close
    conn.Close

    txtClave.Text = ""
    txtClave2.Text = ""

    btnEliminar.Enabled = True

End Sub

Private Sub MarcarPuesto(nIdPuesto As Long)
Dim nDesp As Long

    cmbPuesto.ListIndex = -1
    If nIdPuesto <= 0 Then Exit Sub

    For nDesp = 0 To cmbPuesto.ListCount - 1
        If Val(Left$(cmbPuesto.List(nDesp), InStr(cmbPuesto.List(nDesp), " - ") - 1)) = nIdPuesto Then
            cmbPuesto.ListIndex = nDesp
            Exit Sub
        End If
    Next

End Sub

Private Function PuestoElegido() As Long

    PuestoElegido = 0
    If cmbPuesto.ListIndex < 0 Then Exit Function
    PuestoElegido = Val(Left$(cmbPuesto.Text, InStr(cmbPuesto.Text, " - ") - 1))

End Function

Private Sub btnNuevo_Click()
    lInEdit = True
    lNew = True
    Call Limpio
    Call EnableEdit(True)
    txtUsuario.SetFocus
End Sub

Private Sub btnGuardar_Click()
Dim conn As ADODB.Connection
Dim rs As New ADODB.Recordset
Dim sUsuario As String
Dim nPuesto As Long
Dim nProxId As Long
Dim sClave As String

    sUsuario = Trim$(txtUsuario.Text)
    nPuesto = PuestoElegido()
    sClave = Trim$(txtClave.Text)

    If sUsuario = "" Then
        MsgBox "Ingrese el nombre del usuario.", vbExclamation, "ATENCION"
        txtUsuario.SetFocus
        Exit Sub
    End If

    If nPuesto <= 0 Then
        MsgBox "Asigne un puesto al usuario.", vbExclamation, "ATENCION"
        Exit Sub
    End If

    If sClave <> "" And sClave <> Trim$(txtClave2.Text) Then
        MsgBox "Las claves no coinciden.", vbExclamation, "ATENCION"
        Exit Sub
    End If

    Set conn = New ADODB.Connection
    conn.ConnectionString = Connect
    conn.Open

    ' nombre duplicado (sin contar el propio en edicion)
    rs.Open " SELECT COUNT(*) AS Cant FROM pass WHERE Usuario = '" & Replace(sUsuario, Chr(39), Chr(39) & Chr(39)) & "' AND IdUser <> " & nIdEdit, conn, adOpenStatic, adLockReadOnly
    If Val(rs!cant & "") > 0 Then
        rs.Close
        conn.Close
        MsgBox "Ya existe un usuario con ese nombre.", vbCritical, "ATENCION"
        Exit Sub
    End If
    rs.Close

    If lNew Then
        rs.Open " SELECT ISNULL(MAX(IdUser), 0) + 1 AS Prox FROM pass ", conn, adOpenStatic, adLockReadOnly
        nProxId = Val(rs!Prox & "")
        rs.Close
        conn.Execute " INSERT INTO pass (IdUser, Usuario, Password, PuedeAdministrar, PuedeCambiarEstado, PuedeInhabilitar, PuedePasarAYaFacturados, IdPuesto) VALUES (" & nProxId & ", '" & Replace(sUsuario, Chr(39), Chr(39) & Chr(39)) & "', " & ClaveParaSQL(sClave) & ", " & chkPuedeAdministrar.Value & ", " & chkPuedeCambiarEstado.Value & ", " & chkPuedeInhabilitar.Value & ", " & chkPuedePasarAYaFacturados.Value & ", " & nPuesto & ")"
    Else
        conn.Execute " UPDATE pass SET Usuario = '" & Replace(sUsuario, Chr(39), Chr(39) & Chr(39)) & "', IdPuesto = " & nPuesto & ", PuedeAdministrar = " & chkPuedeAdministrar.Value & ", PuedeCambiarEstado = " & chkPuedeCambiarEstado.Value & ", PuedeInhabilitar = " & chkPuedeInhabilitar.Value & ", PuedePasarAYaFacturados = " & chkPuedePasarAYaFacturados.Value & ClaveUpdate(sClave) & " WHERE IdUser = " & nIdEdit
    End If

    conn.Close

    lInEdit = False
    lNew = False
    Call EnableEdit(False)
    Call Limpio
    Call CargarUsuarios

End Sub

' Password para INSERT: CodificarClave(tipo) o NULL si quedo vacia
Private Function ClaveParaSQL(sClave As String) As String

    If sClave = "" Then
        ClaveParaSQL = "NULL"
    Else
        ClaveParaSQL = "'" & Replace(CodificarClave(sClave), Chr(39), Chr(39) & Chr(39)) & "'"
    End If

End Function

' UPDATE de Password: solo toca la clave si el usuario tipeo una nueva
Private Function ClaveUpdate(sClave As String) As String

    If sClave = "" Then
        ClaveUpdate = ""   ' sin cambio de clave
    Else
        ClaveUpdate = ", Password = '" & Replace(CodificarClave(sClave), Chr(39), Chr(39) & Chr(39)) & "'"
    End If

End Function

Private Sub btnEliminar_Click()
Dim conn As ADODB.Connection
Dim rs As New ADODB.Recordset
Dim n As Long

    If lstUsuarios.ListIndex < 0 Then Exit Sub
    If nIdEdit <= 0 Then Exit Sub

    If nIdEdit = 1 Then
        MsgBox "No se puede eliminar el usuario Admin.", vbCritical, "ATENCION"
        Exit Sub
    End If

    Set conn = New ADODB.Connection
    conn.ConnectionString = Connect
    conn.Open

    ' no eliminar usuarios con sesion activa
    rs.Open " SELECT COUNT(*) AS Cant FROM UsuariosEnElSistema WHERE IdUser = " & nIdEdit, conn, adOpenStatic, adLockReadOnly
    n = Val(rs!cant & "")
    rs.Close
    If n > 0 Then
        conn.Close
        MsgBox "No se puede eliminar: el usuario tiene sesion activa en el sistema.", vbCritical, "ATENCION"
        Exit Sub
    End If

    If MsgBox("Elimina el usuario '" & txtUsuario.Text & "'?", vbYesNo + vbQuestion, "ATENCION") = vbYes Then
        conn.Execute " DELETE FROM pass WHERE IdUser = " & nIdEdit
    End If

    conn.Close

    Call Limpio
    Call CargarUsuarios
    btnEliminar.Enabled = False

End Sub

Private Sub btnCancelar_Click()
    lInEdit = False
    lNew = False
    Call Limpio
    Call EnableEdit(False)
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub





