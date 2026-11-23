VERSION 5.00
Begin VB.Form frmPuestos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ABM de Puestos de Venta"
   ClientHeight    =   5895
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   7500
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5895
   ScaleWidth      =   7500
   StartUpPosition =   3  'Windows Default
   Begin VB.ListBox lstPuestos 
      Height          =   2205
      Left            =   240
      TabIndex        =   7
      Top             =   960
      Width           =   4455
   End
   Begin VB.TextBox txtId 
      Height          =   315
      Left            =   240
      TabIndex        =   6
      Top             =   600
      Width           =   1215
   End
   Begin VB.TextBox txtNombre 
      Height          =   315
      Left            =   1440
      TabIndex        =   5
      Top             =   600
      Width           =   3255
   End
   Begin VB.CommandButton btnCancelar 
      Cancel          =   -1  'True
      Caption         =   "Cerrar"
      Height          =   600
      Left            =   6000
      Picture         =   "frmPuestos.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   2160
      Width           =   870
   End
   Begin VB.CommandButton btnGuardar 
      Caption         =   "Guardar"
      Height          =   600
      Left            =   6000
      Picture         =   "frmPuestos.frx":014A
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1560
      Width           =   870
   End
   Begin VB.CommandButton btnSalir 
      Caption         =   "Salir"
      Height          =   600
      Left            =   6000
      Picture         =   "frmPuestos.frx":0294
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   2760
      Width           =   870
   End
   Begin VB.CommandButton btnEliminar 
      Caption         =   "Eliminar"
      Height          =   600
      Left            =   6000
      Picture         =   "frmPuestos.frx":03DE
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   960
      Width           =   870
   End
   Begin VB.CommandButton btnNuevo 
      Caption         =   "Alta"
      Height          =   600
      Left            =   6000
      Picture         =   "frmPuestos.frx":0528
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   0
      Width           =   870
   End
   Begin VB.Label lblTitulo 
      AutoSize        =   -1  'True
      Caption         =   "Puestos de venta (tabla PuestosVenta)"
      Height          =   195
      Left            =   240
      TabIndex        =   10
      Top             =   0
      Width           =   2760
   End
   Begin VB.Label lblId 
      AutoSize        =   -1  'True
      Caption         =   "IdPuesto:"
      Height          =   195
      Left            =   240
      TabIndex        =   9
      Top             =   360
      Width           =   675
   End
   Begin VB.Label lblNombre 
      AutoSize        =   -1  'True
      Caption         =   "Nombre:"
      Height          =   195
      Left            =   1440
      TabIndex        =   8
      Top             =   360
      Width           =   600
   End
End
Attribute VB_Name = "frmPuestos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

' =============================================================
' frmPuestos (20261110)
' ABM de PuestosVenta (IdPuesto, Nombre). La vinculacion de
' comprobantes por puesto esta en frmPuestosComprobantes.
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
    lstPuestos.Clear
    Do While Not rs.EOF
        lstPuestos.AddItem rs!IdPuesto & " - " & rs!Nombre & ""
        rs.MoveNext
    Loop
    rs.Close
    conn.Close

    lInEdit = False
    lNew = False
    Call Limpio
    Call EnableEdit(False)

    Call PieDeFormulario(Me)

End Sub

Private Sub Limpio()
    txtId.Text = ""
    txtNombre.Text = ""
End Sub

Private Sub EnableEdit(lEdit As Boolean)
    txtNombre.Enabled = lEdit
    btnGuardar.Enabled = lEdit
    btnCancelar.Enabled = lEdit
    btnNuevo.Enabled = Not lEdit
    btnEliminar.Enabled = Not lEdit And lstPuestos.ListIndex >= 0
End Sub

Private Sub CargarLista()
Dim rs As New ADODB.Recordset
Dim conn As ADODB.Connection

    Set conn = New ADODB.Connection
    conn.ConnectionString = Connect
    conn.Open

    rs.Open " SELECT IdPuesto, Nombre FROM PuestosVenta ORDER BY IdPuesto ", conn, adOpenStatic, adLockReadOnly
    lstPuestos.Clear
    Do While Not rs.EOF
        lstPuestos.AddItem rs!IdPuesto & " - " & rs!Nombre & ""
        rs.MoveNext
    Loop
    rs.Close
    conn.Close

End Sub

Private Sub lstPuestos_Click()
Dim rs As New ADODB.Recordset
Dim conn As ADODB.Connection
Dim nId As Long

    If lInEdit Then Exit Sub
    If lstPuestos.ListIndex < 0 Then Exit Sub

    nId = Val(Left$(lstPuestos.Text, InStr(lstPuestos.Text, " - ") - 1))

    Set conn = New ADODB.Connection
    conn.ConnectionString = Connect
    conn.Open

    rs.Open " SELECT IdPuesto, Nombre FROM PuestosVenta WHERE IdPuesto = " & nId, conn, adOpenStatic, adLockReadOnly
    If (rs.BOF And rs.EOF) = False Then
        txtId.Text = CStr(rs!IdPuesto)
        txtNombre.Text = rs!Nombre & ""
        nIdEdit = rs!IdPuesto
    End If
    rs.Close
    conn.Close

    btnEliminar.Enabled = True

End Sub

Private Sub btnNuevo_Click()
    lInEdit = True
    lNew = True
    Call Limpio
    Call EnableEdit(True)
    txtNombre.SetFocus
End Sub

Private Sub btnGuardar_Click()
Dim conn As ADODB.Connection
Dim rs As New ADODB.Recordset
Dim sNombre As String
Dim nProxId As Long

    sNombre = Trim$(txtNombre.Text)

    If sNombre = "" Then
        MsgBox "Ingrese el nombre del puesto.", vbExclamation, "ATENCION"
        txtNombre.SetFocus
        Exit Sub
    End If

    Set conn = New ADODB.Connection
    conn.ConnectionString = Connect
    conn.Open

    If lNew Then
        ' proximo IdPuesto
        rs.Open " SELECT ISNULL(MAX(IdPuesto), 0) + 1 AS Prox FROM PuestosVenta ", conn, adOpenStatic, adLockReadOnly
        nProxId = Val(rs!Prox & "")
        rs.Close
        conn.Execute " INSERT INTO PuestosVenta (IdPuesto, Nombre) VALUES (" & nProxId & ", '" & Replace(sNombre, Chr(39), Chr(39) & Chr(39)) & "')"
    Else
        conn.Execute " UPDATE PuestosVenta SET Nombre = '" & Replace(sNombre, Chr(39), Chr(39) & Chr(39)) & "' WHERE IdPuesto = " & nIdEdit
    End If

    conn.Close

    lInEdit = False
    lNew = False
    Call EnableEdit(False)
    Call Limpio
    Call CargarLista

End Sub

Private Sub btnEliminar_Click()
Dim conn As ADODB.Connection
Dim rs As New ADODB.Recordset
Dim n As Long

    If lstPuestos.ListIndex < 0 Then Exit Sub
    If txtId.Text = "" Then Exit Sub

    ' No se puede eliminar un puesto con usuarios asignados
    Set conn = New ADODB.Connection
    conn.ConnectionString = Connect
    conn.Open

    rs.Open " SELECT COUNT(*) AS Cant FROM pass WHERE IdPuesto = " & nIdEdit, conn, adOpenStatic, adLockReadOnly
    n = Val(rs!cant & "")
    rs.Close
    If n > 0 Then
        conn.Close
        MsgBox "No se puede eliminar: hay " & n & " usuario(s) asignado(s) a este puesto.", vbCritical, "ATENCION"
        Exit Sub
    End If

    If MsgBox("Elimina el puesto '" & txtNombre.Text & "'?", vbYesNo + vbQuestion, "ATENCION") = vbYes Then
        conn.Execute " DELETE FROM PuestosVentaXComprobantes WHERE IdPuesto = " & nIdEdit
        conn.Execute " DELETE FROM PuestosVenta WHERE IdPuesto = " & nIdEdit
    End If

    conn.Close

    Call Limpio
    Call CargarLista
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


