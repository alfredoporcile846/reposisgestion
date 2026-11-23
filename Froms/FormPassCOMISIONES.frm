VERSION 5.00
Begin VB.Form FormPassCOMISIONES 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   1050
   ClientLeft      =   5745
   ClientTop       =   4890
   ClientWidth     =   4290
   Icon            =   "FormPassCOMISIONES.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1050
   ScaleWidth      =   4290
   Begin VB.CommandButton Command1 
      Caption         =   "&Aceptar"
      Height          =   375
      Left            =   2880
      TabIndex        =   1
      Top             =   240
      Width           =   1335
   End
   Begin VB.TextBox Text1 
      Height          =   375
      IMEMode         =   3  'DISABLE
      Left            =   120
      PasswordChar    =   "x"
      TabIndex        =   0
      Text            =   "Text1"
      Top             =   240
      Width           =   2535
   End
End
Attribute VB_Name = "FormPassCOMISIONES"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Private Sub Command1_Click()

If Me.Text1.Text = "pqs13" Then
    If OPIMPRIMIR = "ABMVENDEDORES" Then
        frmABMVENDEDORES.Show vbModal
        Unload Me
    ElseIf OPIMPRIMIR = "VENDXCLIENTESXCOMI" Then
        frmCOMISIONES.Show vbModal
        Unload Me
    End If
End If





End Sub

'Dim conn As New ADODB.Connection
'Const Allprovincias = " SELECT Provincias.Id, Provincias.Codigo, Provincias.Descripcion From Provincias ORDER BY Provincias.Descripcion "
'Dim rsprovincias As New ADODB.Recordset
'Dim lNew As Boolean
'Dim lFirstActivate As Boolean
'Dim vcodigo As Integer
'Dim rutaimg As String
'Dim lInEdit As Boolean






Private Sub Form_Load()


CenterWin Me




    Call PieDeFormulario(Me)
End Sub
