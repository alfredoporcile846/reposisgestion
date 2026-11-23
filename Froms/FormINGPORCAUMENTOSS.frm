VERSION 5.00
Begin VB.Form FormINGPORCAUMENTOSS 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "% de aumentos"
   ClientHeight    =   825
   ClientLeft      =   4065
   ClientTop       =   5730
   ClientWidth     =   5655
   Icon            =   "FormINGPORCAUMENTOSS.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   825
   ScaleWidth      =   5655
   Begin VB.CommandButton Btncancelar 
      Cancel          =   -1  'True
      Caption         =   "&Cancelar"
      Height          =   495
      Left            =   4320
      TabIndex        =   3
      Top             =   120
      Width           =   1215
   End
   Begin VB.CommandButton Btnaceptar 
      Caption         =   "&Aceptar"
      Height          =   495
      Left            =   3120
      TabIndex        =   2
      Top             =   120
      Width           =   1215
   End
   Begin VB.TextBox txtporcentaje 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00C0FFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   120
      TabIndex        =   0
      Text            =   "0.00"
      Top             =   240
      Width           =   1935
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "%"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   2040
      TabIndex        =   1
      Top             =   240
      Width           =   240
   End
End
Attribute VB_Name = "FormINGPORCAUMENTOSS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Btnaceptar_Click()




If IsNumeric(Me.txtporcentaje.Text) Then
    Call frmListadoProdXprovee.aumentossx(CDbl(Me.txtporcentaje))
    Unload Me
Else
    MsgBox "Error de tipo de dato", vbCritical, "ATENCION"
    Exit Sub
End If





End Sub

Private Sub Btncancelar_Click()
Unload Me
End Sub

Private Sub Form_Load()

Call CenterWin(Me)


    Call PieDeFormulario(Me)
End Sub

Private Sub txtporcentaje_GotFocus()


    txtporcentaje.SelStart = 0
    txtporcentaje.SelLength = Len(txtporcentaje.Text)


End Sub

Private Sub txtporcentaje_KeyPress(KeyAscii As Integer)


    If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then
    
    ElseIf KeyAscii = 13 Then
        KeyAscii = 0
        Me.Btnaceptar.SetFocus
    Else
        KeyAscii = 0
    End If



End Sub
