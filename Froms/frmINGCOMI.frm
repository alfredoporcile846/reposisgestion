VERSION 5.00
Begin VB.Form frmINGCOMI 
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   615
   ClientLeft      =   10320
   ClientTop       =   3900
   ClientWidth     =   2295
   LinkTopic       =   "Form1"
   ScaleHeight     =   615
   ScaleWidth      =   2295
   ShowInTaskbar   =   0   'False
   Begin VB.TextBox txtingcomi 
      Alignment       =   1  'Right Justify
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   840
      TabIndex        =   0
      Text            =   "0"
      Top             =   120
      Width           =   1335
   End
End
Attribute VB_Name = "frmINGCOMI"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()

Call CenterWin(Me)


    Call PieDeFormulario(Me)
End Sub

Private Sub txtingcomi_GotFocus()
    txtingcomi.SelStart = 0
    txtingcomi.SelLength = Len(txtingcomi.Text)
End Sub

Private Sub txtingcomi_KeyPress(KeyAscii As Integer)

    'If KeyAscii = vbKeyEscape Then
    '    KeyAscii = 0
    '    Unload Me
    'End If
    
    If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then
    
    Else
        If KeyAscii = 27 Then
            KeyAscii = 0
            Unload Me
        ElseIf KeyAscii = 13 Then
            KeyAscii = 0
            With frmCOMISIONES.MSFlexGrid1
                .TextMatrix(.RowSel, 3) = Me.txtingcomi.Text
            End With
            Unload Me
        End If
        
        KeyAscii = 0
    End If


End Sub
