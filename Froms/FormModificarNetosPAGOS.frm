VERSION 5.00
Begin VB.Form FormModificarNetosPAGOS 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cambiar Neto de comprobante"
   ClientHeight    =   735
   ClientLeft      =   4875
   ClientTop       =   5160
   ClientWidth     =   7275
   Icon            =   "FormModificarNetosPAGOS.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   735
   ScaleWidth      =   7275
   Begin VB.CommandButton Command1 
      Cancel          =   -1  'True
      Caption         =   "Command1"
      Height          =   375
      Left            =   10800
      TabIndex        =   1
      Top             =   240
      Width           =   855
   End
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
      Left            =   3720
      TabIndex        =   0
      Text            =   "0"
      Top             =   120
      Width           =   3135
   End
End
Attribute VB_Name = "FormModificarNetosPAGOS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private Sub Command1_Click()

Unload Me

End Sub

Private Sub Form_Load()

Call CenterWin(Me)


    Call PieDeFormulario(Me)
End Sub

Private Sub txtingcomi_GotFocus()
    txtingcomi.SelStart = 0
    txtingcomi.SelLength = Len(txtingcomi.Text)
End Sub

Private Sub txtingcomi_KeyPress(KeyAscii As Integer)
    
    'Global Const fmtIMPORTE2 = "#######,##0.00"

    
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
            'With frmCOMISIONES.MSFlexGrid1
            '    .TextMatrix(.RowSel, 3) = Me.txtingcomi.Text
            'End With
            
            With frmordpago.Listcompbte
                 .ListItems(frmordpago.Listcompbte.SelectedItem.Index).SubItems(8) = Format(txtingcomi.Text, fmtIMPORTE2)
            End With
            
            Unload Me
        End If
        
        KeyAscii = 0
    End If


End Sub

