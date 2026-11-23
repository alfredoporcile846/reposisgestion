VERSION 5.00
Begin VB.Form FormOTROSDATOSFACTREMITO 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Otros datos"
   ClientHeight    =   3285
   ClientLeft      =   3495
   ClientTop       =   3645
   ClientWidth     =   7020
   Icon            =   "FormOTROSDATOSFACTREMITO.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3285
   ScaleWidth      =   7020
   Begin VB.TextBox txtobservaciones3 
      BackColor       =   &H00C0FFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   240
      TabIndex        =   11
      Top             =   1800
      Width           =   6495
   End
   Begin VB.CommandButton btnconfirmar 
      Caption         =   "&Confirmar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   600
      Left            =   5685
      Picture         =   "FormOTROSDATOSFACTREMITO.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   2400
      Width           =   1290
   End
   Begin VB.Frame Frame1 
      Height          =   2295
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   6975
      Begin VB.TextBox txtobservaciones2 
         BackColor       =   &H00C0FFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   240
         TabIndex        =   10
         Top             =   1440
         Width           =   6495
      End
      Begin VB.TextBox txtobservaciones 
         BackColor       =   &H00C0FFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   240
         TabIndex        =   7
         Top             =   1080
         Width           =   6495
      End
      Begin VB.TextBox txtvalorseguro 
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
         Height          =   315
         Left            =   3840
         TabIndex        =   5
         Text            =   "0"
         Top             =   360
         Width           =   975
      End
      Begin VB.TextBox txtkilos 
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
         Height          =   315
         Left            =   240
         TabIndex        =   0
         Text            =   "0"
         Top             =   360
         Width           =   1095
      End
      Begin VB.TextBox TextBultos 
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
         Height          =   315
         Left            =   1920
         TabIndex        =   2
         Text            =   "0"
         Top             =   360
         Width           =   1095
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Observaciones para Remito"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   240
         TabIndex        =   8
         Top             =   840
         Width           =   3375
      End
      Begin VB.Label Label36 
         BackStyle       =   0  'Transparent
         Caption         =   "Val. Seguro"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   4920
         TabIndex        =   6
         Top             =   480
         Width           =   1575
      End
      Begin VB.Label Label25 
         BackStyle       =   0  'Transparent
         Caption         =   "KG."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1440
         TabIndex        =   4
         Top             =   480
         Width           =   375
      End
      Begin VB.Label Label16 
         BackStyle       =   0  'Transparent
         Caption         =   "Btos.:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   3120
         TabIndex        =   3
         Top             =   480
         Width           =   495
      End
   End
End
Attribute VB_Name = "FormOTROSDATOSFACTREMITO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False





Private Sub btnconfirmar_Click()

Me.Visible = False



End Sub

Private Sub Form_Load()

Call CenterWin(Me)


    Call PieDeFormulario(Me)
End Sub

Private Sub TextBultos_GotFocus()

TextBultos.SelStart = 0
TextBultos.SelLength = Len(TextBultos.Text)


End Sub

Private Sub TextBultos_KeyPress(KeyAscii As Integer)

If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then


ElseIf KeyAscii = 13 Then
    KeyAscii = 0
    Me.txtvalorseguro.SetFocus


Else
    KeyAscii = 0
End If


End Sub

    'If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then
    
    'ElseIf KeyAscii = 13 Then
    '    KeyAscii = 0
    '    Me.Btnconfirmar.SetFocus
    'Else
    '    KeyAscii = 0
    'End If



Private Sub txtkilos_Change()

End Sub

Private Sub txtkilos_GotFocus()

    txtkilos.SelStart = 0
    txtkilos.SelLength = Len(txtkilos.Text)



End Sub

Private Sub txtkilos_KeyPress(KeyAscii As Integer)

If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then

ElseIf KeyAscii = 13 Then
    KeyAscii = 0
    Me.TextBultos.SetFocus
Else
    KeyAscii = 0
End If

End Sub

Private Sub txtobservaciones_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
    KeyAscii = 0
    Me.txtobservaciones2.SetFocus
End If



End Sub

Private Sub txtobservaciones2_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
    KeyAscii = 0
    Me.txtobservaciones3.SetFocus
End If


End Sub

Private Sub txtvalorseguro_GotFocus()


    txtvalorseguro.SelStart = 0
    txtvalorseguro.SelLength = Len(txtvalorseguro.Text)



End Sub

Private Sub txtvalorseguro_KeyPress(KeyAscii As Integer)
If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then

ElseIf KeyAscii = 13 Then
    KeyAscii = 0
    Me.txtobservaciones.SetFocus
Else
    KeyAscii = 0
End If


End Sub
