VERSION 5.00
Begin VB.Form FormOTROSDATOSRECIBOS 
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   1110
   ClientLeft      =   4695
   ClientTop       =   5085
   ClientWidth     =   6315
   LinkTopic       =   "Form1"
   ScaleHeight     =   1110
   ScaleWidth      =   6315
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton Command1 
      Caption         =   "&Aceptar"
      Height          =   375
      Left            =   5160
      TabIndex        =   1
      Top             =   0
      Width           =   1095
   End
   Begin VB.TextBox txtobrecibos 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   5055
   End
End
Attribute VB_Name = "FormOTROSDATOSRECIBOS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()

Me.Visible = False


End Sub

Private Sub Form_Load()

Call CenterWin(Me)


    Call PieDeFormulario(Me)
End Sub
