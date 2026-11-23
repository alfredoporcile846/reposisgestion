VERSION 5.00
Begin VB.Form FormIngReten 
   Appearance      =   0  'Flat
   BackColor       =   &H00808080&
   BorderStyle     =   0  'None
   Caption         =   "Ingreso de Retenciones"
   ClientHeight    =   3150
   ClientLeft      =   3975
   ClientTop       =   3510
   ClientWidth     =   4875
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   8.25
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   ForeColor       =   &H80000008&
   LinkTopic       =   "Form1"
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   3150
   ScaleWidth      =   4875
   ShowInTaskbar   =   0   'False
   Begin VB.TextBox TextSUSS 
      Height          =   285
      Left            =   3000
      TabIndex        =   3
      Top             =   1680
      Width           =   1575
   End
   Begin VB.CommandButton btnCancelar 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Cancel          =   -1  'True
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   3360
      TabIndex        =   8
      Top             =   2520
      Width           =   1215
   End
   Begin VB.CommandButton btnAceptar 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Aceptar"
      Height          =   375
      Left            =   2040
      TabIndex        =   7
      Top             =   2520
      Width           =   1215
   End
   Begin VB.TextBox TextGanan 
      Height          =   285
      Left            =   3000
      TabIndex        =   2
      Top             =   1200
      Width           =   1575
   End
   Begin VB.TextBox TextRetIBr 
      Height          =   285
      Left            =   3000
      TabIndex        =   1
      Top             =   720
      Width           =   1575
   End
   Begin VB.TextBox TextRetIva 
      Height          =   285
      Left            =   3000
      TabIndex        =   0
      Top             =   240
      Width           =   1575
   End
   Begin VB.Label Label7 
      Appearance      =   0  'Flat
      Caption         =   "Retenciones de SUSS:"
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   240
      TabIndex        =   9
      Top             =   1680
      Width           =   2415
   End
   Begin VB.Label Label4 
      Appearance      =   0  'Flat
      Caption         =   "Retenciones de Ganancias:"
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   240
      TabIndex        =   6
      Top             =   1200
      Width           =   2415
   End
   Begin VB.Label Label2 
      Appearance      =   0  'Flat
      Caption         =   "Retenciones de Ing. Brutos:"
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   240
      TabIndex        =   5
      Top             =   720
      Width           =   2415
   End
   Begin VB.Label Label1 
      Appearance      =   0  'Flat
      Caption         =   "Retenciones de I.V.A.:"
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   240
      TabIndex        =   4
      Top             =   240
      Width           =   2055
   End
End
Attribute VB_Name = "FormIngReten"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub btnAceptar_Click()
    Dim D1 As Double
    D1 = CDbl(TextRetIva.Text) + CDbl(TextRetIBr.Text) + CDbl(TextGanan.Text) + CDbl(TextSUSS.Text)
    If D1 > CDbl(FormRECIBOS.lblTotal.Caption) Then
        MsgBox "Las retenciones ingresadas superan el valor del comprobante", vbInformation, "Aviso"
        Exit Sub
    End If
    
    FormRECIBOS.lbliva.Caption = Format(TextRetIva.Text, fmtIMPORTE2)
    FormRECIBOS.lblgan.Caption = Format(TextGanan.Text, fmtIMPORTE2)
    FormRECIBOS.lbliibb.Caption = Format(TextRetIBr.Text, fmtIMPORTE2)
    FormRECIBOS.lblsuss.Caption = Format(TextSUSS.Text, fmtIMPORTE2)
    
    
    FormRECIBOS.SumarTotales
    Unload Me
End Sub

Private Sub btnCancelar_Click()
    Unload Me
End Sub

Private Sub Form_Load()
Call CenterWin(Me)

TextRetIBr.Text = 0
TextGanan.Text = 0
TextRetIva.Text = 0
TextSUSS.Text = 0

TextRetIva.SelStart = 0
TextRetIva.SelLength = Len(TextRetIva.Text)
TextGanan.SelStart = 0
TextGanan.SelLength = Len(TextGanan.Text)
TextRetIBr.SelStart = 0
TextRetIBr.SelLength = Len(TextRetIBr.Text)
TextSUSS.SelStart = 0
TextSUSS.SelLength = Len(TextSUSS.Text)
    Call PieDeFormulario(Me)
End Sub

Private Sub TextGanan_KeyPress(KeyAscii As Integer)
    If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then
        ElseIf KeyAscii = 13 Then
            TextSUSS.SetFocus
        Else
            KeyAscii = 0
    End If
End Sub

Private Sub TextRetIBr_KeyPress(KeyAscii As Integer)
    If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then
        
    ElseIf KeyAscii = 13 Then
        TextGanan.SetFocus
    Else
        KeyAscii = 0
    End If
End Sub

Private Sub TextRetIva_KeyPress(KeyAscii As Integer)
    If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then
        
    ElseIf KeyAscii = 13 Then
        TextRetIBr.SetFocus
    Else
        KeyAscii = 0
    End If
End Sub

Private Sub TextSUSS_KeyPress(KeyAscii As Integer)
    If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then
            
    ElseIf KeyAscii = 13 Then
        btnaceptar.SetFocus
    Else
        KeyAscii = 0
    End If
End Sub
