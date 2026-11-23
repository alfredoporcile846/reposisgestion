VERSION 5.00
Begin VB.Form frmINGACREDITAbaco 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    "
   ClientHeight    =   1140
   ClientLeft      =   3405
   ClientTop       =   3705
   ClientWidth     =   8490
   Icon            =   "frmINGACREDITAbaco.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1140
   ScaleWidth      =   8490
   Begin VB.CommandButton btnbusqaddmedico 
      Caption         =   "...."
      Height          =   285
      Left            =   7680
      TabIndex        =   4
      Top             =   120
      Width           =   375
   End
   Begin VB.CommandButton btnbusqquitarmedico 
      Height          =   285
      Left            =   8040
      Picture         =   "frmINGACREDITAbaco.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   120
      Width           =   375
   End
   Begin VB.CommandButton Command1 
      Cancel          =   -1  'True
      Caption         =   "Command1"
      Height          =   495
      Left            =   7440
      TabIndex        =   2
      Top             =   4080
      Width           =   1215
   End
   Begin VB.TextBox txtvalortasa 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00C0FFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   6120
      TabIndex        =   0
      Text            =   "0.00"
      Top             =   600
      Width           =   2295
   End
   Begin VB.Label idbanco 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   840
      TabIndex        =   8
      Top             =   2160
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Label idctabanco 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   1800
      TabIndex        =   7
      Top             =   2160
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Label lbldetallebancocuenta 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   2160
      TabIndex        =   6
      Top             =   120
      Width           =   5535
   End
   Begin VB.Label Label16 
      AutoSize        =   -1  'True
      Caption         =   "Banco - cuenta:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   240
      TabIndex        =   5
      Top             =   120
      Width           =   1620
   End
   Begin VB.Label Label1 
      Caption         =   "Ingrese importe de pago acreditado en Banco"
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
      Left            =   240
      TabIndex        =   1
      Top             =   600
      Width           =   5895
   End
End
Attribute VB_Name = "frmINGACREDITAbaco"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False



Private Sub btnbusqaddmedico_Click()


frmBUS_BCOCUENTA.lbldestino.Caption = "ADDBCO_RC"
frmBUS_BCOCUENTA.Show vbModal
txtvalortasa.SetFocus





End Sub

Private Sub btnbusqquitarmedico_Click()

lbldetallebancocuenta.Caption = ""
idbanco.Caption = 0
Me.idctabanco.Caption = 0




End Sub

Private Sub Command1_Click()

Unload Me

End Sub

Private Sub Form_Load()


Call CenterWin(Me)


    Call PieDeFormulario(Me)
End Sub

Private Sub Label2_Click()

End Sub

Private Sub txtvalortasa_GotFocus()


txtvalortasa.SelStart = 0
txtvalortasa.SelLength = Len(txtvalortasa.Text)


End Sub

Private Sub txtvalortasa_KeyPress(KeyAscii As Integer)



If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then

ElseIf KeyAscii = 13 Then
    KeyAscii = 0
    'Me.btnconfirmar.SetFocus
    
    'If OPIMPRIMIR = "TASAFAC" Then
    '    FormFac.Lblvalortasaiibb.Caption = CDbl(Me.txtvalortasa.Text)
    'ElseIf OPIMPRIMIR = "TASANC" Then
    '    FormNOTASDECREDITOS.Lblvalortasaiibb.Caption = CDbl(Me.txtvalortasa.Text)
    'End If
    
    
    If IsNumeric(Me.txtvalortasa.Text) = False Then
        MsgBox "Error de dato no valido"
        Exit Sub
    End If

    
    
    
    If CDbl(Me.txtvalortasa.Text) > CDbl(FormRECIBOS.textacobrar) Then
        MsgBox "El valor no puede ser mayor a total del Recibo", vbCritical, "Atencion"
        Exit Sub
    
    Else
        
       'Global Const fmtIMPORTE2 = "#######,##0.00"
 
        
        FormRECIBOS.idbanco.Caption = idbanco.Caption
        FormRECIBOS.idctabanco.Caption = idctabanco.Caption
        FormRECIBOS.lblnombbanco.Caption = Me.lbldetallebancocuenta.Caption
        FormRECIBOS.EtiBanco.Caption = Format(Me.txtvalortasa.Text, fmtIMPORTE2)
    
    End If
    
    
    
    
    Unload Me
Else
    KeyAscii = 0
End If






End Sub

Private Sub txtvalortasa_LostFocus()

If IsNumeric(Me.txtvalortasa.Text) = False Then
    MsgBox "Error de dato no valido"
    Exit Sub

End If

End Sub
