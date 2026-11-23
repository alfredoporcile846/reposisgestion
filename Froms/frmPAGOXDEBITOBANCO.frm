VERSION 5.00
Begin VB.Form frmPAGOXDEBITOBANCO 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "   "
   ClientHeight    =   1290
   ClientLeft      =   3075
   ClientTop       =   4350
   ClientWidth     =   7170
   ControlBox      =   0   'False
   Icon            =   "frmPAGOXDEBITOBANCO.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1290
   ScaleWidth      =   7170
   Begin VB.CommandButton btnbusqquitarmedico 
      Height          =   285
      Left            =   6600
      Picture         =   "frmPAGOXDEBITOBANCO.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   360
      Width           =   375
   End
   Begin VB.CommandButton btnbusqaddmedico 
      Caption         =   "...."
      Height          =   285
      Left            =   6240
      TabIndex        =   3
      Top             =   360
      Width           =   375
   End
   Begin VB.CommandButton Command1 
      Cancel          =   -1  'True
      Caption         =   "Command1"
      Height          =   495
      Left            =   4680
      TabIndex        =   2
      Top             =   3360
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
      Left            =   4680
      TabIndex        =   0
      Text            =   "0.00"
      Top             =   720
      Width           =   2295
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
      Left            =   2280
      TabIndex        =   8
      Top             =   2040
      Visible         =   0   'False
      Width           =   855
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
      Left            =   1320
      TabIndex        =   7
      Top             =   2040
      Visible         =   0   'False
      Width           =   855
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
      Left            =   120
      TabIndex        =   6
      Top             =   120
      Width           =   1620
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
      Left            =   120
      TabIndex        =   5
      Top             =   360
      Width           =   6135
   End
   Begin VB.Label Label1 
      Caption         =   "Ingrese importe a pagar por debito(Banco) "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   1
      Top             =   720
      Width           =   4575
   End
End
Attribute VB_Name = "frmPAGOXDEBITOBANCO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnbusqaddmedico_Click()


frmBUS_BCOCUENTA.lbldestino.Caption = "ADDBCO_OP"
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

Private Sub txtvalortasa_GotFocus()


txtvalortasa.SelStart = 0
txtvalortasa.SelLength = Len(txtvalortasa.Text)


End Sub

Private Sub txtvalortasa_KeyPress(KeyAscii As Integer)

If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then

ElseIf KeyAscii = 13 Then
    KeyAscii = 0
    
    If IsNumeric(Me.txtvalortasa.Text) = False Then
        MsgBox "Error de dato no valido"
        Exit Sub
    End If

    
    If Len(Trim$(lbldetallebancocuenta.Caption)) = 0 Then
        MsgBox "Debe seleccionar Banco y nro de cuenta ", vbInformation, "Atencion"
        Exit Sub
    End If
    
    
    
    'Me.btnconfirmar.SetFocus
    
    'If OPIMPRIMIR = "TASAFAC" Then
    '    FormFac.Lblvalortasaiibb.Caption = CDbl(Me.txtvalortasa.Text)
    'ElseIf OPIMPRIMIR = "TASANC" Then
    '    FormNOTASDECREDITOS.Lblvalortasaiibb.Caption = CDbl(Me.txtvalortasa.Text)
    'End If
    
    
    'frmordpago.lblbanco.Caption = Me.txtvalortasa.Text
    
    
    'If CDbl(Me.txtvalortasa.Text) > CDbl(frmordpago.txtimporteapagar.Text) Then
    '    MsgBox "El valor no puede ser mayor a total de la  OP", vbCritical, "Atencion"
    '    Exit Sub
    
    'Else
        
       'Global Const fmtIMPORTE2 = "#######,##0.00"
 
        With frmordpago
            
            .idbanco.Caption = idbanco.Caption
            .idctabanco.Caption = idctabanco.Caption
            .lblnombbanco.Caption = Me.lbldetallebancocuenta.Caption
            .lblbanco.Caption = Format(Me.txtvalortasa.Text, fmtIMPORTE2)
    
        End With
    
    'End If
    
    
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
