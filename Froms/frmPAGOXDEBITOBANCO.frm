VERSION 5.00
Begin VB.Form frmPAGOXDEBITOBANCO 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "   "
   ClientHeight    =   3660
   ClientLeft      =   3075
   ClientTop       =   4350
   ClientWidth     =   7170
   ControlBox      =   0   'False
   Icon            =   "frmPAGOXDEBITOBANCO.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3660
   ScaleWidth      =   7170
   Begin VB.CheckBox chkDebitoGasto
      Height          =   300
      Left            =   120
      TabIndex        =   9
      Top             =   1200
      Width           =   4300
      Caption         =   "Débito por comprobantes de gasto bancario"
   End
   Begin VB.Label lblFechaDebito
      Height          =   255
      Left            =   120
      TabIndex        =   10
      Top             =   1600
      Width           =   1550
      Caption         =   "Fecha del débito"
   End
   Begin VB.TextBox txtFechaDebito
      Height          =   285
      Left            =   120
      TabIndex        =   11
      Top             =   1890
      Width           =   1450
   End
   Begin VB.Label lblReferencia
      Height          =   255
      Left            =   1700
      TabIndex        =   12
      Top             =   1600
      Width           =   2450
      Caption         =   "Referencia bancaria"
   End
   Begin VB.TextBox txtReferencia
      Height          =   285
      Left            =   1700
      TabIndex        =   13
      Top             =   1890
      Width           =   2550
      MaxLength       =   100
   End
   Begin VB.Label lblObservacion
      Height          =   255
      Left            =   120
      TabIndex        =   14
      Top             =   2300
      Width           =   2250
      Caption         =   "Observaciones"
   End
   Begin VB.TextBox txtObservacion
      Height          =   285
      Left            =   120
      TabIndex        =   15
      Top             =   2580
      Width           =   6840
      MaxLength       =   250
   End
   Begin VB.CommandButton btnAceptar
      Height          =   375
      Left            =   5840
      TabIndex        =   16
      Top             =   3110
      Width           =   1120
      Caption         =   "Aceptar"
      Default         =   -1
   End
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
      Caption         =   "Cancelar"
      Height          =   495
      Left            =   4680
      TabIndex        =   2
      Top             =   3060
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
    txtFechaDebito.Text = Format$(Date, "dd/mm/yyyy")
    chkDebitoGasto_Click


Call CenterWin(Me)


    Call PieDeFormulario(Me)
End Sub

Private Sub txtvalortasa_GotFocus()


txtvalortasa.SelStart = 0
txtvalortasa.SelLength = Len(txtvalortasa.Text)


End Sub

Private Sub txtvalortasa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        btnAceptar_Click
    End If
End Sub

Private Sub chkDebitoGasto_Click()
    Dim habilitado As Boolean
    habilitado = (chkDebitoGasto.Value = vbChecked)
    txtFechaDebito.Enabled = habilitado
    txtReferencia.Enabled = habilitado
    txtObservacion.Enabled = habilitado
End Sub

Private Sub btnAceptar_Click()
    Dim importe As Currency, fecha As Date
    On Error GoTo ErrorDato
    importe = CCur(txtvalortasa.Text)
    If importe <= 0 Then Err.Raise 5, , "El importe debe ser positivo."
    If CLng(idbanco.Caption) <= 0 Or CLng(idctabanco.Caption) <= 0 Then
        Err.Raise 5, , "Seleccione banco y cuenta."
    End If
    If chkDebitoGasto.Value = vbChecked Then
        fecha = DateValue(txtFechaDebito.Text)
        If fecha > Date Then Err.Raise 5, , "La fecha del débito no puede ser futura."
    End If
    With frmordpago
        .ConfigurarDebitoGasto (chkDebitoGasto.Value = vbChecked), fecha, _
            Trim$(txtReferencia.Text), Trim$(txtObservacion.Text)
        .idbanco.Caption = idbanco.Caption
        .idctabanco.Caption = idctabanco.Caption
        .lblnombbanco.Caption = lbldetallebancocuenta.Caption
        .lblbanco.Caption = Format$(importe, fmtIMPORTE2)
    End With
    Unload Me
    Exit Sub
ErrorDato:
    MsgBox Err.Description, vbExclamation, "Pago bancario"
End Sub

Private Sub txtvalortasa_LostFocus()

If IsNumeric(Me.txtvalortasa.Text) = False Then
    MsgBox "Error de dato no valido"
    Exit Sub

End If


End Sub
