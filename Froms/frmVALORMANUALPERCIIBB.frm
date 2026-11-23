VERSION 5.00
Begin VB.Form frmVALORMANUALPERCIIBB 
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   570
   ClientLeft      =   4200
   ClientTop       =   4155
   ClientWidth     =   5550
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   ScaleHeight     =   570
   ScaleWidth      =   5550
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton Command1 
      Cancel          =   -1  'True
      Caption         =   "Command1"
      Height          =   375
      Left            =   7920
      TabIndex        =   2
      Top             =   960
      Width           =   1095
   End
   Begin VB.TextBox txtvalortasa 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   3840
      TabIndex        =   0
      Text            =   "0.00"
      Top             =   120
      Width           =   1335
   End
   Begin VB.Label lblxcliente 
      Caption         =   "0"
      Height          =   375
      Left            =   480
      TabIndex        =   3
      Top             =   1680
      Width           =   1095
   End
   Begin VB.Label Label1 
      Caption         =   "Ingrese Tasa de Percepción de IIBB "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   3495
   End
End
Attribute VB_Name = "frmVALORMANUALPERCIIBB"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim conn As New ADODB.Connection




Private Sub Command1_Click()
Unload Me
End Sub

Private Sub Form_Activate()

Call LlenoBancos


End Sub

Private Sub Form_Load()




If Principal.lblFlato.BorderStyle = 0 Then
    Me.BackColor = &H8000000F
    conn.ConnectionString = Connect
Else
    Me.BackColor = &H80&
    conn.ConnectionString = ConnectPRUEBA
End If
conn.Open







Call CenterWin(Me)




    Call PieDeFormulario(Me)
End Sub

Private Sub Form_Unload(Cancel As Integer)

    On Error Resume Next
    conn.Close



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
    
    If OPIMPRIMIR = "TASAFAC" Then
        FormFac.Lblvalortasaiibb.Caption = CDbl(Me.txtvalortasa.Text)
    ElseIf OPIMPRIMIR = "TASANC" Then
        FormNOTASDECREDITOS.Lblvalortasaiibb.Caption = CDbl(Me.txtvalortasa.Text)
    
    
    ElseIf OPIMPRIMIR = "TASAND" Then
        FormNOTASDEDEBITO.Lblvalortasaiibb.Caption = CDbl(Me.txtvalortasa.Text)
        
    End If
    
    
    
    
    Unload Me
Else
    KeyAscii = 0
End If




End Sub







Private Sub LlenoBancos()

Dim Rs As New ADODB.Recordset
Set Rs = New ADODB.Recordset
Dim sql As String


sql = " SELECT Clientes.id, Clientes.TASAPERCEPCION From clientes WHERE  Clientes.id = " & Me.lblxcliente.Caption

Rs.Open sql, conn, adLockOptimistic
If (Rs.BOF And Rs.EOF) = False Then
    Me.txtvalortasa.Text = Rs.Fields!TASAPERCEPCION
End If
Rs.Close

Me.txtvalortasa.SetFocus

End Sub





