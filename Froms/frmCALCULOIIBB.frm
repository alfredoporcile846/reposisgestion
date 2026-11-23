VERSION 5.00
Begin VB.Form frmCALCULOIIBB 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Calculo de IIBB"
   ClientHeight    =   1860
   ClientLeft      =   1470
   ClientTop       =   3570
   ClientWidth     =   3975
   Icon            =   "frmCALCULOIIBB.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1860
   ScaleWidth      =   3975
   Begin VB.CommandButton Command1 
      Cancel          =   -1  'True
      Caption         =   "Command1"
      Height          =   375
      Left            =   6840
      TabIndex        =   7
      Top             =   1320
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      Height          =   1335
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   3975
      Begin VB.TextBox txtnetosiibb 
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
         Left            =   1800
         TabIndex        =   3
         Text            =   "0"
         Top             =   360
         Width           =   1695
      End
      Begin VB.TextBox txtcoeficienteiibb 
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
         Left            =   1800
         TabIndex        =   2
         Text            =   "0"
         Top             =   720
         Width           =   1695
      End
      Begin VB.Label Label16 
         BackStyle       =   0  'Transparent
         Caption         =   "Coeficiente"
         BeginProperty Font 
            Name            =   "Comic Sans MS"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   240
         TabIndex        =   5
         Top             =   720
         Width           =   1455
      End
      Begin VB.Label Label25 
         BackStyle       =   0  'Transparent
         Caption         =   "Netos "
         BeginProperty Font 
            Name            =   "Comic Sans MS"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   240
         TabIndex        =   4
         Top             =   360
         Width           =   855
      End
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
      Height          =   480
      Left            =   2330
      Picture         =   "frmCALCULOIIBB.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   1320
      Width           =   1650
   End
   Begin VB.Label lblIDProvx 
      Caption         =   "0"
      Height          =   255
      Left            =   360
      TabIndex        =   6
      Top             =   2280
      Width           =   1095
   End
End
Attribute VB_Name = "frmCALCULOIIBB"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Fila As Integer
Dim saldo As Double
Const Iva = 21
Dim siva  As String
Const fmtNro = "######0.00"

Dim conn As New ADODB.Connection



Private Sub Btnconfirmar_Click()


Call Ingresocalculo
Me.Visible = False


End Sub


Private Sub Command1_Click()
Unload Me
End Sub

Private Sub Form_Activate()

Call CenterWin(Me)
Call iibbcalculo
Call Llenotasaiibb


End Sub

Private Sub Form_Load()





If Principal.lblflato.BorderStyle = 0 Then
    Me.BackColor = &H8000000F
    conn.ConnectionString = Connect
Else
    Me.BackColor = &H80&
    conn.ConnectionString = ConnectPRUEBA
End If
conn.Open




siva = "1." & Iva








    Call PieDeFormulario(Me)
End Sub

Private Sub Form_Unload(Cancel As Integer)


    On Error Resume Next
    conn.Close




End Sub

Private Sub txtcoeficienteiibb_GotFocus()

    txtcoeficienteiibb.SelStart = 0
    txtcoeficienteiibb.SelLength = Len(txtcoeficienteiibb.Text)


End Sub

Private Sub txtcoeficienteiibb_KeyPress(KeyAscii As Integer)

If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then

ElseIf KeyAscii = 13 Then
    KeyAscii = 0
    Me.btnconfirmar.SetFocus

Else
    KeyAscii = 0
End If


End Sub

Private Sub txtnetosiibb_GotFocus()

    txtnetosiibb.SelStart = 0
    txtnetosiibb.SelLength = Len(txtnetosiibb.Text)


End Sub

Private Sub txtnetosiibb_KeyPress(KeyAscii As Integer)


If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then

ElseIf KeyAscii = 13 Then
    KeyAscii = 0
    Me.txtcoeficienteiibb.SetFocus
Else
    KeyAscii = 0
End If


End Sub





Private Function iibbcalculo()


If CDbl(Me.txtnetosiibb.Text) = 0 Then

'    With frmordpago.gridrecibo
'        Fila = 0
'        saldo = 0
'        For Fila = 1 To .Rows - 1
'            If IsNumeric(.TextMatrix(Fila, 7)) Then
'                If CDbl(.TextMatrix(Fila, 7)) > 0 Then
'                    saldo = saldo + CDbl(.TextMatrix(Fila, 5))
'                End If
'            End If
'        Next Fila
'    End With
'    Me.txtnetosiibb.Text = saldo / CDbl(siva)
'    Const fmtNro = "######0.00"
'    Me.txtnetosiibb.Text = (CDbl(frmordpago.lblTotal.Caption) / CDbl(siva))
    
    
    Me.txtnetosiibb.Text = CDbl(frmordpago.lblsumanetosIIBB.Caption)
    Me.txtnetosiibb.Text = Format(txtnetosiibb.Text, fmtNro)
    
    
End If




End Function




Private Function Ingresocalculo()

Dim tasaret As Double

tasaret = (txtcoeficienteiibb.Text / 100)

With frmordpago
    .lbliibb.Caption = (CDbl(Me.txtnetosiibb.Text) * tasaret)
    .lbliibb.Caption = Format(.lbliibb.Caption, fmtNro)
End With


End Function









Private Sub Llenotasaiibb()

Dim Rs As New ADODB.Recordset
Set Rs = New ADODB.Recordset
Dim sql As String

sql = " SELECT Proveedores.Id, Proveedores.tasaretiibb From Proveedores WHERE  Proveedores.Id  = " & Me.lblIDProvx.Caption

Rs.Open sql, conn, adLockOptimistic
If (Rs.BOF And Rs.EOF) = False Then
     Me.txtcoeficienteiibb.Text = Rs.Fields!tasaretiibb
End If
Rs.Close

Me.txtcoeficienteiibb.SetFocus

End Sub
















