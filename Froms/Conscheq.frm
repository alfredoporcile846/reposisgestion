VERSION 5.00
Begin VB.Form frmconsultacheques 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Consulta de Cheques"
   ClientHeight    =   4830
   ClientLeft      =   4500
   ClientTop       =   3225
   ClientWidth     =   7140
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
   Icon            =   "Conscheq.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   4830
   ScaleWidth      =   7140
   Begin VB.TextBox txtNroInterno 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   3000
      TabIndex        =   22
      Top             =   360
      Width           =   1335
   End
   Begin VB.CommandButton IconoSalida 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Cancel          =   -1  'True
      Caption         =   "Salir"
      Height          =   855
      Left            =   5880
      Picture         =   "Conscheq.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   15
      Top             =   3720
      Width           =   1215
   End
   Begin VB.TextBox TextNroCheque 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   120
      TabIndex        =   7
      Top             =   360
      Width           =   2655
   End
   Begin VB.Label Label10 
      Caption         =   "Escribir el Nro y Pulsar ENTER"
      Height          =   795
      Left            =   5880
      TabIndex        =   24
      Top             =   120
      Width           =   1080
   End
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
      Caption         =   "Nro Interno"
      Height          =   195
      Left            =   3000
      TabIndex        =   23
      Top             =   120
      Width           =   975
   End
   Begin VB.Label Label9 
      AutoSize        =   -1  'True
      Caption         =   "Fecha Diferida:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   1680
      TabIndex        =   21
      Top             =   1560
      Width           =   1080
   End
   Begin VB.Label lblfechadiferida 
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   1680
      TabIndex        =   20
      Top             =   1800
      Width           =   1455
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      X1              =   0
      X2              =   5640
      Y1              =   840
      Y2              =   840
   End
   Begin VB.Label lblDestino 
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   120
      TabIndex        =   19
      Top             =   4200
      Width           =   5415
   End
   Begin VB.Label lblFechaSalida 
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   1680
      TabIndex        =   18
      Top             =   3600
      Width           =   1455
   End
   Begin VB.Label Label18 
      Caption         =   "Destino"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   120
      TabIndex        =   17
      Top             =   3960
      Width           =   735
   End
   Begin VB.Label Label17 
      Caption         =   "Fecha de salida:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   1680
      TabIndex        =   16
      Top             =   3360
      Width           =   2295
   End
   Begin VB.Label EtiImporte 
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   120
      TabIndex        =   14
      Top             =   3600
      Width           =   1455
   End
   Begin VB.Label EtiBanco 
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   120
      TabIndex        =   13
      Top             =   3000
      Width           =   5415
   End
   Begin VB.Label EtiCli 
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   120
      TabIndex        =   12
      Top             =   2400
      Width           =   5415
   End
   Begin VB.Label EtiFechaReci 
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   120
      TabIndex        =   11
      Top             =   1200
      Width           =   1455
   End
   Begin VB.Label EtiNroReci 
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   2400
      TabIndex        =   10
      Top             =   1200
      Width           =   1455
   End
   Begin VB.Label EtiNroSuc 
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   1800
      TabIndex        =   9
      Top             =   1200
      Width           =   495
   End
   Begin VB.Label EtiFechaCheque 
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   120
      TabIndex        =   8
      Top             =   1800
      Width           =   1455
   End
   Begin VB.Label Label7 
      Caption         =   "Importe:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   120
      TabIndex        =   6
      Top             =   3360
      Width           =   735
   End
   Begin VB.Label Label6 
      Caption         =   "Banco:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   120
      TabIndex        =   5
      Top             =   2760
      Width           =   615
   End
   Begin VB.Label Label5 
      Caption         =   "Cliente:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   120
      TabIndex        =   4
      Top             =   2160
      Width           =   735
   End
   Begin VB.Label Label4 
      Caption         =   "Fecha Recibo:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   120
      TabIndex        =   3
      Top             =   960
      Width           =   1335
   End
   Begin VB.Label Label3 
      Caption         =   "Recibo Nº:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   1800
      TabIndex        =   2
      Top             =   960
      Width           =   975
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Fecha Cheque:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   120
      TabIndex        =   1
      Top             =   1560
      Width           =   1095
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Ingrese número de cheque:"
      Height          =   195
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   2340
   End
End
Attribute VB_Name = "frmconsultacheques"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim conn As New ADODB.Connection



Private Sub Form_Load()



If Principal.lblflato.BorderStyle = 0 Then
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

Private Sub IconoSalida_Click()
Unload Me
End Sub


Private Sub TextNroCheque_Change()

EtiFechaCheque.Caption = ""
EtiNroSuc.Caption = ""
EtiNroReci.Caption = ""
EtiFechaReci.Caption = ""
EtiCli.Caption = ""
EtiBanco.Caption = ""
EtiImporte.Caption = ""
lblFechaSalida.Caption = ""
lblDestino.Caption = ""
lblfechadiferida.Caption = ""

'txtnrointerno.Text = ""

End Sub

Private Sub TextNroCheque_KeyPress(KeyAscii As Integer)
    

If KeyAscii = 13 Then
    KeyAscii = 0
    
    txtNroInterno.Text = ""
    
    Call busqueda
End If

    
    
  
End Sub

Private Sub txtNroInterno_Change()




EtiFechaCheque.Caption = ""
EtiNroSuc.Caption = ""
EtiNroReci.Caption = ""
EtiFechaReci.Caption = ""
EtiCli.Caption = ""
EtiBanco.Caption = ""
EtiImporte.Caption = ""
lblFechaSalida.Caption = ""
lblDestino.Caption = ""
lblfechadiferida.Caption = ""

'Me.TextNroCheque.Text = ""






End Sub

Private Sub txtnrointerno_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
    KeyAscii = 0
    If IsNumeric(Me.txtNroInterno.Text) Then
        If Not CLng(txtNroInterno.Text) = 0 Then
            
            TextNroCheque.Text = ""
            
            Call busquedaNInterno
        End If
    End If
End If



If InStr("0123456789" & Chr(8), Chr(KeyAscii)) = 0 Then KeyAscii = 0



End Sub







Private Function busqueda()

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset
Dim sql As String
Dim registros As Long
registros = 0
    
sql = "select * from chequexreci where nrocheque='" & Trim(TextNroCheque.Text) & "'"
rs.Open sql, conn, adLockOptimistic
If (rs.BOF And rs.EOF) = False Then
    rs.MoveFirst
    Do While Not rs.EOF
        registros = registros + 1
        rs.MoveNext
    Loop
End If
rs.Close

If registros > 1 Then
    Dim sMsg As String
    sMsg = "Se encuentra mas de un cheque Ingresado con este Nro, Haga la consulta en Registro de cheques "
    
    'If MsgBox(sMsg, vbYesNo + vbQuestion + vbDefaultButton2, "Atención") = vbYes Then
    '    frmconsultachequesdetalle.lblnrocheque.Caption = TextNroCheque.Text
    '    frmconsultachequesdetalle.Show vbModal
    '    Exit Sub
    'End If
    
    MsgBox sMsg, vbInformation, "Atencion"
    Exit Function
    
    
End If

sql = "select * from chequexreci where nrocheque='" & Trim(TextNroCheque.Text) & "'"
rs.Open sql, conn, adLockOptimistic
If (rs.BOF And rs.EOF) = False Then
    
    txtNroInterno.Text = IIf(IsNull(rs!NroInterno), "0", rs!NroInterno)
    
    EtiFechaCheque.Caption = rs!Fecha
    EtiNroSuc.Caption = IIf(IsNull(rs!NroSuc), "0000", rs!NroSuc)
    EtiNroReci.Caption = IIf(IsNull(rs!NroReci), "00000000", rs!NroReci)
    EtiFechaReci.Caption = IIf(IsNull(rs!FechaRecibo), "00/00/0000", rs!FechaRecibo) ' rs!FechaRecibo
    Me.lblfechadiferida.Caption = IIf(IsNull(rs!FechaPagDif), "", rs!FechaPagDif)  ' rs!FechaRecibo
    EtiCli.Caption = rs!Cliente
    lblFechaSalida.Caption = IIf(IsNull(rs!FechaSalida), "", rs!FechaSalida)
    lblDestino.Caption = IIf(IsNull(rs!AQuien), "", rs!AQuien)
    If Not IsNull(rs!Banco) Then
        EtiBanco.Caption = rs!Banco
    End If
    If Not IsNull(rs!Importe) Then
        EtiImporte = Format(rs!Importe, fmtIMPORTE2)
    End If
Else
    MsgBox "No se encontró el número de cheque ingresado", 4144, "Consulta de Cheques"
End If

rs.Close



End Function




Private Function busquedaNInterno()





Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim sql As String


    
    
    sql = " SELECT  *  From ChequexReci WHERE  ChequexReci.NroInterno  = " & CLng(Me.txtNroInterno.Text)
    
    
    rs.Open sql, conn, adLockOptimistic
    
    If (rs.BOF And rs.EOF) = False Then
        
        Me.TextNroCheque.Text = IIf(IsNull(rs!NroCheque), "0", rs!NroCheque)
        EtiFechaCheque.Caption = rs!Fecha
        EtiNroSuc.Caption = IIf(IsNull(rs!NroSuc), "0000", rs!NroSuc)
        EtiNroReci.Caption = IIf(IsNull(rs!NroReci), "00000000", rs!NroReci)
        EtiFechaReci.Caption = IIf(IsNull(rs!FechaRecibo), "00/00/0000", rs!FechaRecibo) ' rs!FechaRecibo
        Me.lblfechadiferida.Caption = IIf(IsNull(rs!FechaPagDif), "", rs!FechaPagDif)  ' rs!FechaRecibo
        EtiCli.Caption = rs!Cliente
        lblFechaSalida.Caption = IIf(IsNull(rs!FechaSalida), "", rs!FechaSalida)
        lblDestino.Caption = IIf(IsNull(rs!AQuien), "", rs!AQuien)
        If Not IsNull(rs!Banco) Then
            EtiBanco.Caption = rs!Banco
        End If
        If Not IsNull(rs!Importe) Then
            EtiImporte = Format(rs!Importe, fmtIMPORTE2)
        End If
        SendKeys "{HOME}" & "+" & "{END}"
    Else
        MsgBox "No se encontró el número de cheque ingresado", 4144, "Consulta de Cheques"
    End If
    rs.Close




End Function





