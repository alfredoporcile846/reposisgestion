VERSION 5.00
Begin VB.Form frmSALDOSINICIALESCHEQUES 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Carga inicial de cheques"
   ClientHeight    =   3825
   ClientLeft      =   4680
   ClientTop       =   2775
   ClientWidth     =   6720
   Icon            =   "frmSALDOSINICIALESCHEQUES.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3825
   ScaleWidth      =   6720
   Begin VB.Frame Frame1 
      Height          =   2295
      Left            =   240
      TabIndex        =   7
      Top             =   720
      Width           =   6375
      Begin VB.TextBox txtsaldo 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   240
         TabIndex        =   16
         Text            =   "0"
         Top             =   1680
         Width           =   2055
      End
      Begin VB.TextBox txtbanco 
         Height          =   315
         Left            =   2640
         TabIndex        =   14
         Text            =   "Text1"
         Top             =   1080
         Width           =   2055
      End
      Begin VB.TextBox txtnrocheque 
         Height          =   315
         Left            =   2640
         TabIndex        =   12
         Text            =   "Text1"
         Top             =   480
         Width           =   2055
      End
      Begin VB.TextBox txtfechadiferido 
         Height          =   315
         Left            =   240
         TabIndex        =   10
         Text            =   "Text1"
         Top             =   1080
         Width           =   2055
      End
      Begin VB.TextBox txtfecha 
         Height          =   315
         Left            =   240
         TabIndex        =   8
         Text            =   "Text1"
         Top             =   480
         Width           =   2055
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Importe del cheque"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   240
         TabIndex        =   17
         Top             =   1440
         Width           =   2055
      End
      Begin VB.Label Label5 
         BackStyle       =   0  'Transparent
         Caption         =   "Banco"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   2640
         TabIndex        =   15
         Top             =   840
         Width           =   2295
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "Nro. de cheque"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   2640
         TabIndex        =   13
         Top             =   240
         Width           =   2295
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Fecha pago diferido"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   240
         TabIndex        =   11
         Top             =   840
         Width           =   2655
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Fecha:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   240
         TabIndex        =   9
         Top             =   240
         Width           =   735
      End
   End
   Begin VB.CommandButton Command2 
      Caption         =   "..."
      Height          =   315
      Left            =   5880
      TabIndex        =   3
      Top             =   360
      Width           =   375
   End
   Begin VB.CommandButton btnquitarnombre 
      Height          =   315
      Left            =   6240
      Picture         =   "frmSALDOSINICIALESCHEQUES.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   360
      Width           =   375
   End
   Begin VB.CommandButton btnfin 
      Cancel          =   -1  'True
      Caption         =   "Cerrar"
      Height          =   600
      Left            =   5400
      Picture         =   "frmSALDOSINICIALESCHEQUES.frx":09CC
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   3120
      Width           =   1215
   End
   Begin VB.CommandButton cmdguardar 
      Caption         =   "Guardar"
      Height          =   615
      Left            =   4080
      Picture         =   "frmSALDOSINICIALESCHEQUES.frx":0B16
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   3120
      Width           =   1215
   End
   Begin VB.Label lblcodigocliente 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   315
      Left            =   240
      TabIndex        =   6
      Top             =   360
      Width           =   855
   End
   Begin VB.Label lblnombrecliente 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   315
      Left            =   1080
      TabIndex        =   5
      Top             =   360
      Width           =   4815
   End
   Begin VB.Label Label11 
      BackStyle       =   0  'Transparent
      Caption         =   "Cliente:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   240
      TabIndex        =   4
      Top             =   120
      Width           =   735
   End
End
Attribute VB_Name = "frmSALDOSINICIALESCHEQUES"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Dim Conn As New ADODB.Connection
Public idc As Long







Private Sub btnfin_Click()
Unload Me
End Sub

Private Sub btnquitarnombre_Click()
    Call LimpioControles
End Sub

Private Sub cmdguardar_Click()

Dim sMsg As String

sMsg = ""
    
  
If Len(Trim$(Me.lblcodigocliente.Caption)) = 0 Then
    sMsg = sMsg & Chr(13) & "- Cliente "
End If

If IsDate(Me.txtfecha.Text) = False Then
    sMsg = sMsg & Chr(13) & "- fecha "
End If

If IsDate(Me.txtfechadiferido.Text) = False Then
    sMsg = sMsg & Chr(13) & "- fecha de Pago "
End If

If Len(Trim$(Me.txtbanco.Text)) = 0 Then
    sMsg = sMsg & Chr(13) & "- Banco "
End If

If Len(Trim$(Me.txtnrocheque.Text)) = 0 Then
    sMsg = sMsg & Chr(13) & "- Nro. de cheque "
End If

If IsNumeric(Me.txtsaldo.Text) = False Then
    sMsg = sMsg & Chr(13) & "- Importe "
End If

If sMsg <> "" Then
    sMsg = "Faltan los siguientes datos " & sMsg
    MsgBox sMsg, vbInformation, "Atencion"
    Exit Sub
End If


If MsgBox("¿Confirma Operacion?", vbYesNo + vbQuestion, kATENCION) = vbYes Then
    Call cargadatosiniciales
    MsgBox "Datos actualizados, correctamente", vbInformation, "Sistema"
    Call LimpioControles
End If


End Sub

Private Sub Command2_Click()

OPIMPRIMIR = ""
OPIMPRIMIR = "SALDOINICIALCHEQUE"
frmBUSCLIENTES.Show vbModal
OPIMPRIMIR = ""


End Sub

Private Sub Form_Load()

    If Principal.lblflato.BorderStyle = 0 Then
        Me.BackColor = &H8000000F
        Conn.ConnectionString = Connect
    Else
        Me.BackColor = &H80&
        Conn.ConnectionString = ConnectPRUEBA
    End If
    Conn.Open

    Call CenterWin(Me)
    Call LimpioControles




    Call PieDeFormulario(Me)
End Sub

Private Sub Form_Unload(Cancel As Integer)

    On Error Resume Next
    Conn.Close


End Sub






Private Sub LimpioControles()
    idc = 0
    
    lblcodigocliente.Caption = ""
    lblnombrecliente.Caption = ""
    
    Me.txtfecha.Text = Date
    txtnrocheque.Text = ""
    txtfechadiferido.Text = ""
    txtbanco.Text = ""
    Me.txtsaldo.Text = 0

End Sub







Private Sub txtFecha_KeyPress(KeyAscii As Integer)

    KeyAscii = fmtFecha(txtfecha, KeyAscii)


End Sub

Private Sub txtfechadiferido_KeyPress(KeyAscii As Integer)


    KeyAscii = fmtFecha(txtfechadiferido, KeyAscii)


End Sub

Private Sub txtsaldo_GotFocus()

    txtsaldo.SelStart = 0
    txtsaldo.SelLength = Len(txtsaldo.Text)


End Sub

Private Sub txtsaldo_KeyPress(KeyAscii As Integer)

If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then

ElseIf KeyAscii = 13 Then
    KeyAscii = 0
    'Me.btnconfirmar.SetFocus

Else
    KeyAscii = 0
End If


End Sub










Public Function CLIENTEPARABUSQ(nrocliente As Long)
    Dim sql As String
    Dim rs As New ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    'rs.Open sql, Conn, adLockOptimistic
    'rs.Close
    
    sql = " SELECT  *  From Clientes WHERE  Clientes.id = " & nrocliente
    rs.Open sql, Conn, adLockOptimistic
    
    If (rs.BOF And rs.EOF) = False Then
        If Not IsNull(rs.Fields("RazonSoc").Value) Then
            idc = rs!id
            Me.lblcodigocliente.Caption = rs.Fields("CodCli").Value
            Me.lblnombrecliente.Caption = rs.Fields("RazonSoc").Value
        End If
    End If
    
    rs.Close
End Function








Private Sub cargadatosiniciales()

Dim exsistesn As Boolean
Dim nDesp As Long
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim sql As String
Dim Tipo As String

sql = "select * from Chequexreci "
rs.Open sql, Conn, adOpenDynamic, adLockOptimistic
    rs.AddNew
        rs.Fields!IDrecibo = 0
        rs.Fields!Fecha = Me.txtfecha.Text
        rs.Fields!FechaPagDif = Me.txtfechadiferido.Text
        rs.Fields!codigo = Me.lblcodigocliente.Caption
        rs.Fields!Cliente = Me.lblnombrecliente.Caption
        rs.Fields!NroCheque = Me.txtnrocheque.Text
        rs.Fields!Banco = Me.txtbanco.Text
        rs.Fields!Importe = CDbl(Me.txtsaldo.Text)
        rs.Fields!Utilizado = "N"
        rs.Fields!Tipo = "Terceros"
    rs.Update
rs.Close






End Sub













