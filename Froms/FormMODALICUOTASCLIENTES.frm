VERSION 5.00
Begin VB.Form FormMODALICUOTASCLIENTES 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cambiar alicuota de Percepción a clientes"
   ClientHeight    =   2505
   ClientLeft      =   1275
   ClientTop       =   6450
   ClientWidth     =   6510
   Icon            =   "FormMODALICUOTASCLIENTES.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2505
   ScaleWidth      =   6510
   Begin VB.CommandButton Command2 
      Caption         =   "..."
      Height          =   315
      Left            =   5640
      TabIndex        =   4
      Top             =   240
      Width           =   375
   End
   Begin VB.CommandButton btnquitarnombre 
      Height          =   315
      Left            =   6000
      Picture         =   "FormMODALICUOTASCLIENTES.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   240
      Width           =   375
   End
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
      Left            =   4440
      TabIndex        =   0
      Text            =   "0"
      Top             =   840
      Width           =   1215
   End
   Begin VB.CommandButton btnfin 
      Cancel          =   -1  'True
      Caption         =   "Cerrar"
      Height          =   600
      Left            =   4920
      Picture         =   "FormMODALICUOTASCLIENTES.frx":09CC
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   1800
      Width           =   1215
   End
   Begin VB.CommandButton cmdguardar 
      Caption         =   "Guardar"
      Height          =   615
      Left            =   3600
      Picture         =   "FormMODALICUOTASCLIENTES.frx":0B16
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   1800
      Width           =   1215
   End
   Begin VB.Label lblcodigocliente 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   315
      Left            =   0
      TabIndex        =   7
      Top             =   240
      Width           =   855
   End
   Begin VB.Label lblnombrecliente 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   315
      Left            =   840
      TabIndex        =   6
      Top             =   240
      Width           =   4815
   End
   Begin VB.Label Label11 
      BackStyle       =   0  'Transparent
      Caption         =   "Clientes:"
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
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   1815
   End
End
Attribute VB_Name = "FormMODALICUOTASCLIENTES"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim conn As New ADODB.Connection

Public idc As Long





Private Sub btnfin_Click()

Unload Me


End Sub

Private Sub btnquitarnombre_Click()


Call LimpioControles

End Sub

Private Sub cmdguardar_Click()


If Len(Trim$(Me.lblcodigocliente.Caption)) = 0 Then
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
OPIMPRIMIR = "MODALICUOTACLIENTES"
frmBUSCLIENTES.Show vbModal
OPIMPRIMIR = ""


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
    Call LimpioControles



    Call PieDeFormulario(Me)
End Sub



Private Sub Form_Unload(Cancel As Integer)

    On Error Resume Next
    conn.Close


End Sub




Private Sub LimpioControles()
    idc = 0
    
    lblcodigocliente.Caption = ""
    lblnombrecliente.Caption = ""
    'Me.txtfecha.Text = Date
    Me.txtsaldo.Text = 0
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

Private Sub txtsaldo_GotFocus()

    txtsaldo.SelStart = 0
    txtsaldo.SelLength = Len(txtsaldo.Text)


End Sub








Public Function CLIENTESALICUOTAS(nrocliente As Long)
    Dim sql As String
    Dim rs As New ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    sql = " SELECT  *  From Clientes WHERE  Clientes.id = " & nrocliente
    rs.Open sql, conn, adLockOptimistic
    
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

'Dim exsistesn As Boolean
'Dim nDesp As Long

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset
Dim sql As String

'Dim Tipo As String

sql = " SELECT  * From clientes WHERE  Clientes.id   =  " & idc

rs.Open sql, conn, adOpenDynamic, adLockOptimistic
    rs.Fields!TASAPERCEPCION = CDbl(Me.txtsaldo.Text)
rs.Update

rs.Close

End Sub




















