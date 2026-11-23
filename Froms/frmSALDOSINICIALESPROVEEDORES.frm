VERSION 5.00
Begin VB.Form frmSALDOSINICIALESPROVEEDORES 
   Caption         =   "Saldos iniciales de proveedores"
   ClientHeight    =   3600
   ClientLeft      =   4830
   ClientTop       =   4395
   ClientWidth     =   6990
   Icon            =   "frmSALDOSINICIALESPROVEEDORES.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   3600
   ScaleWidth      =   6990
   Begin VB.CommandButton Command2 
      Caption         =   "..."
      Height          =   315
      Left            =   5880
      TabIndex        =   8
      Top             =   1200
      Width           =   375
   End
   Begin VB.CommandButton btnquitarnombre 
      Height          =   315
      Left            =   6240
      Picture         =   "frmSALDOSINICIALESPROVEEDORES.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   1200
      Width           =   375
   End
   Begin VB.TextBox txtfecha 
      Height          =   315
      Left            =   240
      TabIndex        =   6
      Text            =   "Text1"
      Top             =   480
      Width           =   2055
   End
   Begin VB.Frame Frame1 
      Height          =   735
      Left            =   240
      TabIndex        =   3
      Top             =   1560
      Width           =   6375
      Begin VB.OptionButton Optiondebe 
         Caption         =   "Saldo Deudor"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   2040
         TabIndex        =   5
         Top             =   240
         Value           =   -1  'True
         Width           =   1695
      End
      Begin VB.OptionButton Optionhaber 
         Caption         =   "Saldo a favor"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   3960
         TabIndex        =   4
         Top             =   240
         Width           =   1815
      End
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
      Left            =   240
      TabIndex        =   2
      Text            =   "0"
      Top             =   2760
      Width           =   2535
   End
   Begin VB.CommandButton btnfin 
      Cancel          =   -1  'True
      Caption         =   "Cerrar"
      Height          =   600
      Left            =   5520
      Picture         =   "frmSALDOSINICIALESPROVEEDORES.frx":09CC
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   2760
      Width           =   1215
   End
   Begin VB.CommandButton cmdguardar 
      Caption         =   "Guardar"
      Height          =   615
      Left            =   4200
      Picture         =   "frmSALDOSINICIALESPROVEEDORES.frx":0B16
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   2760
      Width           =   1215
   End
   Begin VB.Label lblcodigocliente 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   315
      Left            =   240
      TabIndex        =   13
      Top             =   1200
      Width           =   855
   End
   Begin VB.Label lblnombrecliente 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   315
      Left            =   1080
      TabIndex        =   12
      Top             =   1200
      Width           =   4815
   End
   Begin VB.Label Label11 
      BackStyle       =   0  'Transparent
      Caption         =   "Proveedor:"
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
      Top             =   960
      Width           =   1815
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
      TabIndex        =   10
      Top             =   240
      Width           =   735
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Saldo"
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
      Top             =   2400
      Width           =   735
   End
End
Attribute VB_Name = "frmSALDOSINICIALESPROVEEDORES"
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
OPIMPRIMIR = "SALDOINICIALPROVEEDOR"
frmBUSPROVEEDORES.Show vbModal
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
    Me.txtfecha.Text = Date
    Me.txtsaldo.Text = 0
End Sub







Private Sub txtFecha_KeyPress(KeyAscii As Integer)

    KeyAscii = fmtFecha(txtfecha, KeyAscii)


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
    'sql = " SELECT  *  From Clientes WHERE  Clientes.id = " & nrocliente
    sql = " SELECT  *  From Proveedores WHERE  Proveedores.Id = " & nrocliente
    rs.Open sql, conn, adLockOptimistic
    
    If (rs.BOF And rs.EOF) = False Then
        If Not IsNull(rs.Fields("RazonSoc").Value) Then
            idc = rs!id
            Me.lblcodigocliente.Caption = rs.Fields("Codigo").Value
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


If Me.Optiondebe.Value = True Then
    Tipo = "D"
Else
    Tipo = "H"
End If



sql = " SELECT SaldosIni.Id, SaldosIni.CP, SaldosIni.Idcp, SaldosIni.cod, SaldosIni.tipo, SaldosIni.fechaalta, SaldosIni.fechamod, SaldosIni.saldo " & _
      " From SaldosIni WHERE (((SaldosIni.CP)='P') AND ((SaldosIni.Idcp)=  " & idc & ")) "

rs.Open sql, conn, adLockOptimistic
If (rs.BOF And rs.EOF) = False Then
    exsistesn = True
End If
rs.Close

If exsistesn = True Then
    sql = " SELECT * From SaldosIni WHERE (((SaldosIni.CP)='P') AND ((SaldosIni.Idcp)=  " & idc & ")) "
    rs.Open sql, conn, adOpenDynamic, adLockOptimistic
        rs.Fields!Tipo = Tipo
        rs.Fields!Fechamod = Date
        rs.Fields!saldo = CDbl(Me.txtsaldo.Text)
    rs.Update
    rs.Close
Else
    sql = "select * from SaldosIni "
    rs.Open sql, conn, adOpenDynamic, adLockOptimistic
    rs.AddNew
        rs.Fields!CP = "P"
        rs.Fields!Idcp = idc
        rs.Fields!Cod = Me.lblcodigocliente.Caption
        rs.Fields!Tipo = Tipo
        rs.Fields!fechaalta = Me.txtfecha.Text
        rs.Fields!Fechamod = Me.txtfecha.Text
        rs.Fields!saldo = CDbl(Me.txtsaldo.Text)
    rs.Update
    rs.Close
End If



End Sub













