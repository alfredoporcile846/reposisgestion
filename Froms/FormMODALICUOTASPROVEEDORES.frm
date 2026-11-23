VERSION 5.00
Begin VB.Form FormMODALICUOTASPROVEEDORES 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cambiar alicuota de retencion a proveedor"
   ClientHeight    =   2685
   ClientLeft      =   7215
   ClientTop       =   4950
   ClientWidth     =   6945
   Icon            =   "FormMODALICUOTASPROVEEDORES.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2685
   ScaleWidth      =   6945
   Begin VB.CommandButton cmdguardar 
      Caption         =   "Guardar"
      Height          =   615
      Left            =   3840
      Picture         =   "FormMODALICUOTASPROVEEDORES.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   1920
      Width           =   1215
   End
   Begin VB.CommandButton btnfin 
      Cancel          =   -1  'True
      Caption         =   "Cerrar"
      Height          =   600
      Left            =   5160
      Picture         =   "FormMODALICUOTASPROVEEDORES.frx":09CC
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1920
      Width           =   1215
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
      Left            =   4680
      TabIndex        =   0
      Text            =   "0"
      Top             =   960
      Width           =   1215
   End
   Begin VB.CommandButton btnquitarnombre 
      Height          =   315
      Left            =   6240
      Picture         =   "FormMODALICUOTASPROVEEDORES.frx":0B16
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   360
      Width           =   375
   End
   Begin VB.CommandButton Command2 
      Caption         =   "..."
      Height          =   315
      Left            =   5880
      TabIndex        =   1
      Top             =   360
      Width           =   375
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
      TabIndex        =   7
      Top             =   120
      Width           =   1815
   End
   Begin VB.Label lblnombrecliente 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   315
      Left            =   1080
      TabIndex        =   6
      Top             =   360
      Width           =   4815
   End
   Begin VB.Label lblcodigocliente 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   315
      Left            =   240
      TabIndex        =   5
      Top             =   360
      Width           =   855
   End
End
Attribute VB_Name = "FormMODALICUOTASPROVEEDORES"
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
OPIMPRIMIR = "MODALICUOTAPROVEEDOR"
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








Public Function PROVEEALICUOTAS(nrocliente As Long)
    Dim sql As String
    Dim rs As New ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    sql = " SELECT Proveedores.Id, Proveedores.Codigo, Proveedores.RazonSoc " & _
          " From Proveedores WHERE  Proveedores.Id = " & nrocliente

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

'Dim exsistesn As Boolean
'Dim nDesp As Long

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset
Dim sql As String

'Dim Tipo As String

sql = " SELECT  *  From Proveedores WHERE  Proveedores.Id  =  " & idc
rs.Open sql, conn, adOpenDynamic, adLockOptimistic
    rs.Fields!tasaretiibb = CDbl(Me.txtsaldo.Text)
rs.Update

rs.Close

End Sub


















