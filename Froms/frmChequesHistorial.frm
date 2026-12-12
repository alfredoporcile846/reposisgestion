VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmChequesHistorial
   Caption         =   "Historial de movimientos del cheque"
   BorderStyle     =   1
   ClientHeight    =   5100
   ClientWidth     =   10800
   StartUpPosition =   1
   MaxButton       =   0
   MinButton       =   0
   Begin VB.Label lblCheque
      Height          =   360
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   10500
   End
   Begin VB.Label lblOrigen
      Height          =   420
      Left            =   120
      TabIndex        =   1
      Top             =   540
      Width           =   10500
   End
   Begin VB.Label lblEstado
      Height          =   720
      Left            =   120
      TabIndex        =   2
      Top             =   4300
      Width           =   8500
   End
   Begin VB.CommandButton btnComprobante
      Height          =   375
      Left            =   7650
      TabIndex        =   5
      Top             =   4550
      Width           =   1720
      Caption         =   "Ver comprobante"
   End
   Begin VB.CommandButton btnCerrar
      Height          =   375
      Left            =   9450
      TabIndex        =   3
      Top             =   4550
      Width           =   1200
      Caption         =   "Cerrar"
      Cancel          =   -1
   End
   Begin MSFlexGridLib.MSFlexGrid grdHistorial
      Height          =   3100
      Left            =   120
      TabIndex        =   4
      Top             =   1080
      Width           =   10500
      _ExtentX        =   18521
      _ExtentY        =   5468
      _Version        =   393216
   End
End
Attribute VB_Name = "frmChequesHistorial"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private conexion As ADODB.Connection
Private circuito As Long

Public Sub Mostrar(ByVal conn As ADODB.Connection, ByVal idCheque As Long, ByVal flato As Long, _
    ByVal cheque As String, ByVal origen As String)
    Dim cmd As ADODB.Command
    Dim rs As ADODB.Recordset
    Dim fila As Long

    On Error GoTo ErrorHistorial
    Set conexion = conn
    circuito = flato
    lblCheque.Caption = cheque
    lblOrigen.Caption = origen
    grdHistorial.Rows = 1
    Set cmd = New ADODB.Command
    Set cmd.ActiveConnection = conn
    cmd.CommandType = adCmdStoredProc
    cmd.CommandText = "dbo.sp_Cheques_Historial"
    cmd.Parameters.Append cmd.CreateParameter("@IdCheque", adInteger, adParamInput, , idCheque)
    cmd.Parameters.Append cmd.CreateParameter("@Flato", adInteger, adParamInput, , flato)
    Set rs = cmd.Execute
    Do Until rs.EOF
        fila = grdHistorial.Rows
        grdHistorial.Rows = fila + 1
        grdHistorial.TextMatrix(fila, 1) = CStr(rs!IdMovimiento)
        grdHistorial.TextMatrix(fila, 2) = Texto(rs!FechaMovimiento)
        grdHistorial.TextMatrix(fila, 3) = Texto(rs!Estado)
        grdHistorial.TextMatrix(fila, 4) = Texto(rs!IdOperacion)
        grdHistorial.TextMatrix(fila, 5) = Texto(rs!Comprobante)
        grdHistorial.TextMatrix(fila, 6) = Texto(rs!Operacion)
        grdHistorial.TextMatrix(fila, 7) = Texto(rs!IdRecibo)
        rs.MoveNext
    Loop
    rs.Close
    If grdHistorial.Rows = 1 Then lblEstado.Caption = "El cheque no tiene movimientos registrados."
    Me.Show vbModal
    Exit Sub
ErrorHistorial:
    MsgBox Err.Description, vbExclamation, "Historial de cheques"
    Unload Me
End Sub

Private Function Texto(ByVal valor As Variant) As String
    If Not IsNull(valor) Then Texto = CStr(valor)
End Function

Private Sub Form_Load()
    With grdHistorial
        .Cols = 8
        .Rows = 1
        .ColWidth(0) = 40
        .ColWidth(1) = 1300
        .ColWidth(2) = 2400
        .ColWidth(3) = 2500
        .ColWidth(4) = 1600
        .ColWidth(5) = 2100
        .ColWidth(6) = 2000
        .ColWidth(7) = 0
        .TextMatrix(0, 1) = "Movimiento"
        .TextMatrix(0, 2) = "Fecha"
        .TextMatrix(0, 3) = "Estado"
        .TextMatrix(0, 4) = "Id operacion"
        .TextMatrix(0, 5) = "Comprobante"
        .TextMatrix(0, 6) = "Operacion"
    End With
End Sub

Private Sub btnComprobante_Click()
    Dim fila As Long, idRecibo As String
    fila = grdHistorial.Row
    If fila <= 0 Then Exit Sub
    idRecibo = grdHistorial.TextMatrix(fila, 7)
    If Len(idRecibo) = 0 Then
        MsgBox "El movimiento no tiene un comprobante verificable.", vbInformation
        Exit Sub
    End If
    MostrarComprobanteFinanciero conexion, "RC", CLng(idRecibo), circuito
End Sub

Private Sub grdHistorial_DblClick()
    btnComprobante_Click
End Sub

Private Sub btnCerrar_Click()
    Unload Me
End Sub
