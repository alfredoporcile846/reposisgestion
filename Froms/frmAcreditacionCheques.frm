VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmAcreditacionCheques
   Caption         =   "Acreditación de Cheques y ECHEQ"
   BorderStyle     =   1
   ClientHeight    =   7350
   ClientWidth     =   14500
   StartUpPosition =   2
   MaxButton       =   0
   MinButton       =   0
   Begin VB.Label lblCuenta
      Height          =   250
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   2200
      Caption         =   "Banco y cuenta"
   End
   Begin VB.ComboBox cboCuenta
      Height          =   315
      Left            =   120
      TabIndex        =   1
      Top             =   420
      Width           =   4100
      Style           =   2
   End
   Begin VB.Label lblDesde
      Height          =   250
      Left            =   4350
      TabIndex        =   2
      Top             =   120
      Width           =   1800
      Caption         =   "Depositado desde"
   End
   Begin VB.TextBox txtDesde
      Height          =   285
      Left            =   4350
      TabIndex        =   3
      Top             =   420
      Width           =   1450
   End
   Begin VB.Label lblHasta
      Height          =   250
      Left            =   5900
      TabIndex        =   4
      Top             =   120
      Width           =   1600
      Caption         =   "Depositado hasta"
   End
   Begin VB.TextBox txtHasta
      Height          =   285
      Left            =   5900
      TabIndex        =   5
      Top             =   420
      Width           =   1450
   End
   Begin VB.Label lblTipo
      Height          =   250
      Left            =   7450
      TabIndex        =   6
      Top             =   120
      Width           =   1400
      Caption         =   "Tipo"
   End
   Begin VB.ComboBox cboTipo
      Height          =   315
      Left            =   7450
      TabIndex        =   7
      Top             =   420
      Width           =   1500
      Style           =   2
   End
   Begin VB.Label lblBoleta
      Height          =   250
      Left            =   9100
      TabIndex        =   8
      Top             =   120
      Width           =   1250
      Caption         =   "Boleta"
   End
   Begin VB.TextBox txtBoleta
      Height          =   285
      Left            =   9100
      TabIndex        =   9
      Top             =   420
      Width           =   1250
   End
   Begin VB.Label lblCheque
      Height          =   250
      Left            =   10500
      TabIndex        =   10
      Top             =   120
      Width           =   1300
      Caption         =   "Cheque"
   End
   Begin VB.TextBox txtCheque
      Height          =   285
      Left            =   10500
      TabIndex        =   11
      Top             =   420
      Width           =   1250
   End
   Begin VB.Label lblInterno
      Height          =   250
      Left            =   11900
      TabIndex        =   12
      Top             =   120
      Width           =   1050
      Caption         =   "Interno"
   End
   Begin VB.TextBox txtInterno
      Height          =   285
      Left            =   11900
      TabIndex        =   13
      Top             =   420
      Width           =   1000
   End
   Begin VB.CommandButton btnConsultar
      Height          =   375
      Left            =   13100
      TabIndex        =   14
      Top             =   370
      Width           =   1200
      Caption         =   "Consultar"
   End
   Begin VB.Label lblFecha
      Height          =   250
      Left            =   120
      TabIndex        =   15
      Top             =   930
      Width           =   1600
      Caption         =   "Fecha efectiva"
   End
   Begin VB.TextBox txtFecha
      Height          =   285
      Left            =   120
      TabIndex        =   16
      Top             =   1230
      Width           =   1500
   End
   Begin VB.Label lblReferencia
      Height          =   250
      Left            =   1740
      TabIndex        =   17
      Top             =   930
      Width           =   2500
      Caption         =   "Referencia bancaria"
   End
   Begin VB.TextBox txtReferencia
      Height          =   285
      Left            =   1740
      TabIndex        =   18
      Top             =   1230
      Width           =   3500
      MaxLength       =   100
   End
   Begin VB.Label lblObservacion
      Height          =   250
      Left            =   5400
      TabIndex        =   19
      Top             =   930
      Width           =   2500
      Caption         =   "Observaciones"
   End
   Begin VB.TextBox txtObservacion
      Height          =   285
      Left            =   5400
      TabIndex        =   20
      Top             =   1230
      Width           =   6900
      MaxLength       =   250
   End
   Begin VB.CommandButton btnTodos
      Height          =   375
      Left            =   120
      TabIndex        =   21
      Top             =   6190
      Width           =   2050
      Caption         =   "Seleccionar todos"
   End
   Begin VB.CommandButton btnNinguno
      Height          =   375
      Left            =   2250
      TabIndex        =   22
      Top             =   6190
      Width           =   1950
      Caption         =   "Deseleccionar"
   End
   Begin VB.CommandButton btnAcreditar
      Height          =   375
      Left            =   11700
      TabIndex        =   23
      Top             =   6190
      Width           =   1200
      Caption         =   "Acreditar"
   End
   Begin VB.CommandButton btnCerrar
      Height          =   375
      Left            =   13100
      TabIndex        =   24
      Top             =   6190
      Width           =   1200
      Caption         =   "Cerrar"
   End
   Begin VB.Label lblPend
      Height          =   250
      Left            =   120
      TabIndex        =   25
      Top             =   6630
      Width           =   14200
      Caption         =   ""
   End
   Begin VB.Label lblSel
      Height          =   250
      Left            =   120
      TabIndex        =   26
      Top             =   6940
      Width           =   14200
      Caption         =   ""
   End
   Begin MSFlexGridLib.MSFlexGrid grdPendientes
      Height          =   4510
      Left            =   120
      TabIndex        =   27
      Top             =   1580
      Width           =   14200
      _ExtentX        =   25047
      _ExtentY        =   7955
      _Version        =   393216
      AllowUserResizing=   1
   End
End
Attribute VB_Name = "frmAcreditacionCheques"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private conn As ADODB.Connection
Private bancos() As Long
Private circuito As Long
Private cuentaConsultada As Long
Private importes() As Currency

Private Sub Form_Load()
    Dim rs As ADODB.Recordset
    Dim titulos As Variant, anchos As Variant, i As Long

    On Error GoTo ErrorCarga
    Set conn = New ADODB.Connection
    circuito = Principal.lblflato.BorderStyle
    If circuito = 1 Then
        conn.Open ConnectPRUEBA
    Else
        conn.Open Connect
    End If
    Set rs = conn.Execute("SELECT a.Codigo, a.CodigoBanco, b.Descripcion, a.NumeroDeCuenta " & _
        "FROM dbo.CuentasBancarias a INNER JOIN dbo.Bancos b ON b.Codigo=a.CodigoBanco " & _
        "ORDER BY b.Descripcion, a.NumeroDeCuenta")
    ReDim bancos(0)
    Do Until rs.EOF
        cboCuenta.AddItem Texto(rs!Descripcion) & " - " & Texto(rs!NumeroDeCuenta)
        cboCuenta.ItemData(cboCuenta.NewIndex) = rs!Codigo
        ReDim Preserve bancos(cboCuenta.NewIndex)
        bancos(cboCuenta.NewIndex) = rs!CodigoBanco
        rs.MoveNext
    Loop
    rs.Close

    cboTipo.AddItem "Todos"
    cboTipo.AddItem "Tercero"
    cboTipo.AddItem "Echeq"
    cboTipo.ListIndex = 0
    txtFecha.Text = Format$(Date, "dd/mm/yyyy")
    titulos = Array("Sel.", "Interno", "Tipo", "Cliente", "Banco emisor", "Cheque", "Emisión", _
        "Diferida", "Depósito", "Boleta", "Banco / Cuenta destino", "Importe", "Días", "", "")
    anchos = Array(550, 950, 950, 2350, 1800, 1150, 1200, 1200, 1200, 1200, 2900, 1350, 700, 0, 0)
    With grdPendientes
        .Cols = 15
        .FixedCols = 0
        .Rows = 1
        For i = 0 To UBound(titulos)
            .ColWidth(i) = anchos(i)
            .TextMatrix(0, i) = titulos(i)
        Next
    End With
    btnAcreditar.Enabled = False
    Call PieDeFormulario(Me)
    Exit Sub
ErrorCarga:
    btnConsultar.Enabled = False
    btnAcreditar.Enabled = False
    MsgBox Err.Description, vbExclamation, "Acreditación de cheques"
End Sub

Private Sub Form_Unload(Cancel As Integer)
    On Error Resume Next
    conn.Close
End Sub

Private Sub btnCerrar_Click()
    Unload Me
End Sub

Private Sub cboCuenta_Click()
    cuentaConsultada = 0
    grdPendientes.Rows = 1
    lblPend.Caption = ""
    lblSel.Caption = ""
    btnAcreditar.Enabled = False
End Sub

Private Sub btnConsultar_Click()
    Dim cmd As ADODB.Command, rs As ADODB.Recordset
    Dim fila As Long, importe As Currency, tipo As Variant, interno As Variant

    On Error GoTo ErrorConsulta
    If cboCuenta.ListIndex < 0 Then Err.Raise 5, , "Seleccione una cuenta bancaria."
    cuentaConsultada = 0
    grdPendientes.Rows = 1
    ReDim importes(1)
    tipo = Null
    If cboTipo.ListIndex > 0 Then tipo = cboTipo.Text
    interno = Null
    If Len(Trim$(txtInterno.Text)) > 0 Then interno = CLng(txtInterno.Text)
    Set cmd = Comando("dbo.sp_Cheques_PendientesAcreditacion")
    Param cmd, "@Desde", adDBDate, FechaOpcional(txtDesde.Text)
    Param cmd, "@Hasta", adDBDate, FechaOpcional(txtHasta.Text)
    Param cmd, "@Tipo", adVarWChar, tipo, 50
    Param cmd, "@Boleta", adVarWChar, TextoOpcional(txtBoleta.Text), 50
    Param cmd, "@Cheque", adVarWChar, TextoOpcional(txtCheque.Text), 30
    Param cmd, "@Interno", adInteger, interno
    Set rs = cmd.Execute
    Do Until rs.EOF
        fila = grdPendientes.Rows
        grdPendientes.Rows = fila + 1
        ReDim Preserve importes(fila)
        importes(fila) = CCur(rs!Importe)
        importe = importe + importes(fila)
        With grdPendientes
            .TextMatrix(fila, 0) = "[ ]"
            .TextMatrix(fila, 1) = Texto(rs!NroInterno)
            .TextMatrix(fila, 2) = Texto(rs!Tipo)
            .TextMatrix(fila, 3) = Texto(rs!Cliente)
            .TextMatrix(fila, 4) = Texto(rs!Banco)
            .TextMatrix(fila, 5) = Texto(rs!NroCheque)
            .TextMatrix(fila, 6) = Texto(rs!Fecha)
            .TextMatrix(fila, 7) = Texto(rs!FechaPagDif)
            .TextMatrix(fila, 8) = Texto(rs!FechaDeposito)
            .TextMatrix(fila, 9) = Texto(rs!NroBoleta)
            .TextMatrix(fila, 10) = cboCuenta.Text
            .TextMatrix(fila, 11) = Format$(importes(fila), fmtIMPORTE2)
            .TextMatrix(fila, 12) = Texto(rs!Dias)
            .TextMatrix(fila, 13) = CStr(rs!IdCheque)
            .TextMatrix(fila, 14) = CStr(rs!IdDeposito)
        End With
        rs.MoveNext
    Loop
    rs.Close
    cuentaConsultada = cboCuenta.ItemData(cboCuenta.ListIndex)
    lblPend.Caption = "Pendientes consultados: " & (grdPendientes.Rows - 1) & " | " & Format$(importe, fmtIMPORTE2)
    ActualizarSeleccion
    Exit Sub
ErrorConsulta:
    grdPendientes.Rows = 1
    lblPend.Caption = ""
    lblSel.Caption = ""
    btnAcreditar.Enabled = False
    MsgBox Err.Description, vbExclamation, "Cheques pendientes"
End Sub

Private Function Comando(ByVal procedimiento As String) As ADODB.Command
    Dim cmd As ADODB.Command
    Set cmd = New ADODB.Command
    Set cmd.ActiveConnection = conn
    cmd.CommandType = adCmdStoredProc
    cmd.CommandText = procedimiento
    Param cmd, "@Banco", adInteger, bancos(cboCuenta.ListIndex)
    Param cmd, "@Cuenta", adInteger, cboCuenta.ItemData(cboCuenta.ListIndex)
    Param cmd, "@Flato", adInteger, circuito
    Set Comando = cmd
End Function

Private Sub Param(ByVal cmd As ADODB.Command, ByVal nombre As String, _
    ByVal tipo As ADODB.DataTypeEnum, ByVal valor As Variant, Optional ByVal longitud As Long)
    If longitud > 0 Then
        If Len(Texto(valor)) > longitud Then Err.Raise 5, , "Filtro demasiado largo: " & nombre
        cmd.Parameters.Append cmd.CreateParameter(nombre, tipo, adParamInput, longitud, valor)
    Else
        cmd.Parameters.Append cmd.CreateParameter(nombre, tipo, adParamInput, , valor)
    End If
End Sub

Private Function Texto(ByVal valor As Variant) As String
    If Not IsNull(valor) Then Texto = CStr(valor)
End Function

Private Function TextoOpcional(ByVal valor As String) As Variant
    TextoOpcional = Null
    If Len(Trim$(valor)) > 0 Then TextoOpcional = Trim$(valor)
End Function

Private Function FechaOpcional(ByVal valor As String) As Variant
    FechaOpcional = Null
    If Len(Trim$(valor)) > 0 Then FechaOpcional = DateValue(valor)
End Function

Private Sub grdPendientes_Click()
    If grdPendientes.Row <= 0 Or grdPendientes.Col <> 0 Then Exit Sub
    With grdPendientes
        .TextMatrix(.Row, 0) = IIf(.TextMatrix(.Row, 0) = "[X]", "[ ]", "[X]")
    End With
    ActualizarSeleccion
End Sub

Private Sub btnTodos_Click()
    Marcar "[X]"
End Sub

Private Sub btnNinguno_Click()
    Marcar "[ ]"
End Sub

Private Sub Marcar(ByVal marca As String)
    Dim fila As Long
    For fila = 1 To grdPendientes.Rows - 1
        grdPendientes.TextMatrix(fila, 0) = marca
    Next
    ActualizarSeleccion
End Sub

Private Function Resumen(ByRef cantidad As Long, ByRef seleccion As String) As String
    Dim fila As Long, fisicos As Long, echeq As Long
    Dim impFisicos As Currency, impEcheq As Currency
    seleccion = "<seleccion>"
    With grdPendientes
        For fila = 1 To .Rows - 1
            If .TextMatrix(fila, 0) = "[X]" Then
                seleccion = seleccion & "<item c='" & .TextMatrix(fila, 13) & "' d='" & .TextMatrix(fila, 14) & "'/>"
                If .TextMatrix(fila, 2) = "Tercero" Then
                    fisicos = fisicos + 1
                    impFisicos = impFisicos + importes(fila)
                Else
                    echeq = echeq + 1
                    impEcheq = impEcheq + importes(fila)
                End If
            End If
        Next
    End With
    seleccion = seleccion & "</seleccion>"
    cantidad = fisicos + echeq
    Resumen = "Seleccionados: " & cantidad & " | Físicos: " & fisicos & " / " & Format$(impFisicos, fmtIMPORTE2) & _
        " | ECHEQ: " & echeq & " / " & Format$(impEcheq, fmtIMPORTE2) & _
        " | Total: " & Format$(impFisicos + impEcheq, fmtIMPORTE2)
End Function

Private Sub ActualizarSeleccion()
    Dim cantidad As Long, seleccion As String
    lblSel.Caption = Resumen(cantidad, seleccion)
    btnAcreditar.Enabled = (cantidad > 0)
End Sub

Private Sub btnAcreditar_Click()
    Dim cmd As ADODB.Command
    Dim fecha As Date, cantidad As Long, seleccion As String, detalle As String

    On Error GoTo ErrorAcreditacion
    If cboCuenta.ListIndex < 0 Or cuentaConsultada = 0 Then Exit Sub
    If cboCuenta.ItemData(cboCuenta.ListIndex) <> cuentaConsultada Then Exit Sub
    fecha = DateValue(txtFecha.Text)
    If fecha > Date Then Err.Raise 5, , "La fecha de acreditación no puede ser futura."
    detalle = Resumen(cantidad, seleccion)
    If cantidad = 0 Then Exit Sub
    If MsgBox(cboCuenta.Text & vbCrLf & Format$(fecha, "dd/mm/yyyy") & vbCrLf & detalle, _
           vbQuestion + vbYesNo + vbDefaultButton2, "Confirmar acreditación") <> vbYes Then Exit Sub
    Set cmd = Comando("dbo.sp_Cheques_Acreditar")
    Param cmd, "@Fecha", adDBDate, fecha
    Param cmd, "@Seleccion", adLongVarWChar, seleccion, Len(seleccion)
    Param cmd, "@Referencia", adVarWChar, TextoOpcional(txtReferencia.Text), 100
    Param cmd, "@Observacion", adVarWChar, TextoOpcional(txtObservacion.Text), 250
    Param cmd, "@Usuario", adVarWChar, TextoOpcional(strGLOBAL_ActualUser), 128
    cmd.Execute , , adExecuteNoRecords
    MsgBox "Acreditación registrada.", vbInformation
    btnConsultar_Click
    Exit Sub
ErrorAcreditacion:
    MsgBox Err.Description, vbExclamation, "Acreditación de cheques"
End Sub
