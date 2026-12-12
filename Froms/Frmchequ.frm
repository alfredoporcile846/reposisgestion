VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmCheques 
   Appearance      =   0  'Flat
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Registro de cheques"
   ClientHeight    =   8115
   ClientLeft      =   1245
   ClientTop       =   1800
   ClientWidth     =   17250
   FillColor       =   &H00C0C0C0&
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
   Icon            =   "Frmchequ.frx":0000
   LinkTopic       =   "frmCheques"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   8115
   ScaleWidth      =   17250
   Begin VB.ComboBox cboTipo 
      Height          =   315
      Left            =   11280
      Style           =   2  'Dropdown List
      TabIndex        =   26
      Top             =   480
      Width           =   3495
   End
   Begin VB.ComboBox cboEstado 
      Height          =   315
      Left            =   11280
      Style           =   2  'Dropdown List
      TabIndex        =   27
      Top             =   840
      Width           =   3500
   End
   Begin VB.CommandButton btnHistorial 
      Caption         =   "&Historial"
      Height          =   375
      Left            =   3720
      TabIndex        =   28
      Top             =   6600
      Width           =   1450
   End
   Begin VB.TextBox txtCliente 
      Height          =   285
      Left            =   8280
      TabIndex        =   31
      Top             =   840
      Width           =   2820
   End
   Begin VB.CommandButton Command3 
      BackColor       =   &H80000005&
      Caption         =   "&Pagos"
      Height          =   375
      Left            =   2400
      TabIndex        =   25
      Top             =   6600
      Width           =   1215
   End
   Begin VB.CommandButton Command2 
      BackColor       =   &H80000005&
      Caption         =   "&Depositos"
      Height          =   375
      Left            =   1200
      TabIndex        =   24
      Top             =   6600
      Width           =   1215
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H80000005&
      Caption         =   "&Recibos"
      Height          =   375
      Left            =   0
      TabIndex        =   23
      Top             =   6600
      Width           =   1215
   End
   Begin VB.TextBox txtbanco 
      Height          =   285
      Left            =   6480
      TabIndex        =   22
      Top             =   240
      Width           =   2775
   End
   Begin VB.TextBox txtimporte 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   6720
      TabIndex        =   20
      Top             =   840
      Width           =   1455
   End
   Begin VB.TextBox txtnrointerno 
      Height          =   285
      Left            =   5400
      TabIndex        =   18
      Top             =   840
      Width           =   1215
   End
   Begin VB.TextBox txtnrocuit 
      Height          =   285
      Left            =   4560
      TabIndex        =   15
      Top             =   240
      Width           =   1815
   End
   Begin VB.TextBox txtnrocheque 
      Height          =   285
      Left            =   3120
      TabIndex        =   13
      Top             =   840
      Width           =   2175
   End
   Begin VB.TextBox txtfechadiferida 
      Height          =   285
      Left            =   3120
      TabIndex        =   11
      Top             =   240
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      Caption         =   "Fecha del cheque"
      Height          =   1095
      Left            =   0
      TabIndex        =   6
      Top             =   120
      Width           =   3015
      Begin VB.TextBox txtDesde 
         Height          =   285
         Left            =   120
         TabIndex        =   8
         Top             =   720
         Width           =   1215
      End
      Begin VB.TextBox txtHasta 
         Height          =   285
         Left            =   1560
         TabIndex        =   7
         Top             =   720
         Width           =   1215
      End
      Begin VB.Label Label1 
         Appearance      =   0  'Flat
         Caption         =   "Desde"
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   120
         TabIndex        =   10
         Top             =   480
         Width           =   1215
      End
      Begin VB.Label Label2 
         Appearance      =   0  'Flat
         Caption         =   "Hasta"
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   1560
         TabIndex        =   9
         Top             =   480
         Width           =   1215
      End
   End
   Begin MSFlexGridLib.MSFlexGrid grdcheques 
      Height          =   5295
      Left            =   0
      TabIndex        =   5
      Top             =   1200
      Width           =   17175
      _ExtentX        =   30295
      _ExtentY        =   9340
      _Version        =   393216
      BackColorBkg    =   16777215
      AllowUserResizing=   1
   End
   Begin VB.CheckBox chkSoloCartera 
      Appearance      =   0  'Flat
      Caption         =   "Ver solamente los que están en cartera"
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   11280
      TabIndex        =   3
      Top             =   120
      Width           =   3735
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H80000005&
      Caption         =   "&Imprimir"
      Height          =   375
      Left            =   14640
      TabIndex        =   2
      Top             =   6600
      Width           =   1215
   End
   Begin VB.CommandButton btnCerrar 
      BackColor       =   &H80000005&
      Cancel          =   -1  'True
      Caption         =   "Cerrar"
      Height          =   375
      Left            =   15960
      TabIndex        =   1
      Top             =   6600
      Width           =   1215
   End
   Begin VB.CommandButton btnVer 
      BackColor       =   &H80000005&
      Caption         =   "&Consultar"
      Height          =   615
      Left            =   15960
      TabIndex        =   0
      Top             =   360
      Width           =   1215
   End
   Begin VB.Label lblTotales 
      BorderStyle     =   1  'Fixed Single
      Height          =   375
      Left            =   0
      TabIndex        =   29
      Top             =   7080
      Width           =   17160
   End
   Begin VB.Label lblCliente 
      Caption         =   "Cliente"
      Height          =   255
      Left            =   8280
      TabIndex        =   30
      Top             =   600
      Width           =   705
   End
   Begin VB.Label Label7 
      Appearance      =   0  'Flat
      Caption         =   "Importe"
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   6720
      TabIndex        =   21
      Top             =   600
      Width           =   1695
   End
   Begin VB.Label Label6 
      Appearance      =   0  'Flat
      Caption         =   "Nro Interno"
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   5400
      TabIndex        =   19
      Top             =   600
      Width           =   1695
   End
   Begin VB.Label Label16 
      AutoSize        =   -1  'True
      Caption         =   "Banco"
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
      Left            =   6480
      TabIndex        =   17
      Top             =   0
      Width           =   675
   End
   Begin VB.Label Label5 
      Appearance      =   0  'Flat
      Caption         =   "Nro de CUIT"
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   4680
      TabIndex        =   16
      Top             =   0
      Width           =   1695
   End
   Begin VB.Label Label4 
      Appearance      =   0  'Flat
      Caption         =   "Nro de Cheque"
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   3120
      TabIndex        =   14
      Top             =   600
      Width           =   1695
   End
   Begin VB.Label Label3 
      Appearance      =   0  'Flat
      Caption         =   "Fecha Diferida:"
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   3120
      TabIndex        =   12
      Top             =   0
      Width           =   1695
   End
   Begin VB.Label lblflato 
      Height          =   375
      Left            =   0
      TabIndex        =   4
      Top             =   7560
      Width           =   1335
   End
End
Attribute VB_Name = "frmCheques"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim conn As New ADODB.Connection





Private Sub btnCerrar_Click()
    Unload Me
End Sub


Private Sub BtnImprimir_Click()

Call IMPRIMIR

End Sub

Private Sub btnVer_Click()
    Dim cmd As ADODB.Command
    Dim rs As ADODB.Recordset
    Dim tipo As Variant, estado As Variant, interno As Variant, importe As Variant

    On Error GoTo ErrorConsulta
    tipo = Null
    If cboTipo.ListIndex = 1 Then tipo = "Tercero"
    If cboTipo.ListIndex = 2 Then tipo = "Echeq"
    estado = Null
    If cboEstado.ListIndex > 0 Then estado = cboEstado.ItemData(cboEstado.ListIndex)
    interno = Null
    If Len(Trim$(txtNroInterno.Text)) > 0 Then interno = CLng(txtNroInterno.Text)
    importe = Null
    If Len(Trim$(txtImporte.Text)) > 0 Then importe = CCur(txtImporte.Text)

    Set cmd = New ADODB.Command
    Set cmd.ActiveConnection = conn
    cmd.CommandType = adCmdStoredProc
    cmd.CommandText = "dbo.sp_Cheques_Consultar"
    Parametro cmd, "@Flato", adInteger, CLng(lblflato.BorderStyle)
    Parametro cmd, "@Desde", adDBDate, FechaFiltro(txtdesde.Text)
    Parametro cmd, "@Hasta", adDBDate, FechaFiltro(txthasta.Text)
    Parametro cmd, "@Diferida", adDBDate, FechaFiltro(txtfechadiferida.Text)
    Parametro cmd, "@Cuit", adVarWChar, TextoFiltro(txtnrocuit.Text), 50
    Parametro cmd, "@Banco", adVarWChar, TextoFiltro(txtbanco.Text), 50
    Parametro cmd, "@Cheque", adVarWChar, TextoFiltro(txtnrocheque.Text), 30
    Parametro cmd, "@Interno", adInteger, interno
    Parametro cmd, "@Importe", adCurrency, importe
    Parametro cmd, "@Tipo", adVarWChar, tipo, 50
    Parametro cmd, "@Estado", adInteger, estado
    Parametro cmd, "@Cliente", adVarWChar, TextoFiltro(txtCliente.Text), 80
    Parametro cmd, "@IngresoDesde", adDBDate, Null
    Parametro cmd, "@IngresoHasta", adDBDate, Null
    Parametro cmd, "@SoloDisponible", adBoolean, (chkSoloCartera.Value = vbChecked)
    Set rs = cmd.Execute
    FillGrid rs
    rs.Close
    Exit Sub
ErrorConsulta:
    grdcheques.Rows = 1
    lblTotales.Caption = ""
    MsgBox Err.Description, vbExclamation, "Registro de cheques"
End Sub

Private Sub Parametro(ByVal cmd As ADODB.Command, ByVal Nombre As String, _
    ByVal tipo As ADODB.DataTypeEnum, ByVal valor As Variant, Optional ByVal longitud As Long)
    If longitud > 0 Then
        If Len(TextoCheque(valor)) > longitud Then Err.Raise 5, , "Filtro demasiado largo: " & Nombre
        cmd.Parameters.Append cmd.CreateParameter(Nombre, tipo, adParamInput, longitud, valor)
    Else
        cmd.Parameters.Append cmd.CreateParameter(Nombre, tipo, adParamInput, , valor)
    End If
End Sub

Private Function FechaFiltro(ByVal Texto As String) As Variant
    FechaFiltro = Null
    If Len(Trim$(Texto)) > 0 Then FechaFiltro = DateValue(Texto)
End Function

Private Function TextoFiltro(ByVal Texto As String) As Variant
    TextoFiltro = Null
    If Len(Trim$(Texto)) > 0 Then TextoFiltro = Trim$(Texto)
End Function

Private Function TextoCheque(ByVal valor As Variant) As String
    If Not IsNull(valor) Then TextoCheque = CStr(valor)
End Function

Private Sub cboEstado_Click()
    Dim cartera As Boolean
    If cboEstado.ListIndex > 0 Then cartera = (cboEstado.ItemData(cboEstado.ListIndex) = 1)
    If cartera And chkSoloCartera.Value <> vbChecked Then chkSoloCartera.Value = vbChecked
    If Not cartera And chkSoloCartera.Value <> vbUnchecked Then chkSoloCartera.Value = vbUnchecked
End Sub

Private Sub chkSoloCartera_Click()
    Dim i As Long
    If cboEstado.ListIndex < 0 Then Exit Sub
    If chkSoloCartera.Value = vbChecked Then
        For i = 0 To cboEstado.ListCount - 1
            If cboEstado.ItemData(i) = 1 Then
                cboEstado.ListIndex = i
                Exit Sub
            End If
        Next
    ElseIf cboEstado.ItemData(cboEstado.ListIndex) = 1 Then
        cboEstado.ListIndex = 0
    End If
End Sub

Private Sub CargarFiltros()
    Dim rs As ADODB.Recordset
    cboTipo.AddItem "Todos los tipos"
    cboTipo.AddItem "Cheque de terceros"
    cboTipo.AddItem "ECHEQ"
    cboTipo.ListIndex = 0
    cboEstado.AddItem "Todos los estados"
    cboEstado.AddItem "Sin movimiento"
    cboEstado.ItemData(1) = -1
    Set rs = conn.Execute("SELECT Id, Descripcion FROM dbo.Cheq_Estados ORDER BY Id")
    Do Until rs.EOF
        cboEstado.AddItem TextoCheque(rs!descripcion)
        cboEstado.ItemData(cboEstado.NewIndex) = rs!Id
        rs.MoveNext
    Loop
    rs.Close
    cboEstado.ListIndex = 0
End Sub

Private Sub FillGrid(ByVal rs As ADODB.Recordset)
    Dim Fila As Long, cantFisicos As Long, cantEcheqs As Long
    Dim importe As Currency, fisicos As Currency, echeqs As Currency
    Dim total As Currency, cartera As Currency
    Dim recibo As String

    grdcheques.Rows = 1
    Do Until rs.EOF
        Fila = grdcheques.Rows
        grdcheques.Rows = Fila + 1
        importe = 0
        If Not IsNull(rs!importe) Then importe = CCur(rs!importe)
        total = total + importe
        Select Case TextoCheque(rs!tipo)
            Case "Tercero"
                fisicos = fisicos + importe
                cantFisicos = cantFisicos + 1
            Case "Echeq"
                echeqs = echeqs + importe
                cantEcheqs = cantEcheqs + 1
        End Select
        If rs!CarteraDisponible Then cartera = cartera + importe
        recibo = ""
        If TextoCheque(rs!NroReci) <> "" Then
            recibo = "RC "
            If TextoCheque(rs!NroSuc) <> "" Then recibo = recibo & TextoCheque(rs!NroSuc) & "-"
            recibo = recibo & TextoCheque(rs!NroReci)
        ElseIf UCase$(TextoCheque(rs!CargaInicial)) = "S" Then
            recibo = "Carga inicial"
        End If
        With grdcheques
            .TextMatrix(Fila, 1) = CStr(Fila)
            .TextMatrix(Fila, 2) = recibo
            .TextMatrix(Fila, 3) = TextoCheque(rs!FechaRecibo)
            .TextMatrix(Fila, 4) = TextoCheque(rs!tipo)
            .TextMatrix(Fila, 5) = TextoCheque(rs!Cliente)
            .TextMatrix(Fila, 6) = TextoCheque(rs!Banco)
            .TextMatrix(Fila, 7) = TextoCheque(rs!NroCheque)
            .TextMatrix(Fila, 8) = TextoCheque(rs!NroInterno)
            .TextMatrix(Fila, 9) = Format$(importe, fmtIMPORTE2)
            .TextMatrix(Fila, 10) = TextoCheque(rs!fecha)
            .TextMatrix(Fila, 11) = TextoCheque(rs!FechaPagDif)
            .TextMatrix(Fila, 12) = TextoCheque(rs!FechaUltimoMovimiento)
            .TextMatrix(Fila, 13) = TextoCheque(rs!EstadoActual)
            .TextMatrix(Fila, 14) = TextoCheque(rs!CUIT)
            .TextMatrix(Fila, 15) = CStr(rs!idCheque)
            .TextMatrix(Fila, 16) = CStr(rs!flato)
            .Row = Fila
            .Col = 13
            Select Case TextoCheque(rs!IdEstado)
                Case "1"
                    If rs!CarteraDisponible Then
                        .CellForeColor = RGB(0, 100, 35)
                    Else
                        .CellForeColor = RGB(145, 78, 0)
                    End If
                Case "3": .CellForeColor = RGB(0, 100, 35)
                Case "2", "5": .CellForeColor = RGB(0, 65, 145)
                Case "4": .CellForeColor = RGB(165, 0, 0)
                Case "6", "": .CellForeColor = RGB(145, 78, 0)
            End Select
            If TextoCheque(rs!tipo) = "Echeq" Then
                .Col = 4
                .CellForeColor = RGB(0, 65, 145)
            End If
        End With
        rs.MoveNext
    Loop
    lblTotales.Caption = "Consultados | Fisicos: " & cantFisicos & " / " & Format$(fisicos, fmtIMPORTE2) & _
        " | ECHEQ: " & cantEcheqs & " / " & Format$(echeqs, fmtIMPORTE2) & _
        " | Total: " & (grdcheques.Rows - 1) & " / " & Format$(total, fmtIMPORTE2) & _
        " | En cartera de esta consulta: " & Format$(cartera, fmtIMPORTE2)
End Sub

Private Sub btnHistorial_Click()
    Dim Fila As Long
    Fila = grdcheques.Row
    If Fila <= 0 Then Exit Sub
    frmChequesHistorial.Mostrar conn, CLng(grdcheques.TextMatrix(Fila, 15)), CLng(grdcheques.TextMatrix(Fila, 16)), _
        "Interno " & grdcheques.TextMatrix(Fila, 8) & " | " & grdcheques.TextMatrix(Fila, 4) & _
        " | " & grdcheques.TextMatrix(Fila, 6) & " | Cheque " & grdcheques.TextMatrix(Fila, 7) & _
        " | CUIT " & grdcheques.TextMatrix(Fila, 14) & " | $" & grdcheques.TextMatrix(Fila, 9), _
        "Emision " & grdcheques.TextMatrix(Fila, 10) & " | Diferida " & grdcheques.TextMatrix(Fila, 11) & _
        " | " & grdcheques.TextMatrix(Fila, 5) & " | " & grdcheques.TextMatrix(Fila, 2) & _
        " | " & grdcheques.TextMatrix(Fila, 13)
End Sub

Private Sub grdCheques_DblClick()
    btnHistorial_Click
End Sub

Private Sub Command1_Click()

FormRECIBOS.Show vbModal


End Sub

Private Sub Command2_Click()

frmdepositos.Show vbModal



End Sub

Private Sub Command3_Click()

frmordpago.Show vbModal


End Sub

Private Sub Form_Load()

On Error GoTo ErrorCarga

conn.ConnectionString = Connect
conn.Open

Call CargarFiltros

With grdcheques
    .Rows = 1
    .Cols = 17
    
    .Row = 0
    .Col = 0: .Text = ""
    .Col = 1: .Text = "Orden Nº"
    .Col = 2: .Text = "Recibo Nº"
    .Col = 3: .Text = "F.Entrada"
    .Col = 4: .Text = "Tipo"
    .Col = 5: .Text = "Cliente"
    .Col = 6: .Text = "Banco"
    .Col = 7: .Text = "Nro Cheque"
    .Col = 8: .Text = "Nro Interno"
    .Col = 9: .Text = "Importe"
    .Col = 10: .Text = "F.Cheque"
    .Col = 11: .Text = "F.Diferida"
    .Col = 12: .Text = "Ult. movimiento"
    .Col = 13: .Text = "Estado actual"
    .Col = 14: .Text = "CUIT"
    
    'Alineamiento
    .ColAlignment(1) = 1
    .ColAlignment(2) = 1
    .ColAlignment(3) = 1
    .ColAlignment(4) = 1
    .ColAlignment(6) = 1
    .ColAlignment(7) = 1
    .ColAlignment(8) = 1
    .ColAlignment(9) = 7
    .ColAlignment(11) = 1
    .ColAlignment(12) = 1
    .ColAlignment(13) = 1
    
    'Ancho de las columnas
    .ColWidth(0) = 50
    .ColWidth(1) = 850
    .ColWidth(2) = 2200
    .ColWidth(3) = 1200
    .ColWidth(4) = 1100
    .ColWidth(5) = 2000
    .ColWidth(6) = 1500
    .ColWidth(7) = 1500
    .ColWidth(8) = 0
    .ColWidth(9) = 1200
    .ColWidth(10) = 1200
    .ColWidth(11) = 1200
    .ColWidth(12) = 1200
    .ColWidth(13) = 1500
    .ColWidth(14) = 1000
    .ColWidth(15) = 0
    .ColWidth(16) = 0
End With


Call CenterWin(Me)





    Call PieDeFormulario(Me)
    Exit Sub
ErrorCarga:
    btnVer.Enabled = False
    btnHistorial.Enabled = False
    MsgBox Err.Description, vbExclamation, "Registro de cheques"
End Sub




Private Sub Form_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)

lblflato.Caption = ""



End Sub

Private Sub Form_Unload(Cancel As Integer)
    
    On Error Resume Next
    conn.Close

End Sub



Private Sub lblflato_Click()

    If lblflato.BorderStyle = 1 Then
        lblflato.BorderStyle = 0
        BackColor = &H8000000F
    Else
        lblflato.BorderStyle = 1
        BackColor = &H80&
    End If



End Sub

Private Sub lblflato_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)

lblflato.Caption = "*"



End Sub

Private Sub txtDesde_KeyPress(KeyAscii As Integer)
    KeyAscii = fmtFecha(txtdesde, KeyAscii)
End Sub

Private Sub txtHasta_KeyPress(KeyAscii As Integer)
    KeyAscii = fmtFecha(txthasta, KeyAscii)
End Sub






Private Sub IMPRIMIR()

Dim nDesp As Long
Dim sTemp As String
Dim lPrintHeader As Boolean


Dim aux As String



Printer.PaperSize = vbPRPSA4
Printer.ScaleMode = vbCentimeters


Printer.Orientation = 2

Printer.Font.Bold = False
Printer.FontName = "Times New Roman"
Printer.FontSize = 8

lPrintHeader = True
    


'.Row = 0
'.Col = 0: .Text = ""
'.Col = 1: .Text = "Orden Nº"
'.Col = 2: .Text = "Recibo Nº"
'.Col = 3: .Text = "F.Entrada"
'.Col = 4: .Text = "Endosante"
'.Col = 5: .Text = "Cliente"
'.Col = 6: .Text = "Banco"
'.Col = 7: .Text = "Nº Cheque"
'.Col = 8: .Text = "Nº Interno"
'.Col = 9: .Text = "Importe"

'.Col = 10: .Text = "F.Cheque"
'.Col = 11: .Text = "F.Diferida"

'.Col = 12: .Text = "Dest-F.Salida"
'.Col = 13: .Text = "Destino"

'.Col = 14: .Text = "Dest-Endoso A..."

With Me.grdcheques
    For nDesp = 1 To .Rows - 1
        If lPrintHeader Then
            Encabpendiente
            lPrintHeader = False
        End If
        
        Printer.FontBold = False
        
        sTemp = .TextMatrix(nDesp, 1)
        Printer.CurrentX = 0
        Printer.Print sTemp;
        
        sTemp = .TextMatrix(nDesp, 2)
        Printer.CurrentX = 1.3
        Printer.Print sTemp;
        
        sTemp = .TextMatrix(nDesp, 3)
        Printer.CurrentX = 2.7
        Printer.Print sTemp;
    
        sTemp = Left$(.TextMatrix(nDesp, 5), 20)
        Printer.CurrentX = 4.2
        Printer.Print sTemp;
    
        sTemp = Left$(.TextMatrix(nDesp, 6), 15)
        Printer.CurrentX = 8
        Printer.Print sTemp;
    
        sTemp = .TextMatrix(nDesp, 7)
        Printer.CurrentX = 11
        Printer.Print sTemp;
        
        
        sTemp = .TextMatrix(nDesp, 8)
        Printer.CurrentX = 13.2
        Printer.Print sTemp;
        
        
        aux = Right("00,000.00", Len(Format(.TextMatrix(nDesp, 9), "##,##0.00")))
        Printer.CurrentX = 14.6 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
        Printer.Print Format(.TextMatrix(nDesp, 9), "#,##0.00");

        
        
        
        
        
        sTemp = .TextMatrix(nDesp, 10)
        Printer.CurrentX = 16
        Printer.Print sTemp;
        
        
        
        sTemp = .TextMatrix(nDesp, 11)
        Printer.CurrentX = 17.8
        Printer.Print sTemp;
        
        
        sTemp = Left$(.TextMatrix(nDesp, 13), 40)
        Printer.CurrentX = 19.5
        Printer.Print sTemp
        
        If Printer.CurrentY > (Printer.ScaleHeight - 2) Then
            lPrintHeader = True
            Printer.NewPage
            Encabpendiente
            lPrintHeader = False
        End If

        
    
    
        'If (Printer.Height - (Printer.CurrentY * 567)) <= 10 Then
        '    lPrintHeader = True
        '    Printer.NewPage
        '    Encabpendiente
        '    lPrintHeader = False
        'End If

    
    
    
    
    
    Next nDesp

End With

Printer.Print
Printer.CurrentX = 0
Printer.Print Repite("=", 180)

Printer.EndDoc


End Sub



Private Sub Encabpendiente()

    Dim sTemp As String

    Printer.PaperSize = vbPRPSA4
    Printer.ScaleMode = vbCentimeters
    
    
    Printer.Orientation = 2
    
    Printer.Font.Underline = False
    


    Printer.FontName = "Times New Roman"
    Printer.FontSize = 12

    

    Printer.FontSize = 12
    Printer.FontBold = True
    Printer.CurrentY = 0
    Printer.CurrentX = 0
    Printer.Print "Registro de cheques"

    
    Printer.CurrentX = 26
    Printer.CurrentY = 0
    Printer.Print "Página Nº " & Printer.Page
    
    
    'Printer.FontSize = 11
    'Printer.FontBold = False
    'Printer.CurrentY = 3
    'Printer.CurrentX = 1
    'Printer.Print FormInsumo.LabCodigo.Caption & " - " & FormInsumo.LabDesc.Caption


    
    
    '.Col = 0: .Text = ""
    '.Col = 1: .Text = "Orden Nº"
    '.Col = 2: .Text = "Recibo Nº"
    '.Col = 3: .Text = "F.Entrada"
    '.Col = 4: .Text = "Endosante"
    '.Col = 5: .Text = "Banco"
    '.Col = 6: .Text = "Nº Cheque"
    '.Col = 7: .Text = "Importe"
    '.Col = 8: .Text = "F.Cheque"
    '.Col = 9: .Text = "F.Diferida"
    '.Col = 10: .Text = "Dest-F.Salida"
    '.Col = 11: .Text = "Destino"
    
    Printer.CurrentY = Printer.CurrentY + 0.3
    
    Printer.FontBold = False
    Printer.FontSize = 8
    Printer.CurrentX = 0
    Printer.Print "Orden Nº";
    
    Printer.CurrentX = 1.7
    Printer.Print "Recibo";

    Printer.CurrentX = 2.7
    Printer.Print "F. Entrada";

    
    Printer.CurrentX = 4.2
    Printer.Print "Cliente";
    
    
    
    Printer.CurrentX = 8
    Printer.Print "Banco";

    
    Printer.CurrentX = 11
    Printer.Print "Nro de cheque";

    Printer.CurrentX = 14.5
    Printer.Print "Importe";
    
    
    
    Printer.CurrentX = 16
    Printer.Print "F. Cheque";
    
    
    Printer.CurrentX = 17.8
    Printer.Print "F. Diferida";
    
    
    Printer.CurrentX = 19.5
    Printer.Print "Estado actual"
    

    Printer.CurrentX = 0
    Printer.Print Repite("=", 180)

    
    
    
    Printer.CurrentY = Printer.CurrentY + 0.3
    
    
    

End Sub











Private Sub txtimporte_KeyPress(KeyAscii As Integer)

If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then

Else
    If KeyAscii = 13 Then
        KeyAscii = 0
        
        If IsNumeric(txtImporte.Text) = False Then
            MsgBox "Error de dato"
            Exit Sub
        End If
        
        Me.btnVer.SetFocus
        
    End If

End If


End Sub

Private Sub txtimporte_LostFocus()


        If IsNumeric(txtImporte.Text) = False Then
            'MsgBox "Error de dato"
            'Exit Sub
            txtImporte.Text = "0.00"
        End If



End Sub

Private Sub txtnrointerno_KeyPress(KeyAscii As Integer)
If InStr("0123456789" & Chr(8), Chr(KeyAscii)) = 0 Then KeyAscii = 0
End Sub



Private Function FechaToAAAAmmdd(fecha) As String
    FechaToAAAAmmdd = "'" & Format(Year(fecha), "0000") & Format(Month(fecha), "00") & Format(Day(fecha), "00") & "'"
End Function
