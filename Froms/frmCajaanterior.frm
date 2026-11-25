VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmCajaPlanilla2 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Planilla de Caja"
   ClientHeight    =   11340
   ClientLeft      =   1515
   ClientTop       =   2430
   ClientWidth     =   13770
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   11340
   ScaleWidth      =   13770
   Begin VB.TextBox txtSaldoInical 
      Alignment       =   1  'Right Justify
      Height          =   315
      Left            =   240
      TabIndex        =   9
      Text            =   "0.00"
      Top             =   600
      Width           =   1455
   End
   Begin VB.CheckBox chkCajaChica 
      Caption         =   "Caja Chica"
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
      Left            =   240
      TabIndex        =   8
      Top             =   0
      Value           =   1  'Checked
      Width           =   1455
   End
   Begin VB.CommandButton btnSalir 
      Caption         =   "Salir"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   12600
      Picture         =   "frmCajaanterior.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   0
      Width           =   975
   End
   Begin VB.CommandButton btnImprimir 
      Caption         =   "&Imprimir"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   10680
      Picture         =   "frmCajaanterior.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   0
      Width           =   975
   End
   Begin MSFlexGridLib.MSFlexGrid Grd 
      Height          =   9375
      Left            =   120
      TabIndex        =   5
      Top             =   1080
      Width           =   13455
      _ExtentX        =   23733
      _ExtentY        =   16536
      _Version        =   393216
      Rows            =   3
      FixedCols       =   0
      RowHeightMin    =   285
      BackColorBkg    =   16777215
      MergeCells      =   1
      AllowUserResizing=   1
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.TextBox txtHasta 
      Height          =   315
      Left            =   3360
      TabIndex        =   2
      Top             =   600
      Width           =   1215
   End
   Begin VB.TextBox txtDesde 
      Height          =   315
      Left            =   2040
      TabIndex        =   0
      Top             =   600
      Width           =   1215
   End
   Begin VB.CommandButton cmdConsultar 
      Caption         =   "&Consultar"
      Default         =   -1  'True
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   11640
      Picture         =   "frmCajaanterior.frx":0884
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   0
      Width           =   975
   End
   Begin VB.Label lblflato 
      Height          =   495
      Left            =   0
      TabIndex        =   13
      Top             =   10800
      Width           =   1935
   End
   Begin VB.Label Label1 
      Caption         =   "Saldo Inicial"
      Height          =   195
      Left            =   240
      TabIndex        =   10
      Top             =   360
      Width           =   1260
   End
   Begin VB.Label Label2 
      BorderStyle     =   1  'Fixed Single
      Height          =   855
      Left            =   120
      TabIndex        =   12
      Top             =   60
      Width           =   1815
   End
   Begin VB.Label lblEstado 
      Alignment       =   1  'Right Justify
      Caption         =   "..."
      Height          =   255
      Left            =   2280
      TabIndex        =   6
      Top             =   11040
      Width           =   4095
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      Caption         =   "Hasta"
      Height          =   195
      Left            =   3360
      TabIndex        =   4
      Top             =   360
      Width           =   420
   End
   Begin VB.Label Label4 
      Caption         =   "Desde"
      Height          =   255
      Left            =   2040
      TabIndex        =   3
      Top             =   360
      Width           =   615
   End
End
Attribute VB_Name = "frmCajaPlanilla2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim lFirstActivate As Boolean
Dim lInProcces  As Boolean
Dim conn As New ADODB.Connection

Dim lPrintHeader As Boolean
Dim aTotales(1 To 4) As Currency
Dim aParcialesENT(1 To 4) As Currency
Dim aParcialesSAL(1 To 4) As Currency

Const KFECHA = "DD/MM/YYYY"
Const KNUMERO = "########0.00"


 Const TIPO_FC_A = 1
 Const TIPO_ND_A = 2
 Const TIPO_NC_A = 3
 
 
 Const TIPO_RC = 7
 
 Const TIPO_FC_B = 1
 Const TIPO_ND_B = 2
 Const TIPO_NC_B = 3
 
 Const TIPO_OP = 7
 
 
 'Const TIPO_RM = 4
 'Const TIPO_PRESU = 25
 'Const TIPO_RC_INT = 21
 'Const TIPO_OP_INT = 22

Dim nY As Long
Const cm = 567


Private Type tMovimiento
    FechaEfectiva As Date
    Origen As String
    NumeroComprobante As String
    Concepto As String
    MedioFinanciero As String
    Entrada As Currency
    Salida As Currency
    saldo As Currency
End Type

Private Type ttotal
    MedioFinanciero As String
    SaldoInicial As Currency
    Entradas As Currency
    Salidas As Currency
    SaldoFinal As Currency
End Type



Private Sub BtnImprimir_Click()
    Dim Fila As Long

    On Error GoTo ErrorImpresion
    Printer.Print "Caja Financiera - Movimientos registrados - Flato " & Principal.lblflato.BorderStyle
    Printer.Print
    For Fila = 1 To Grd.Rows - 1
        Printer.Print Grd.TextMatrix(Fila, 0) & " " & Grd.TextMatrix(Fila, 1) & " " & _
                      Grd.TextMatrix(Fila, 2) & " " & Grd.TextMatrix(Fila, 3)
        Printer.Print Grd.TextMatrix(Fila, 4) & "  Entrada: " & Grd.TextMatrix(Fila, 5) & _
                      "  Salida: " & Grd.TextMatrix(Fila, 6) & "  Saldo: " & Grd.TextMatrix(Fila, 7)
    Next Fila
    Printer.EndDoc
    Exit Sub

ErrorImpresion:
    MsgBox Err.Description, vbExclamation
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub chkCajaChica_Click()
    If Me.chkCajaChica.Value = 1 Then
        txtdesde.Text = Format(Now(), KFECHA)
        txthasta.Text = Format(Now(), KFECHA)
    End If
    'txtDesde.Enabled = (Me.chkCajaChica.Value = 0)
    'txtHasta.Enabled = (Me.chkCajaChica.Value = 0)
    txtSaldoInical.Enabled = False
End Sub

Private Sub cmdConsultar_Click()
    If Not IsDate(txtdesde.Text) Or Not IsDate(txthasta.Text) Then
        MsgBox "Ingrese dos fechas validas.", vbExclamation
        Exit Sub
    End If

    If DateValue(txtdesde.Text) > DateValue(txthasta.Text) Then
        MsgBox "La fecha inicial debe ser anterior o igual a la final.", vbExclamation
        Exit Sub
    End If

    cmdConsultar.Enabled = False
    'Call ConsultarMovimientos
    
    Call ConsultarMovimientosNEW
    
    cmdConsultar.Enabled = True
End Sub


Private Sub cmdimprimir_Click()
    
End Sub

Private Sub Form_Activate()
    If lFirstActivate Then
        lFirstActivate = False
        Call InitGrid
        txtdesde.Text = Format(Now(), KFECHA)  '"01/" & Format(Now(), "MM/YYYY")
        txthasta.Text = Format(Now(), KFECHA)
        txtdesde.TabIndex = 0
    End If
End Sub

Private Sub Form_Load()

If Principal.lblflato.BorderStyle = 0 Then
    Me.BackColor = &H8000000F
    conn.ConnectionString = Connect
Else
    Me.BackColor = &H80&
    conn.ConnectionString = Connect
End If
conn.Open
txtSaldoInical.Enabled = False
Me.Caption = "Caja Financiera - Flato " & Principal.lblflato.BorderStyle
Call CenterWin(Me)
lFirstActivate = True

    BtnImprimir.Enabled = False
    Call PieDeFormulario(Me)
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If lInProcces Then
        If MsgBox("Aun esta en proceso la peticion de pantalla" & Chr(13) & _
                   "Desea cancelarla y salir de la consulta...", vbYesNo + vbQuestion + vbDefaultButton2, kATENCION) = vbYes Then
            Cancel = False
        Else
            Cancel = True
        End If
    End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
    On Error Resume Next
    conn.Close
End Sub

Private Sub txtDesde_KeyPress(KeyAscii As Integer)
    KeyAscii = fmtFecha(txtdesde, KeyAscii)
End Sub

Private Sub txtHasta_KeyPress(KeyAscii As Integer)
    KeyAscii = fmtFecha(txthasta, KeyAscii)
End Sub

Sub InitGrid()
    With Grd
        .Clear
        .Rows = 2
        .FixedRows = 1
        .Cols = 8
        .MergeCells = 0
        .TextMatrix(0, 0) = "Fecha"
        .TextMatrix(0, 1) = "Origen"
        .TextMatrix(0, 2) = "Comprobante"
        .TextMatrix(0, 3) = "Concepto"
        .TextMatrix(0, 4) = "Medio"
        .TextMatrix(0, 5) = "Entrada"
        .TextMatrix(0, 6) = "Salida"
        .TextMatrix(0, 7) = "Saldo"
        .ColWidth(0) = 1300
        .ColWidth(1) = 1200
        .ColWidth(2) = 1600
        .ColWidth(3) = 2600
        .ColWidth(4) = 1800
        .ColWidth(5) = 1350
        .ColWidth(6) = 1350
        .ColWidth(7) = 1350
    End With
End Sub

Private Sub VerificarNumeroDeLineas(nDesp As Long)
    If nDesp >= Grd.Rows Then
        Grd.Rows = Grd.Rows + 100
        DoEvents
    End If
End Sub

Private Sub VerificarLineas(nLineas As Long)
    If nLineas >= Grd.Rows Then
        lblEstado.Caption = "Cargando movimientos " & Grd.Rows
        Grd.Rows = Grd.Rows + 100
        DoEvents
    End If
End Sub



Private Sub ConsultarMovimientos()
    Dim cmd As ADODB.Command
    Dim movimientos As ADODB.Recordset
    Dim totales As ADODB.Recordset
    Dim Fila As Long
    Dim mensaje As String
    Dim Entradas As Currency, Salidas As Currency, SaldoFinal As Currency

    On Error GoTo ErrorConsulta
    lInProcces = True
    MousePointer = vbHourglass
    lblEstado.Caption = "Consultando movimientos registrados..."
    BtnImprimir.Enabled = False

    Call InitGrid
    'Call ResetTotales
    
    
    Set cmd = New ADODB.Command
    With cmd
        Set .ActiveConnection = conn
        .CommandType = adCmdStoredProc
        .CommandText = "dbo.sp_caja_financiera_consultar"
        .Parameters.Append .CreateParameter("@Desde", adDBDate, adParamInput, , DateValue(txtdesde.Text))
        .Parameters.Append .CreateParameter("@Hasta", adDBDate, adParamInput, , DateValue(txthasta.Text))
        .Parameters.Append .CreateParameter("@Flato", adInteger, adParamInput, , lblflato.BorderStyle)
        Set movimientos = .Execute
    End With
    Fila = 1
    Do Until movimientos.EOF
        If Grd.Rows <= Fila Then Grd.Rows = Fila + 1
        Grd.TextMatrix(Fila, 0) = Format(movimientos!FechaEfectiva, KFECHA)
        Grd.TextMatrix(Fila, 1) = movimientos!Origen
        Grd.TextMatrix(Fila, 2) = movimientos!NumeroComprobante
        Grd.TextMatrix(Fila, 3) = movimientos!Concepto
        Grd.TextMatrix(Fila, 4) = movimientos!MedioFinanciero
        Grd.TextMatrix(Fila, 5) = Format(movimientos!Entrada, fmtIMPORTE2)
        Grd.TextMatrix(Fila, 6) = Format(movimientos!Salida, fmtIMPORTE2)
        Grd.TextMatrix(Fila, 7) = Format(movimientos!saldo, fmtIMPORTE2)
        movimientos.MoveNext
        Fila = Fila + 1
    Loop
    
    Set totales = movimientos.NextRecordset
    Do Until totales.EOF
        Entradas = Entradas + CCur(totales!Entradas)
        Salidas = Salidas + CCur(totales!Salidas)
        SaldoFinal = SaldoFinal + CCur(totales!SaldoFinal)
        If Grd.Rows <= Fila Then Grd.Rows = Fila + 1
        Grd.TextMatrix(Fila, 3) = "Saldo inicial"
        Grd.TextMatrix(Fila, 4) = totales!MedioFinanciero
        Grd.TextMatrix(Fila, 7) = Format(totales!SaldoInicial, fmtIMPORTE2)
'        Fila = Fila + 1
'        Grd.Rows = Fila + 1
        
'        Grd.TextMatrix(Fila, 3) = "Totales del periodo"
'        Grd.TextMatrix(Fila, 4) = totales!MedioFinanciero
'        Grd.TextMatrix(Fila, 5) = Format(totales!entradas, fmtIMPORTE2)
'        Grd.TextMatrix(Fila, 6) = Format(totales!salidas, fmtIMPORTE2)
'        Grd.TextMatrix(Fila, 7) = Format(totales!saldoFinal, fmtIMPORTE2)
        totales.MoveNext
        Fila = Fila + 1
    Loop
 
    
    If Fila > 1 Then BtnImprimir.Enabled = True
     'lblEstado.Caption = "Movimientos registrados. Flato: " & lblflato.BorderStyle
    GoTo CerrarConsulta

ErrorConsulta:
    mensaje = Err.Description
    Call InitGrid
    lblEstado.Caption = "No se pudo consultar Caja."
    MsgBox mensaje, vbExclamation

CerrarConsulta:
    On Error Resume Next
    If Not totales Is Nothing Then
        If totales.State <> adStateClosed Then totales.Close
    End If
    If Not movimientos Is Nothing Then
        If movimientos.State <> adStateClosed Then movimientos.Close
    End If
    MousePointer = vbNormal
    lInProcces = False
End Sub

Private Sub txtSaldoInical_GotFocus()
    With Me.txtSaldoInical
        .SelStart = 0
        .SelLength = Len(.Text)
    End With
End Sub

Private Sub txtSaldoInical_LostFocus()
    With Me.txtSaldoInical
        .Text = Format(Val(.Text), KNUMERO)
    End With
End Sub

Function FechaToMMDDAAAA2(fecha, Optional lNumerales As Boolean = False) As String

    FechaToMMDDAAAA2 = IIf(lNumerales, "#", "") & _
                      Format(Month(fecha), "00") & "/" & _
                      Format(Day(fecha), "00") & "/" & _
                      Format(Year(fecha), "0000") & _
                      IIf(lNumerales, "#", "")
End Function

Private Sub PrintFooter()
    Printer.Line (cm, Printer.CurrentY + 0.2)-((19 * cm), Printer.CurrentY + 0.2)    ', "B"
End Sub

Private Sub ConsultarMovimientosNEW()

    Dim cmd As ADODB.Command
    Dim movimientos As ADODB.Recordset
    Dim totales As ADODB.Recordset

    Dim ArrMov() As tMovimiento
    Dim ArrTot() As ttotal

    Dim CantMov As Long
    Dim CantTot As Long

    Dim Fila As Long
    Dim i As Long

    Dim mensaje As String

    On Error GoTo ErrorConsulta

    lInProcces = True
    MousePointer = vbHourglass

    lblEstado.Caption = "Consultando movimientos registrados..."
    BtnImprimir.Enabled = False

    Call InitGrid
    'Call ResetTotales

    Set cmd = New ADODB.Command

    With cmd
        Set .ActiveConnection = conn
        .CommandType = adCmdStoredProc
        .CommandText = "dbo.sp_caja_financiera_consultar"

        .Parameters.Append .CreateParameter("@Desde", adDBDate, adParamInput, , DateValue(txtdesde.Text))
        .Parameters.Append .CreateParameter("@Hasta", adDBDate, adParamInput, , DateValue(txthasta.Text))
        .Parameters.Append .CreateParameter("@Flato", adInteger, adParamInput, , lblflato.BorderStyle)

        Set movimientos = .Execute
    End With

    '=========================
    'GUARDAR MOVIMIENTOS
    '=========================

    CantMov = -1

    Do Until movimientos.EOF

        CantMov = CantMov + 1

        ReDim Preserve ArrMov(CantMov)

        With ArrMov(CantMov)

            .FechaEfectiva = movimientos!FechaEfectiva
            .Origen = movimientos!Origen
            .NumeroComprobante = movimientos!NumeroComprobante
            .Concepto = movimientos!Concepto
            .MedioFinanciero = movimientos!MedioFinanciero
            .Entrada = NumSeguro(movimientos!Entrada)
            .Salida = NumSeguro(movimientos!Salida)
            .saldo = NumSeguro(movimientos!saldo)

        End With

        movimientos.MoveNext

    Loop

    '=========================
    'LEER TOTALES
    '=========================

    Set totales = movimientos.NextRecordset

    CantTot = -1

    Do Until totales.EOF

        CantTot = CantTot + 1

        ReDim Preserve ArrTot(CantTot)

        With ArrTot(CantTot)

            .MedioFinanciero = totales!MedioFinanciero
            .SaldoInicial = NumSeguro(totales!SaldoInicial)
            .Entradas = NumSeguro(totales!Entradas)
            .Salidas = NumSeguro(totales!Salidas)
            .SaldoFinal = NumSeguro(totales!SaldoFinal)

        End With

        totales.MoveNext

    Loop

    '=========================
    'CARGAR GRID
    '=========================

    Fila = 1

    'SALDOS INICIALES

    For i = 0 To CantTot

        If Grd.Rows <= Fila Then Grd.Rows = Fila + 1

        Grd.TextMatrix(Fila, 3) = "Saldo Inicial"
        Grd.TextMatrix(Fila, 4) = ArrTot(i).MedioFinanciero
        Grd.TextMatrix(Fila, 7) = Format(ArrTot(i).SaldoInicial, fmtIMPORTE2)

        Fila = Fila + 1

    Next i

    'MOVIMIENTOS

    For i = 0 To CantMov

        If Grd.Rows <= Fila Then Grd.Rows = Fila + 1

        Grd.TextMatrix(Fila, 0) = Format(ArrMov(i).FechaEfectiva, KFECHA)
        Grd.TextMatrix(Fila, 1) = ArrMov(i).Origen
        Grd.TextMatrix(Fila, 2) = ArrMov(i).NumeroComprobante
        Grd.TextMatrix(Fila, 3) = ArrMov(i).Concepto
        Grd.TextMatrix(Fila, 4) = ArrMov(i).MedioFinanciero
        Grd.TextMatrix(Fila, 5) = Format(ArrMov(i).Entrada, fmtIMPORTE2)
        Grd.TextMatrix(Fila, 6) = Format(ArrMov(i).Salida, fmtIMPORTE2)
        Grd.TextMatrix(Fila, 7) = Format(ArrMov(i).saldo, fmtIMPORTE2)

        Fila = Fila + 1

    Next i

    'TOTALES DEL PERIODO

    For i = 0 To CantTot

        If Grd.Rows <= Fila Then Grd.Rows = Fila + 1

        Grd.TextMatrix(Fila, 3) = "Totales del período"
        Grd.TextMatrix(Fila, 4) = ArrTot(i).MedioFinanciero
        Grd.TextMatrix(Fila, 5) = Format(ArrTot(i).Entradas, fmtIMPORTE2)
        Grd.TextMatrix(Fila, 6) = Format(ArrTot(i).Salidas, fmtIMPORTE2)
        Grd.TextMatrix(Fila, 7) = Format(ArrTot(i).SaldoFinal, fmtIMPORTE2)

        Fila = Fila + 1

    Next i

    BtnImprimir.Enabled = (Fila > 1)

    GoTo CerrarConsulta

ErrorConsulta:

    mensaje = Err.Description

    Call InitGrid

    lblEstado.Caption = "No se pudo consultar Caja."

    MsgBox mensaje, vbExclamation

CerrarConsulta:

    On Error Resume Next

    If Not totales Is Nothing Then
        If totales.State <> adStateClosed Then totales.Close
    End If

    If Not movimientos Is Nothing Then
        If movimientos.State <> adStateClosed Then movimientos.Close
    End If

    MousePointer = vbNormal

    lInProcces = False

End Sub



Private Function NumSeguro(ByVal v As Variant) As Double
    NumSeguro = 0
    If IsNumeric(v) Then NumSeguro = CDbl(v)
End Function
















Private Sub ConsultarMovimientosNEW2()

    Dim cmd As ADODB.Command
    Dim movimientos As ADODB.Recordset
    Dim totales As ADODB.Recordset

    Dim ArrMov() As tMovimiento
    Dim ArrTot() As ttotal

    Dim CantMov As Long
    Dim CantTot As Long

    Dim Fila As Long
    Dim i As Long

    Dim mensaje As String

    On Error GoTo ErrorConsulta

    lInProcces = True
    MousePointer = vbHourglass

    lblEstado.Caption = "Consultando movimientos registrados..."
    BtnImprimir.Enabled = False

    Call InitGrid
    'Call ResetTotales

    Set cmd = New ADODB.Command

    With cmd
        Set .ActiveConnection = conn
        .CommandType = adCmdStoredProc
        .CommandText = "dbo.sp_caja_financiera_consultar"

        .Parameters.Append .CreateParameter("@Desde", adDBDate, adParamInput, , DateValue(txtdesde.Text))
        .Parameters.Append .CreateParameter("@Hasta", adDBDate, adParamInput, , DateValue(txthasta.Text))
        .Parameters.Append .CreateParameter("@Flato", adInteger, adParamInput, , lblflato.BorderStyle)

        Set movimientos = .Execute
    End With

    '=========================
    'GUARDAR MOVIMIENTOS
    '=========================

    CantMov = -1

    Do Until movimientos.EOF

        CantMov = CantMov + 1

        ReDim Preserve ArrMov(CantMov)

        With ArrMov(CantMov)

            .FechaEfectiva = movimientos!FechaEfectiva
            .Origen = movimientos!Origen
            .NumeroComprobante = movimientos!NumeroComprobante
            .Concepto = movimientos!Concepto
            .MedioFinanciero = movimientos!MedioFinanciero
            .Entrada = NumSeguro(movimientos!Entrada)
            .Salida = NumSeguro(movimientos!Salida)
            .saldo = NumSeguro(movimientos!saldo)

        End With

        movimientos.MoveNext

    Loop

    '=========================
    'LEER TOTALES
    '=========================

    Set totales = movimientos.NextRecordset

    CantTot = -1

    Do Until totales.EOF

        CantTot = CantTot + 1

        ReDim Preserve ArrTot(CantTot)

        With ArrTot(CantTot)

            .MedioFinanciero = totales!MedioFinanciero
            .SaldoInicial = NumSeguro(totales!SaldoInicial)
            .Entradas = NumSeguro(totales!Entradas)
            .Salidas = NumSeguro(totales!Salidas)
            .SaldoFinal = NumSeguro(totales!SaldoFinal)

        End With

        totales.MoveNext

    Loop

    '=========================
    'CARGAR GRID
    '=========================

    Fila = 1

    'SALDOS INICIALES

    For i = 0 To CantTot

        If Grd.Rows <= Fila Then Grd.Rows = Fila + 1

        Grd.TextMatrix(Fila, 3) = "Saldo Inicial"
        Grd.TextMatrix(Fila, 4) = ArrTot(i).MedioFinanciero
        Grd.TextMatrix(Fila, 7) = Format(ArrTot(i).SaldoInicial, fmtIMPORTE2)

        Fila = Fila + 1

    Next i

    'MOVIMIENTOS

    For i = 0 To CantMov

        If Grd.Rows <= Fila Then Grd.Rows = Fila + 1

        Grd.TextMatrix(Fila, 0) = Format(ArrMov(i).FechaEfectiva, KFECHA)
        Grd.TextMatrix(Fila, 1) = ArrMov(i).Origen
        Grd.TextMatrix(Fila, 2) = ArrMov(i).NumeroComprobante
        Grd.TextMatrix(Fila, 3) = ArrMov(i).Concepto
        Grd.TextMatrix(Fila, 4) = ArrMov(i).MedioFinanciero
        Grd.TextMatrix(Fila, 5) = Format(ArrMov(i).Entrada, fmtIMPORTE2)
        Grd.TextMatrix(Fila, 6) = Format(ArrMov(i).Salida, fmtIMPORTE2)
        Grd.TextMatrix(Fila, 7) = Format(ArrMov(i).saldo, fmtIMPORTE2)

        Fila = Fila + 1

    Next i

    'TOTALES DEL PERIODO

    For i = 0 To CantTot

        If Grd.Rows <= Fila Then Grd.Rows = Fila + 1

        Grd.TextMatrix(Fila, 3) = "Totales del período"
        Grd.TextMatrix(Fila, 4) = ArrTot(i).MedioFinanciero
        Grd.TextMatrix(Fila, 5) = Format(ArrTot(i).Entradas, fmtIMPORTE2)
        Grd.TextMatrix(Fila, 6) = Format(ArrTot(i).Salidas, fmtIMPORTE2)
        Grd.TextMatrix(Fila, 7) = Format(ArrTot(i).SaldoFinal, fmtIMPORTE2)

        Fila = Fila + 1

    Next i

    BtnImprimir.Enabled = (Fila > 1)

    GoTo CerrarConsulta

ErrorConsulta:

    mensaje = Err.Description

    Call InitGrid

    lblEstado.Caption = "No se pudo consultar Caja."

    MsgBox mensaje, vbExclamation

CerrarConsulta:

    On Error Resume Next

    If Not totales Is Nothing Then
        If totales.State <> adStateClosed Then totales.Close
    End If

    If Not movimientos Is Nothing Then
        If movimientos.State <> adStateClosed Then movimientos.Close
    End If

    MousePointer = vbNormal

    lInProcces = False

End Sub



