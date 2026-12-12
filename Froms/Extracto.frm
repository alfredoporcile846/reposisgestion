VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmextracto 
   Appearance      =   0  'Flat
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Extracto Bancario"
   ClientHeight    =   8730
   ClientLeft      =   4815
   ClientTop       =   2265
   ClientWidth     =   14970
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
   Icon            =   "Extracto.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   8730
   ScaleWidth      =   14970
   Begin VB.ComboBox cboSentido 
      Height          =   315
      Left            =   6200
      Style           =   2  'Dropdown List
      TabIndex        =   13
      Top             =   925
      Width           =   2850
   End
   Begin VB.CommandButton btnbusqquitarmedico 
      Height          =   285
      Left            =   5640
      Picture         =   "Extracto.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   960
      Width           =   375
   End
   Begin VB.CommandButton btnbusqaddmedico 
      Caption         =   "...."
      Height          =   285
      Left            =   5280
      TabIndex        =   7
      Top             =   960
      Width           =   375
   End
   Begin VB.TextBox TextFechaDesde 
      Height          =   285
      Left            =   240
      TabIndex        =   4
      Top             =   360
      Width           =   1155
   End
   Begin VB.TextBox TextFechaHasta 
      Height          =   285
      Left            =   1560
      TabIndex        =   3
      Top             =   360
      Width           =   1155
   End
   Begin VB.CommandButton btnCancel 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Cancel          =   -1  'True
      Caption         =   "Cerrar"
      Height          =   375
      Left            =   11880
      TabIndex        =   2
      Top             =   720
      Width           =   1215
   End
   Begin VB.CommandButton btnGo 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Ver extracto"
      Default         =   -1  'True
      Height          =   375
      Left            =   11880
      TabIndex        =   1
      Top             =   240
      Width           =   1215
   End
   Begin MSFlexGridLib.MSFlexGrid grdctacte 
      Height          =   6375
      Left            =   240
      TabIndex        =   14
      Top             =   1320
      Width           =   14640
      _ExtentX        =   25823
      _ExtentY        =   11245
      _Version        =   393216
      FixedCols       =   0
      BackColorBkg    =   16777215
      AllowBigSelection=   0   'False
      AllowUserResizing=   1
   End
   Begin VB.Label lblResumen 
      Height          =   465
      Left            =   240
      TabIndex        =   12
      Top             =   8040
      Width           =   10455
   End
   Begin VB.Label lbldetallebancocuenta 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   240
      TabIndex        =   11
      Top             =   960
      Width           =   5055
   End
   Begin VB.Label idctabanco 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   6600
      TabIndex        =   10
      Top             =   600
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Label idbanco 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   6600
      TabIndex        =   9
      Top             =   240
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Desde"
      Height          =   255
      Left            =   240
      TabIndex        =   6
      Top             =   120
      Width           =   1455
   End
   Begin VB.Label Label2 
      Appearance      =   0  'Flat
      BackColor       =   &H00808080&
      BackStyle       =   0  'Transparent
      Caption         =   "Hasta"
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   1560
      TabIndex        =   5
      Top             =   120
      Width           =   1455
   End
   Begin VB.Label EtiBancos 
      Appearance      =   0  'Flat
      Caption         =   "Bancos & cuenta "
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   240
      TabIndex        =   0
      Top             =   720
      Width           =   2175
   End
End
Attribute VB_Name = "frmextracto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim conn As New ADODB.Connection
Private flatoConsulta As Long

Private Sub btnbusqaddmedico_Click()
frmBUS_BCOCUENTA.lblDestino.Caption = "ExtractoBCO"
frmBUS_BCOCUENTA.Show vbModal
End Sub

Private Sub btnCancel_Click()
Unload Me
End Sub

Private Sub btnGo_Click()
    Dim cmd As ADODB.Command
    Dim rs As ADODB.Recordset
    Dim Fila As Long
    Dim desde As Date, hasta As Date
    Dim Mostrar As Boolean
    Dim inconsistencias As Long

    On Error GoTo ErrorConsulta
    grdctacte.Rows = 1
    lblResumen.Caption = ""
    desde = DateValue(TextFechaDesde.Text)
    hasta = DateValue(TextFechaHasta.Text)
    If desde > hasta Then Err.Raise 5, , "La fecha desde debe ser anterior o igual a la fecha hasta."
    If CLng(idbanco.Caption) <= 0 Or CLng(idctabanco.Caption) <= 0 Then
        Err.Raise 5, , "Seleccione una cuenta bancaria."
    End If

    Set cmd = New ADODB.Command
    Set cmd.ActiveConnection = conn
    cmd.CommandType = adCmdStoredProc
    cmd.CommandText = "dbo.sp_Bancos_Extracto"
    cmd.Parameters.Append cmd.CreateParameter("@Banco", adInteger, adParamInput, , CLng(idbanco.Caption))
    cmd.Parameters.Append cmd.CreateParameter("@Cuenta", adInteger, adParamInput, , CLng(idctabanco.Caption))
    cmd.Parameters.Append cmd.CreateParameter("@Flato", adInteger, adParamInput, , flatoConsulta)
    cmd.Parameters.Append cmd.CreateParameter("@Desde", adDBDate, adParamInput, , desde)
    cmd.Parameters.Append cmd.CreateParameter("@Hasta", adDBDate, adParamInput, , hasta)
    Set rs = cmd.Execute

    ' Los totales y saldos corresponden al periodo completo, incluso al filtrar la grilla.
    lblResumen.Caption = "Anterior: " & Dinero(rs!SaldoAnterior) & " | Ingresos: " & Dinero(rs!Ingresos) & _
        " | Egresos: " & Dinero(rs!Egresos) & " | Acreditado: " & Dinero(rs!SaldoFinal) & _
        vbCrLf & "Pendientes al cierre: " & Dinero(rs!Pendientes) & _
        " | Saldo proyectado (estimado): " & Dinero(rs!Proyectado)
    inconsistencias = rs!inconsistencias
    If inconsistencias > 0 Then
        lblResumen.Caption = lblResumen.Caption & " | Inconsistencias: " & inconsistencias
    End If
    grdctacte.Rows = 2
    grdctacte.TextMatrix(1, 1) = Format$(desde, "dd/mm/yyyy")
    grdctacte.TextMatrix(1, 2) = "Saldo anterior"
    grdctacte.TextMatrix(1, 8) = Dinero(rs!SaldoAnterior)

    Set rs = rs.NextRecordset
    Do Until rs.EOF
        Mostrar = True
        If Not IsNull(rs!Debe) Then
            Select Case cboSentido.ListIndex
                Case 1: Mostrar = (rs!Debe <> 0)
                Case 2: Mostrar = (rs!Haber <> 0)
            End Select
        End If
        If Mostrar Then
            Fila = grdctacte.Rows
            grdctacte.Rows = Fila + 1
            grdctacte.TextMatrix(Fila, 1) = Format$(rs!FechaOperacion, "dd/mm/yyyy")
            grdctacte.TextMatrix(Fila, 2) = TextoExtracto(rs!Concepto)
            grdctacte.TextMatrix(Fila, 3) = TextoExtracto(rs!comprobante)
            grdctacte.TextMatrix(Fila, 4) = TextoExtracto(rs!detalle)
            grdctacte.TextMatrix(Fila, 5) = TextoExtracto(rs!referencia)
            If Not IsNull(rs!Debe) Then
                If rs!Debe <> 0 Then grdctacte.TextMatrix(Fila, 6) = Dinero(rs!Debe)
                If rs!Haber <> 0 Then grdctacte.TextMatrix(Fila, 7) = Dinero(rs!Haber)
            End If
            grdctacte.TextMatrix(Fila, 8) = Dinero(rs!saldo)
            grdctacte.TextMatrix(Fila, 9) = TextoExtracto(rs!tipoComprobante)
            grdctacte.TextMatrix(Fila, 10) = TextoExtracto(rs!idcomprobante)
        End If
        rs.MoveNext
    Loop
    rs.Close
    Exit Sub

ErrorConsulta:
    grdctacte.Rows = 1
    lblResumen.Caption = ""
    MsgBox Err.Description, vbExclamation, "Extracto bancario"
End Sub

Private Sub grdctacte_DblClick()
    Dim Fila As Long, idcomprobante As String
    Fila = grdctacte.Row
    If Fila <= 1 Then Exit Sub
    idcomprobante = grdctacte.TextMatrix(Fila, 10)
    If Len(idcomprobante) = 0 Then
        MsgBox "El movimiento no tiene un comprobante verificable.", vbInformation
        Exit Sub
    End If
    MostrarComprobanteFinanciero conn, grdctacte.TextMatrix(Fila, 9), CLng(idcomprobante), flatoConsulta
End Sub

Private Function TextoExtracto(ByVal valor As Variant) As String
    If Not IsNull(valor) Then TextoExtracto = CStr(valor)
End Function

Private Function Dinero(ByVal valor As Variant) As String
    If IsNull(valor) Then
        Dinero = "Sin determinar"
    Else
        Dinero = Format$(valor, fmtIMPORTE2)
    End If
End Function

Private Sub btnbusqquitarmedico_Click()
    idbanco.Caption = "0"
    idctabanco.Caption = "0"
    lbldetallebancocuenta.Caption = ""
    grdctacte.Rows = 1
    lblResumen.Caption = ""
End Sub

Private Sub SeteoGrilla()
    Dim titulos As Variant, anchos As Variant
    Dim i As Long
    titulos = Array("", "Fecha", "Concepto", "Comprobante", "Detalle", "Referencia", "Debe", "Haber", "Saldo")
    anchos = Array(40, 1150, 2900, 1850, 2000, 1500, 1400, 1400, 1600)
    With grdctacte
        .Cols = 11
        .ColWidth(9) = 0
        .ColWidth(10) = 0
        .Rows = 1
        For i = 0 To UBound(titulos)
            .ColWidth(i) = anchos(i)
            .TextMatrix(0, i) = titulos(i)
            If i >= 6 Then .ColAlignment(i) = 7
        Next
    End With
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

flatoConsulta = Principal.lblflato.BorderStyle
cboSentido.AddItem "Todos los movimientos"
cboSentido.AddItem "Solo ingresos"
cboSentido.AddItem "Solo egresos"
cboSentido.ListIndex = 0
Call SeteoGrilla
'Call LlenoBancos

TextFechaDesde.Text = "01/01/2002"
TextFechaHasta.Text = Format(Date, "dd/mm/yyyy")

Call CenterWin(Me)

    Call PieDeFormulario(Me)
End Sub

Private Sub Form_Unload(Cancel As Integer)

    On Error Resume Next
    conn.Close
End Sub

Private Sub TextFechaDesde_KeyPress(KeyAscii As Integer)
KeyAscii = fmtFecha(TextFechaDesde, KeyAscii)
End Sub

Private Sub TextFechaHasta_KeyPress(KeyAscii As Integer)
KeyAscii = fmtFecha(TextFechaHasta, KeyAscii)
End Sub
