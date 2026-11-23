VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmextracto 
   Appearance      =   0  'Flat
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Extracto Bancario"
   ClientHeight    =   7380
   ClientLeft      =   4815
   ClientTop       =   2265
   ClientWidth     =   10770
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
   ScaleHeight     =   7380
   ScaleWidth      =   10770
   Begin VB.CommandButton btnbusqquitarmedico 
      Height          =   285
      Left            =   5640
      Picture         =   "Extracto.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   960
      Width           =   375
   End
   Begin VB.CommandButton btnbusqaddmedico 
      Caption         =   "...."
      Height          =   285
      Left            =   5280
      TabIndex        =   8
      Top             =   960
      Width           =   375
   End
   Begin VB.TextBox TextFechaDesde 
      Height          =   285
      Left            =   240
      TabIndex        =   5
      Top             =   360
      Width           =   1155
   End
   Begin VB.TextBox TextFechaHasta 
      Height          =   285
      Left            =   1560
      TabIndex        =   4
      Top             =   360
      Width           =   1155
   End
   Begin MSFlexGridLib.MSFlexGrid grdctacte 
      Height          =   5775
      Left            =   240
      TabIndex        =   3
      Top             =   1320
      Width           =   10455
      _ExtentX        =   18441
      _ExtentY        =   10186
      _Version        =   393216
   End
   Begin VB.CommandButton btnCancel 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Cancel          =   -1  'True
      Caption         =   "Cerrar"
      Height          =   375
      Left            =   9480
      TabIndex        =   2
      Top             =   840
      Width           =   1215
   End
   Begin VB.CommandButton btnGo 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Ver extracto"
      Default         =   -1  'True
      Height          =   375
      Left            =   9480
      TabIndex        =   1
      Top             =   360
      Width           =   1215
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
      TabIndex        =   12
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
      TabIndex        =   11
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
      TabIndex        =   10
      Top             =   240
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Desde"
      Height          =   255
      Left            =   240
      TabIndex        =   7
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
      TabIndex        =   6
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

Private Sub btnbusqaddmedico_Click()
frmBUS_BCOCUENTA.lblDestino.Caption = "ExtractoBCO"
frmBUS_BCOCUENTA.Show vbModal
End Sub

Private Sub btnCancel_Click()
Unload Me
End Sub

Private Sub btnGo_Click()
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim sql As String
Dim Saldo As Currency
Dim Importe As Currency

If IsDate(TextFechaDesde.Text) And IsDate(TextFechaHasta.Text) Then
    Saldo = 0
    grdctacte.Rows = 1
    
    sql = ""
    
    sql = " SELECT OperacionesBancarias.FechaOperacion, OperacionesBancarias.NroCheque, OperacionesBancarias.DepExt, OperacionesBancarias.ImpCheque, OperacionesBancarias.ImpEfectivo " & _
          ", OperacionesBancarias.BancoOperacion, OperacionesBancarias.IDbco, altas_de_datos.NUMERO, OperacionesBancarias.idop,  OperacionesBancarias.NroBoleta ,  Ctacte.NroCompbte " & _
          " FROM (OperacionesBancarias LEFT JOIN altas_de_datos ON OperacionesBancarias.idop = altas_de_datos.ID) LEFT JOIN Ctacte ON OperacionesBancarias.idop = Ctacte.id " & _
          " WHERE (((OperacionesBancarias.FechaOperacion) Between  '" & Format(TextFechaDesde.Text, "yyyymmdd") & "' and '" & Format(TextFechaHasta.Text, "yyyymmdd") & "') " & _
          " AND ((OperacionesBancarias.IDbco)=  " & Me.idbanco.Caption & ")) " & _
          " ORDER BY OperacionesBancarias.FechaOperacion "
    
    rs.Open sql, conn, adLockOptimistic
    If (rs.BOF And rs.EOF) = False Then
        rs.MoveFirst
        Do While Not rs.EOF
            Importe = 0
            grdctacte.Rows = grdctacte.Rows + 1
            grdctacte.Row = grdctacte.Rows - 1
            grdctacte.TextMatrix(grdctacte.Row, 1) = rs!FechaOperacion
            
            If rs!DepExt = "DE" Then
                grdctacte.TextMatrix(grdctacte.Row, 2) = "Deposito"
                Importe = NumSegBas(rs!ImpCheque) + NumSegBas(rs!ImpEfectivo)
                Saldo = Saldo + Importe
                grdctacte.TextMatrix(grdctacte.Row, 3) = Format(Importe, fmtIMPORTE2)
                grdctacte.TextMatrix(grdctacte.Row, 4) = Format(0, fmtIMPORTE2)
            
            
            ElseIf rs!DepExt = "RC" Then
                
                grdctacte.TextMatrix(grdctacte.Row, 2) = "Acreditado por RC " & rs!nrocompbte
                Importe = NumSeguro(rs!ImpCheque) + rs!ImpEfectivo
                Saldo = Saldo + Importe
                grdctacte.TextMatrix(grdctacte.Row, 3) = Format(Importe, fmtIMPORTE2)
                grdctacte.TextMatrix(grdctacte.Row, 4) = Format(0, fmtIMPORTE2)
                
                
            
            Else
                If rs!DepExt = "Ex" Then
                    grdctacte.TextMatrix(grdctacte.Row, 2) = "Extracción " & " " & rs!nroboleta
                ElseIf rs!DepExt = "G" Then
                    grdctacte.TextMatrix(grdctacte.Row, 2) = "Gto.Bancario"
                ElseIf rs!DepExt = "OP" Then
                    
                    If IsNull(rs!NroCheque) Then
                        grdctacte.TextMatrix(grdctacte.Row, 2) = "Debitado por OP.  " & rs!Numero
                    Else
                        grdctacte.TextMatrix(grdctacte.Row, 2) = "Ch.Propio " & rs!NroCheque & " OP Nro " & rs!Numero
                    End If
                    
                End If
                
                Importe = NumSegBas(rs!ImpCheque) + NumSegBas(rs!ImpEfectivo)
                
                
                Saldo = Saldo - Importe
                grdctacte.TextMatrix(grdctacte.Row, 3) = Format(0, fmtIMPORTE2)
                grdctacte.TextMatrix(grdctacte.Row, 4) = Format(Importe, fmtIMPORTE2)
            End If
            grdctacte.TextMatrix(grdctacte.Row, 5) = Format(Saldo, fmtIMPORTE2)
            rs.MoveNext
        Loop
    End If
    rs.Close

End If
End Sub



Private Sub SeteoGrilla()
With grdctacte
    .Cols = 6
    .Rows = 1
    .ColWidth(0) = 30
    .ColWidth(1) = 1300
    .ColWidth(2) = 3300
    .ColWidth(3) = 1300
    .ColWidth(4) = 1300
    .ColWidth(5) = 1300
    

    .ColAlignment(1) = 0
    .ColAlignment(2) = 1
    .ColAlignment(3) = 7
    .ColAlignment(4) = 7
    .ColAlignment(5) = 7

    .Row = 0
    .Col = 1
    .Text = "Fecha"
    
    .Col = 2
    .Text = "Concepto"

    .Col = 3
    .Text = "Debe"
    
    .Col = 4
    .Text = "Haber"

    .Col = 5
    .Text = "Saldo"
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



Private Function NumSeguro(ByVal v As Variant) As Double
    NumSeguro = 0
    If IsNumeric(v) Then NumSeguro = CDbl(v)
End Function

