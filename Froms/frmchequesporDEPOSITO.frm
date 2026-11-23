VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmchequesporDEPOSITO 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cheques por depositos"
   ClientHeight    =   5595
   ClientLeft      =   2565
   ClientTop       =   4230
   ClientWidth     =   11250
   Icon            =   "frmchequesporDEPOSITO.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5595
   ScaleWidth      =   11250
   Begin VB.CommandButton Command2 
      BackColor       =   &H80000005&
      Caption         =   "&Registro de cheques"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   120
      TabIndex        =   4
      Top             =   4920
      Width           =   1215
   End
   Begin VB.TextBox TextACobrar 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00C0FFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   480
      Left            =   7200
      Locked          =   -1  'True
      TabIndex        =   2
      Text            =   "0.00"
      Top             =   4920
      Width           =   2775
   End
   Begin VB.CommandButton btnSalir 
      Cancel          =   -1  'True
      Caption         =   "Salir"
      Height          =   735
      Left            =   10080
      Picture         =   "frmchequesporDEPOSITO.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Sale de la consulta de Stock"
      Top             =   4800
      Width           =   1095
   End
   Begin MSFlexGridLib.MSFlexGrid grdctacte 
      Height          =   4695
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   11055
      _ExtentX        =   19500
      _ExtentY        =   8281
      _Version        =   393216
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Total:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000C0&
      Height          =   435
      Left            =   6000
      TabIndex        =   3
      Top             =   4920
      Width           =   1125
   End
End
Attribute VB_Name = "frmchequesporDEPOSITO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Dim conn As New ADODB.Connection










Private Sub btnSalir_Click()

Unload Me

End Sub

Private Sub Command2_Click()

frmCheques.Show vbModal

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


Call CenterWin(Me)
Call SeteoGrilla
Call mostrarcheques







    Call PieDeFormulario(Me)
End Sub

Private Sub Form_Unload(Cancel As Integer)

    On Error Resume Next
    conn.Close

End Sub







Private Sub SeteoGrilla()

Dim s As Integer

With grdctacte
    .Cols = 6
    .Rows = 1
    .ColWidth(0) = 30
    .ColWidth(1) = 1300
    .ColWidth(2) = 2500
    .ColWidth(3) = 1100
    .ColWidth(4) = 1500
    .ColWidth(5) = 1500
    

    .ColAlignment(1) = 1
    .ColAlignment(2) = 1
    .ColAlignment(3) = 1
    .ColAlignment(4) = 1
    .ColAlignment(5) = 7

    .Row = 0
    
    .Col = 1
    .Text = "Fecha"
    
    .Col = 2
    .Text = "Nro de cheque"
    
    .Col = 3
    .Text = "Nro Interno"
    
    .Col = 4
    .Text = "Banco"
    
    .Col = 5
    .Text = "Importe"

    '.Col = 5
    '.Text = ""
    
    
    For s = 0 To 5
        .Row = 0
        .Col = s
        .CellFontBold = True
        .CellBackColor = vbCyan
    Next s

    
    
    
    
    
End With
End Sub



Private Function mostrarcheques()


Dim indice As Integer

Dim sql As String
Dim i As Integer

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim fecha As Date
Dim nroboleta As String
Dim idbcoo As Long
Dim idctabco As Long

Dim stotal As Double

stotal = 0




With frmdepositos
    
    If .grdbusqueda.Rows - 1 = 0 Then
        Exit Function
    End If
    
    
    fecha = Format(.grdbusqueda.TextMatrix(.grdbusqueda.RowSel, 2), "mm/dd/yyyy")
    nroboleta = .grdbusqueda.TextMatrix(.grdbusqueda.RowSel, 5)
    idbcoo = CLng(.grdbusqueda.TextMatrix(.grdbusqueda.RowSel, 9))
    idctabco = CLng(.grdbusqueda.TextMatrix(.grdbusqueda.RowSel, 10))
End With

'sql = sql & " and fecha=#" & CVDate(Fecha) & "#"

sql = " SELECT OperacionesBancarias.id, OperacionesBancarias.idop, OperacionesBancarias.DepExt, OperacionesBancarias.FechaOperacion, OperacionesBancarias.BancoOperacion, OperacionesBancarias.Cuenta, OperacionesBancarias.NroBoleta, OperacionesBancarias.NroCheque, OperacionesBancarias.FechaCheque, OperacionesBancarias.FechaPagDif, OperacionesBancarias.BancoCheque, OperacionesBancarias.ImpCheque, OperacionesBancarias.ImpEfectivo, OperacionesBancarias.IDbco, OperacionesBancarias.IDcta , OperacionesBancarias.NroInterno " & _
      " From OperacionesBancarias " & _
      " Where (((OperacionesBancarias.DepExt) = 'DE') And ((OperacionesBancarias.FechaOperacion) = '" & Format(fecha, "yyyymmdd") & "') And ((OperacionesBancarias.NroBoleta) = '" & nroboleta & "' ) And ((OperacionesBancarias.NroCheque) Is Not Null) And ((OperacionesBancarias.IDbco) = " & idbcoo & "  ) And ((OperacionesBancarias.IDcta) =  " & idctabco & "  )) " & _
      " ORDER BY OperacionesBancarias.id "


rs.Open sql, conn, adLockOptimistic
If (rs.BOF And rs.EOF) = False Then
    rs.MoveFirst
    Do While Not rs.EOF
        grdctacte.AddItem "" & vbTab & ""
        grdctacte.TextMatrix(Me.grdctacte.Rows - 1, 1) = rs.Fields!FechaCheque
        grdctacte.TextMatrix(Me.grdctacte.Rows - 1, 2) = rs.Fields!NroCheque
        grdctacte.TextMatrix(Me.grdctacte.Rows - 1, 3) = IIf(IsNull(rs.Fields!NroInterno), 0, rs.Fields!NroInterno)
        grdctacte.TextMatrix(Me.grdctacte.Rows - 1, 4) = rs.Fields!BancoCheque
        grdctacte.TextMatrix(Me.grdctacte.Rows - 1, 5) = Format(rs.Fields!ImpCheque, fmtIMPORTE2)
        
        stotal = stotal + rs.Fields!ImpCheque
        
        rs.MoveNext
    Loop
End If
rs.Close

Me.TextACobrar.Text = Format(stotal, fmtIMPORTE2)



End Function











