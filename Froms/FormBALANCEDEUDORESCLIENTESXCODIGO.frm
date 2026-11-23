VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form FormBALANCEDEUDORESCLIENTESXCODIGO 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Balance de Deudores x Codigo....."
   ClientHeight    =   8685
   ClientLeft      =   2235
   ClientTop       =   1515
   ClientWidth     =   9075
   Icon            =   "FormBALANCEDEUDORESCLIENTESXCODIGO.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8685
   ScaleWidth      =   9075
   Begin VB.CommandButton btnbusvendia 
      Caption         =   "Mostrar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   795
      Left            =   3120
      Picture         =   "FormBALANCEDEUDORESCLIENTESXCODIGO.frx":0442
      TabIndex        =   23
      Top             =   360
      Width           =   1275
   End
   Begin VB.CommandButton btnquitarvendedor 
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   14040
      TabIndex        =   22
      Top             =   2640
      Visible         =   0   'False
      Width           =   255
   End
   Begin VB.CommandButton btnaddvendedor 
      Height          =   300
      Left            =   13800
      Picture         =   "FormBALANCEDEUDORESCLIENTESXCODIGO.frx":0A3F
      Style           =   1  'Graphical
      TabIndex        =   15
      Top             =   2640
      Width           =   250
   End
   Begin VB.CommandButton btnquitar 
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   2640
      TabIndex        =   14
      Top             =   360
      Visible         =   0   'False
      Width           =   255
   End
   Begin VB.CommandButton btnadddia 
      Height          =   300
      Left            =   2400
      Picture         =   "FormBALANCEDEUDORESCLIENTESXCODIGO.frx":0D0B
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   360
      Width           =   250
   End
   Begin VB.CommandButton btnLimpiar 
      Caption         =   "&Limpiar"
      Height          =   795
      Left            =   5640
      Picture         =   "FormBALANCEDEUDORESCLIENTESXCODIGO.frx":0FD7
      Style           =   1  'Graphical
      TabIndex        =   12
      ToolTipText     =   "Limpia los combos para filtrar datos"
      Top             =   360
      Width           =   975
   End
   Begin VB.CheckBox chkconsaldo 
      Caption         =   "Mostrar sólo Clientes con movimientos "
      Height          =   255
      Left            =   9600
      TabIndex        =   11
      Top             =   840
      Visible         =   0   'False
      Width           =   3615
   End
   Begin VB.TextBox TextHasta 
      Height          =   285
      Left            =   9600
      TabIndex        =   9
      Top             =   120
      Visible         =   0   'False
      Width           =   1395
   End
   Begin VB.CommandButton btnCancelar 
      Caption         =   "Cerrar"
      Height          =   795
      Left            =   7800
      Picture         =   "FormBALANCEDEUDORESCLIENTESXCODIGO.frx":2225
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   360
      Width           =   1050
   End
   Begin VB.CommandButton cmdimprimir 
      Cancel          =   -1  'True
      Caption         =   "Imprimir"
      Height          =   795
      Left            =   6720
      Picture         =   "FormBALANCEDEUDORESCLIENTESXCODIGO.frx":236F
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   360
      Width           =   1035
   End
   Begin VB.CommandButton btnOk 
      Caption         =   "&Agregar por codigo"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   795
      Left            =   4440
      Picture         =   "FormBALANCEDEUDORESCLIENTESXCODIGO.frx":4069
      TabIndex        =   0
      Top             =   360
      Width           =   1155
   End
   Begin MSComctlLib.ProgressBar ProgressBar1 
      Height          =   255
      Left            =   0
      TabIndex        =   3
      Top             =   7200
      Width           =   2655
      _ExtentX        =   4683
      _ExtentY        =   450
      _Version        =   393216
      Appearance      =   1
   End
   Begin MSFlexGridLib.MSFlexGrid gridbalance 
      Height          =   5775
      Left            =   0
      TabIndex        =   4
      Top             =   1320
      Width           =   8895
      _ExtentX        =   15690
      _ExtentY        =   10186
      _Version        =   393216
      BackColorBkg    =   -2147483633
   End
   Begin VB.Label Label16 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Vendedor:"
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
      Left            =   0
      TabIndex        =   21
      Top             =   120
      Width           =   1095
   End
   Begin VB.Label lblVENDEDOR 
      BackColor       =   &H00FFFFFF&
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
      Height          =   315
      Left            =   0
      TabIndex        =   20
      Top             =   360
      Width           =   2415
   End
   Begin VB.Label LBLIDVENDEDOR 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   1200
      TabIndex        =   19
      Top             =   120
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Label Label21 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Dia:"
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
      Left            =   11400
      TabIndex        =   18
      Top             =   2400
      Width           =   435
   End
   Begin VB.Label iddia 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   12600
      TabIndex        =   17
      Top             =   2520
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Label lblnombdia 
      BackColor       =   &H00FFFFFF&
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
      Height          =   315
      Left            =   11400
      TabIndex        =   16
      Top             =   2640
      Width           =   2415
   End
   Begin VB.Label Label2 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Hasta Fecha:"
      ForeColor       =   &H80000008&
      Height          =   195
      Left            =   9720
      TabIndex        =   10
      Top             =   480
      Visible         =   0   'False
      Width           =   1155
   End
   Begin VB.Label Label1 
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Total"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   5760
      TabIndex        =   8
      Top             =   7320
      Width           =   855
   End
   Begin VB.Label etiTotal 
      Alignment       =   1  'Right Justify
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   6840
      TabIndex        =   7
      Top             =   7320
      Width           =   2055
   End
   Begin VB.Label lblclientes 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   0
      TabIndex        =   6
      Top             =   7440
      Width           =   3855
   End
   Begin VB.Label lblflato 
      Height          =   255
      Left            =   9600
      TabIndex        =   5
      Top             =   1320
      Width           =   1695
   End
End
Attribute VB_Name = "FormBALANCEDEUDORESCLIENTESXCODIGO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Option Explicit



Dim conn As New ADODB.Connection

Const formato = "#######,##0.00"


Dim clientes As Integer




Dim Y As Single


Private Sub btnadddia_Click()

OPIMPRIMIR = "Add_Ven_Balance"
frmBUS_Vendedores.Show vbModal

OPIMPRIMIR = ""


End Sub

Private Sub btnaddvendedor_Click()
OPIMPRIMIR = "Add_DIA_Balance"
frmBUS_Dias.Show vbModal
OPIMPRIMIR = ""
End Sub

Private Sub btnbusvendia_Click()








clientes = 0
EtiTotal.Caption = 0
Call SeteoGrilla
lblclientes.Caption = "Se cargaron " & clientes & " clientes"








Call CalcularXdiaXvendedor



End Sub

Private Sub btnCancelar_Click()
Unload Me
End Sub


Private Sub btnLimpiar_Click()




clientes = 0
EtiTotal.Caption = 0

Me.iddia.Caption = 0
Me.LBLIDVENDEDOR.Caption = 0
Me.lblnombdia.Caption = ""
Me.lblvendedor.Caption = ""

Call SeteoGrilla
TextHasta.Text = Format(Date, "dd/mm/yyyy")
chkconsaldo.Value = 0

lblclientes.Caption = "Se cargaron " & clientes & " clientes"




End Sub

Private Sub btnOk_Click()



'clientes = 0
'EtiTotal.Caption = 0
'Call SeteoGrilla
'lblclientes.Caption = "Se cargaron " & clientes & " clientes"



OPIMPRIMIR = "BALCTEXCOD"
frmBUSCLIENTES.Show vbModal







'Call CalcularSaldos




End Sub

Private Sub cmdimprimir_Click()
Dim i  As Integer
If gridbalance.Rows > 1 Then
Printer.PaperSize = vbPRPSA4
Printer.ScaleMode = vbCentimeters

Call Header

For i = 1 To gridbalance.Rows - 1
    With Printer
    If Printer.CurrentY > (Printer.ScaleHeight - 3) Then
        Printer.NewPage
        Call Header
    End If
         Y = Y + 0.4
        .Font.Size = 10
        '.CurrentX = 2
        '.CurrentY = Y
        'Printer.Print gridbalance.TextMatrix(i, 1)
        .CurrentX = 2
        .CurrentY = Y
        Printer.Print gridbalance.TextMatrix(i, 1)
        .CurrentX = 3.5
        .CurrentY = Y
        Printer.Print gridbalance.TextMatrix(i, 2)
        .CurrentX = 19 - Printer.TextWidth(gridbalance.TextMatrix(i, 3))
        .CurrentY = Y
        Printer.Print gridbalance.TextMatrix(i, 3)
        
        '.CurrentX = 14
        '.CurrentY = Y
        'Printer.Print gridbalance.TextMatrix(i, 6)
        '.CurrentX = 17
        '.CurrentY = Y
        'Printer.Print gridbalance.TextMatrix(i, 7)
    End With
Next i
Y = Y + 2
Printer.CurrentX = 2
Printer.CurrentY = Y
Printer.Print "Total: $"
Printer.CurrentX = 19 - Printer.TextWidth(EtiTotal.Caption)
Printer.CurrentY = Y
Printer.Print EtiTotal.Caption
Printer.EndDoc
End If
End Sub
Private Sub Header()

Y = 0
With Printer
    'encabezado
    .Font.Size = 14
    .CurrentX = 0.5
    .CurrentY = Y
    
    .FontBold = True
    'Printer.Print "Rectificadora Proton"
    Y = Y + 1
    .CurrentX = 17.5
    .CurrentY = Y
    .Font.Size = 8
    Printer.Print "Página: " & Printer.Page
    Y = Y + 1
    .Font.Size = 10
    .CurrentX = 1
    .CurrentY = Y
    .FontBold = True
    Printer.Print "Balance de Deudores hasta: " & TextHasta.Text
    'Y = Y + 1
    '.CurrentX = 0.5
    '.CurrentY = Y
    'Printer.Print "Cliente: " & cmbClienteInicial.Text
    Y = Y + 1
    .CurrentX = 0.5
    .CurrentY = Y
    .FontBold = True
   Printer.Line (0, Y)-(.ScaleWidth, Y)
    Y = Y + 0.5
    'cuerpo
    '.CurrentX = 2
    '.CurrentY = Y
    'Printer.Print "Fecha"
    .CurrentX = 2
    .CurrentY = Y
    Printer.Print "Codigo"
    .CurrentX = 3.5
    .CurrentY = Y
    Printer.Print "Cliente"
    .CurrentX = 18
    .CurrentY = Y
    Printer.Print "Saldo"
    '.CurrentX = 14
    '.CurrentY = Y
    'Printer.Print "Haber"
    '.CurrentX = 17
    '.CurrentY = Y
    ''Printer.Print "Saldo"
    Y = Y + 0.5
    Printer.Line (0, Y)-(.ScaleWidth, Y)
    Y = Y + 0.3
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


Call CenterWin(Me)
Call SeteoGrilla
TextHasta.Text = Format(Date, "dd/mm/yyyy")

chkconsaldo.Value = 0

Me.EtiTotal.Caption = 0


    Call PieDeFormulario(Me)
End Sub
Private Sub SeteoGrilla()
With gridbalance
    .Cols = 5
    .Rows = 1
    .ColWidth(0) = 100
    .ColWidth(1) = 1042
    .ColWidth(2) = 5000
    .ColWidth(3) = 1400
    .ColWidth(4) = 0
    .Row = 0
    .Col = 1
    .ColAlignment(1) = 6
    .Text = "Código"

    .Col = 2
    .ColAlignment(2) = 0
    .Text = "Nombre"
    
    .Col = 3
    .ColAlignment(3) = 6
    .Text = "Saldo"
End With
End Sub


Private Sub Form_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)
lblflato.Caption = ""
End Sub

Private Sub Form_Unload(Cancel As Integer)

    On Error Resume Next
    conn.Close


End Sub

Private Sub gridbalance_MouseUp(Button As Integer, Shift As Integer, x As Single, Y As Single)

With Me.gridbalance
      
    If .MouseRow <> 0 Then
       Exit Sub
    End If
      
    If .MouseCol = 3 Then
        Me.gridbalance.Col = 4
        Me.gridbalance.Sort = 4
    End If
      
    
    
    If .MouseCol = 2 Then
        Me.gridbalance.Col = 2
        Me.gridbalance.Sort = 7
    End If
    
    
End With



End Sub

Private Sub lblflato_Click()
If lblflato.BorderStyle = 0 Then
    lblflato.BorderStyle = 1
Else
    lblflato.BorderStyle = 0
End If
End Sub

Private Sub lblflato_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)
lblflato.Caption = "*"
End Sub

Private Sub TextHasta_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
    TextHasta.Text = Format(Date, "dd/mm/yyyy")
Else
    KeyAscii = fmtFecha(TextHasta, KeyAscii)
End If
End Sub

Public Sub CalcularSaldosxcliente(idcte As Long)

Dim sql As String


Dim rsCtaCte As New ADODB.Recordset
Set rsCtaCte = New ADODB.Recordset

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset


Dim rsClientes As New ADODB.Recordset
Set rsClientes = New ADODB.Recordset

Dim contador As Integer
Dim saldo As Currency
Dim Suma As Currency




Suma = 0
contador = 0


'gridbalance.Rows = 1

sql = " SELECT Clientes.id , Clientes.CodCli, Clientes.RazonSoc, Clientes.Activo " & _
      " From clientes " & _
      " Where (((clientes.Activo) = 1 ))  AND Clientes.id = " & idcte & " ORDER BY Clientes.RazonSoc "

rsClientes.Open sql, conn, adLockOptimistic
If (rsClientes.BOF And rsClientes.EOF) = False Then
    rsClientes.MoveLast
    ProgressBar1.Min = 0
    ProgressBar1.Max = rsClientes.RecordCount
    rsClientes.MoveFirst
    Do While Not rsClientes.EOF
        saldo = 0
        
        'sql = " SELECT CtaCte.ID, CtaCte.Codigo, CtaCte.Nombre, CtaCte.Fecha, CtaCte.CondVta, CtaCte.NroFactura, CtaCte.Letra, CtaCte.Total, CtaCte.Tipo, CtaCte.Anulado, CtaCte.flato " & _
              " From CtaCte " & _
              " WHERE (((CtaCte.Codigo)=" & rsClientes!CodCli & ") AND ((CtaCte.Fecha)<= #" & Format(TextHasta.Text, "mm/dd/yyyy") & "#) AND ((CtaCte.CondVta)='Cta.Cte.') AND ((CtaCte.Anulado)= false ))"

        
        
        sql = " SELECT SaldosIni.Id, SaldosIni.CP, SaldosIni.Idcp, SaldosIni.cod, SaldosIni.tipo, SaldosIni.fechaalta, SaldosIni.fechamod, SaldosIni.saldo " & _
              " From SaldosIni WHERE (((SaldosIni.CP)='C') AND ((SaldosIni.Idcp) =   " & rsClientes!Id & "  ))"

        rs.Open sql, conn, adLockOptimistic
        If (rs.EOF And rs.BOF) = False Then
            If rs.Fields!Tipo = "D" Then
                saldo = saldo + rs.Fields!saldo
            Else
                saldo = saldo - rs.Fields!saldo
            End If
        End If
        rs.Close
        
        
        
        
        'sql = " SELECT Ctacte.id, Ctacte.IDcliente, Ctacte.Codigo, Ctacte.Nombre, Ctacte.Fecha, Ctacte.CondVta, Ctacte.NroCompbte, Ctacte.Letra, Ctacte.Total, Ctacte.Tipo, Ctacte.Anulado, Ctacte.flato " & _
              " From Ctacte " & _
              " WHERE (((Ctacte.Codigo)= " & rsClientes!CodCli & "   ) AND ((Ctacte.Fecha)<= #" & Format(TextHasta.Text, "mm/dd/yyyy") & "# ) AND ((Ctacte.CondVta)='Cta.Cte.') AND ((Ctacte.Anulado)=False))"
        
        'rsCtaCte.Open sql, conn, adLockOptimistic
        'With rsCtaCte
        'If (rsCtaCte.BOF And rsCtaCte.EOF) = False Then
        '    rsCtaCte.MoveFirst
        '    Do While Not .EOF
        '        Select Case !Tipo
        '            Case 1, 2:
                        'If .Fields!Fecha < .Fields!FechaVto And Not Int(.Fields!impreci) = Int(.Fields!TotalCdesCtacte) Then
                        'saldo = saldo + !TotalCdesCtacte
                        'Else
        '                saldo = saldo + !total
                        'End If
        '            Case 3, 7:
        '                saldo = saldo - !total
        '        End Select
        '        .MoveNext
        '    Loop
        'End If
        'End With
        'rsCtaCte.Close
        
        
        
        
        
        sql = " SELECT Ctacte.IDcliente, Sum(IIf([ctacte].[tipo]=3 Or [ctacte].[tipo]=7,[ctacte].[total]*-1,[ctacte].[total])) AS TT " & _
            " From Ctacte " & _
            " Where (((Ctacte.Tipo) = 1 Or (Ctacte.Tipo) = 2 Or (Ctacte.Tipo) = 3) And ((Ctacte.Anulado) =  0 ) And ((Ctacte.flato) = 0) And ((Ctacte.Autorizado) = 1 )) Or (((Ctacte.Tipo) = 1 Or (Ctacte.Tipo) = 2 Or (Ctacte.Tipo) = 3 Or (Ctacte.Tipo) = 7) And ((Ctacte.Anulado) = 0 ) And ((Ctacte.flato) = 1)) Or (((Ctacte.Tipo) = 7) And ((Ctacte.Anulado) = 0 ) And ((Ctacte.flato) = 0)) " & _
            " GROUP BY Ctacte.IDcliente " & _
            " HAVING (((Ctacte.IDcliente)=  " & rsClientes!Id & "   )) OR (((Ctacte.IDcliente)=  " & rsClientes!Id & "  )) OR (((Ctacte.IDcliente)=   " & rsClientes!Id & "  ))  "
        
        
        rsCtaCte.Open sql, conn, adLockOptimistic
        With rsCtaCte
            If (rsCtaCte.BOF And rsCtaCte.EOF) = False Then
                saldo = .Fields!tt
            End If
        End With
        rsCtaCte.Close
        
        
        
        
        
        
        
        
        
        
        
        
        
        
        
        If chkconsaldo.Value = 1 Then
            If saldo <> 0 Then
                gridbalance.Rows = gridbalance.Rows + 1
                gridbalance.TextMatrix(gridbalance.Rows - 1, 1) = rsClientes!CodCli
                gridbalance.TextMatrix(gridbalance.Rows - 1, 2) = rsClientes!RazonSoc
                gridbalance.TextMatrix(gridbalance.Rows - 1, 3) = Format(saldo, formato)
                gridbalance.ColAlignment(3) = 7
                gridbalance.TextMatrix(gridbalance.Rows - 1, 4) = CStr(saldo)
                Suma = Suma + saldo
                saldo = 0
                'contador = contador + 1
                'ProgressBar1.Value = contador
                clientes = clientes + 1
            End If
        Else
            gridbalance.Rows = gridbalance.Rows + 1
            gridbalance.TextMatrix(gridbalance.Rows - 1, 1) = rsClientes!CodCli
            gridbalance.TextMatrix(gridbalance.Rows - 1, 2) = rsClientes!RazonSoc
            gridbalance.TextMatrix(gridbalance.Rows - 1, 3) = Format(saldo, formato)
            gridbalance.ColAlignment(3) = 7
            gridbalance.TextMatrix(gridbalance.Rows - 1, 4) = CStr(saldo)
            Suma = Suma + saldo
            saldo = 0
            'contador = contador + 1
            'ProgressBar1.Value = contador
            clientes = clientes + 1
        End If
        ProgressBar1.Value = contador
        contador = contador + 1
        rsClientes.MoveNext
    Loop
End If

EtiTotal.Caption = EtiTotal.Caption + Suma


Me.EtiTotal.Caption = Format(Me.EtiTotal.Caption, formato)


rsClientes.Close

ProgressBar1.Value = 0

lblclientes.Caption = "Se cargaron " & clientes & " clientes"

End Sub










Private Sub CalcularXdiaXvendedor()

Dim sql As String


Dim rsCtaCte As New ADODB.Recordset
Set rsCtaCte = New ADODB.Recordset

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset


Dim rsClientes As New ADODB.Recordset
Set rsClientes = New ADODB.Recordset

Dim contador As Integer
Dim saldo As Currency
Dim Suma As Currency




Suma = 0
contador = 0


'gridbalance.Rows = 1

'sql = " SELECT Clientes.id , Clientes.CodCli, Clientes.RazonSoc, Clientes.Activo " & _
      " From clientes " & _
      " Where (((clientes.Activo) = True))  AND Clientes.id = " & idcte & " ORDER BY Clientes.RazonSoc "






'sql = " SELECT Clientes.id, Clientes.CodCli, Clientes.RazonSoc, Clientes.Activo, Clientes.Vendedor, Clientes.DIA01 " & _
      " From clientes " & _
      " Where (((clientes.Activo) = True) And ((clientes.Vendedor) =  " & Me.LBLIDVENDEDOR.Caption & "   ) And ((clientes.DIA01) =  " & Me.iddia.Caption & "    )) " & _
      " ORDER BY Clientes.RazonSoc "








sql = " SELECT Clientes.id, Clientes.CodCli, Clientes.RazonSoc, Clientes.Activo, Clientes.Vendedor " & _
      " From clientes " & _
      " Where   clientes.Activo = 1  And  clientes.Vendedor =  " & Me.LBLIDVENDEDOR.Caption & _
      " ORDER BY Clientes.RazonSoc "






rsClientes.Open sql, conn, adLockOptimistic
If (rsClientes.BOF And rsClientes.EOF) = False Then
    rsClientes.MoveLast
    ProgressBar1.Min = 0
    ProgressBar1.Max = rsClientes.RecordCount
    rsClientes.MoveFirst
    Do While Not rsClientes.EOF
        saldo = 0
        
        'sql = " SELECT CtaCte.ID, CtaCte.Codigo, CtaCte.Nombre, CtaCte.Fecha, CtaCte.CondVta, CtaCte.NroFactura, CtaCte.Letra, CtaCte.Total, CtaCte.Tipo, CtaCte.Anulado, CtaCte.flato " & _
              " From CtaCte " & _
              " WHERE (((CtaCte.Codigo)=" & rsClientes!CodCli & ") AND ((CtaCte.Fecha)<= #" & Format(TextHasta.Text, "mm/dd/yyyy") & "#) AND ((CtaCte.CondVta)='Cta.Cte.') AND ((CtaCte.Anulado)= false ))"

        
        
        sql = " SELECT SaldosIni.Id, SaldosIni.CP, SaldosIni.Idcp, SaldosIni.cod, SaldosIni.tipo, SaldosIni.fechaalta, SaldosIni.fechamod, SaldosIni.saldo " & _
              " From SaldosIni WHERE (((SaldosIni.CP)='C') AND ((SaldosIni.Idcp) =   " & rsClientes!Id & "  ))"

        rs.Open sql, conn, adLockOptimistic
        If (rs.EOF And rs.BOF) = False Then
            If rs.Fields!Tipo = "D" Then
                saldo = saldo + rs.Fields!saldo
            Else
                saldo = saldo - rs.Fields!saldo
            End If
        End If
        rs.Close
        
        
        
        sql = " SELECT Ctacte.IDcliente, Sum(IIf([ctacte].[tipo]=3 Or [ctacte].[tipo]=7,[ctacte].[total]*-1,[ctacte].[total])) AS TT " & _
            " From Ctacte " & _
            " Where (((Ctacte.Tipo) = 1 Or (Ctacte.Tipo) = 2 Or (Ctacte.Tipo) = 3) And ((Ctacte.Anulado) = False) And ((Ctacte.flato) = 0) And ((Ctacte.Autorizado) = True)) Or (((Ctacte.Tipo) = 1 Or (Ctacte.Tipo) = 2 Or (Ctacte.Tipo) = 3 Or (Ctacte.Tipo) = 7) And ((Ctacte.Anulado) = False) And ((Ctacte.flato) = 1)) Or (((Ctacte.Tipo) = 7) And ((Ctacte.Anulado) = False) And ((Ctacte.flato) = 0)) " & _
            " GROUP BY Ctacte.IDcliente " & _
            " HAVING (((Ctacte.IDcliente)=  " & rsClientes!Id & "   )) OR (((Ctacte.IDcliente)=  " & rsClientes!Id & "  )) OR (((Ctacte.IDcliente)=   " & rsClientes!Id & "  ))  "
        
        
        rsCtaCte.Open sql, conn, adLockOptimistic
        With rsCtaCte
            If (rsCtaCte.BOF And rsCtaCte.EOF) = False Then
                saldo = .Fields!tt
            End If
        End With
        rsCtaCte.Close
        
        
        
        
        If chkconsaldo.Value = 1 Then
            If saldo <> 0 Then
                gridbalance.Rows = gridbalance.Rows + 1
                gridbalance.TextMatrix(gridbalance.Rows - 1, 1) = rsClientes!CodCli
                gridbalance.TextMatrix(gridbalance.Rows - 1, 2) = rsClientes!RazonSoc
                gridbalance.TextMatrix(gridbalance.Rows - 1, 3) = Format(saldo, formato)
                gridbalance.ColAlignment(3) = 7
                gridbalance.TextMatrix(gridbalance.Rows - 1, 4) = CStr(saldo)
                Suma = Suma + saldo
                saldo = 0
                'contador = contador + 1
                'ProgressBar1.Value = contador
                clientes = clientes + 1
            End If
        Else
            gridbalance.Rows = gridbalance.Rows + 1
            gridbalance.TextMatrix(gridbalance.Rows - 1, 1) = rsClientes!CodCli
            gridbalance.TextMatrix(gridbalance.Rows - 1, 2) = rsClientes!RazonSoc
            gridbalance.TextMatrix(gridbalance.Rows - 1, 3) = Format(saldo, formato)
            gridbalance.ColAlignment(3) = 7
            gridbalance.TextMatrix(gridbalance.Rows - 1, 4) = CStr(saldo)
            Suma = Suma + saldo
            saldo = 0
            'contador = contador + 1
            'ProgressBar1.Value = contador
            clientes = clientes + 1
        End If
        ProgressBar1.Value = contador
        contador = contador + 1
        rsClientes.MoveNext
    Loop
End If

EtiTotal.Caption = EtiTotal.Caption + Suma


Me.EtiTotal.Caption = Format(Me.EtiTotal.Caption, formato)


rsClientes.Close

ProgressBar1.Value = 0

lblclientes.Caption = "Se cargaron " & clientes & " clientes"

End Sub











    












































