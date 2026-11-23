VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form FormBALANCEDEUDORESPROVEEDORES 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Balance de Deudores(Proveedores)"
   ClientHeight    =   9045
   ClientLeft      =   4725
   ClientTop       =   945
   ClientWidth     =   8895
   Icon            =   "FormBALANCEDEUDORESPROVEEDORESXCant.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9045
   ScaleWidth      =   8895
   Begin VB.TextBox TextHasta 
      Height          =   285
      Left            =   1320
      TabIndex        =   6
      Top             =   240
      Width           =   1395
   End
   Begin VB.CommandButton btnCancelar 
      Caption         =   "Cerrar"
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
      Left            =   7680
      Picture         =   "FormBALANCEDEUDORESPROVEEDORESXCant.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   120
      Width           =   1050
   End
   Begin VB.CommandButton cmdimprimir 
      Cancel          =   -1  'True
      Caption         =   "Imprimir"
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
      Left            =   6600
      Picture         =   "FormBALANCEDEUDORESPROVEEDORESXCant.frx":058C
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   120
      Width           =   1035
   End
   Begin VB.CommandButton btnOk 
      Caption         =   "Buscar"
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
      Left            =   5520
      Picture         =   "FormBALANCEDEUDORESPROVEEDORESXCant.frx":2286
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   120
      Width           =   1035
   End
   Begin VB.CheckBox chkconsaldo 
      Caption         =   "Mostrar sólo proveedores con movimientos "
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
      Left            =   0
      TabIndex        =   0
      Top             =   720
      Width           =   4815
   End
   Begin MSComctlLib.ProgressBar ProgressBar1 
      Height          =   255
      Left            =   0
      TabIndex        =   4
      Top             =   7440
      Width           =   2655
      _ExtentX        =   4683
      _ExtentY        =   450
      _Version        =   393216
      Appearance      =   1
   End
   Begin MSFlexGridLib.MSFlexGrid gridbalance 
      Height          =   6495
      Left            =   0
      TabIndex        =   5
      Top             =   960
      Width           =   8775
      _ExtentX        =   15478
      _ExtentY        =   11456
      _Version        =   393216
      BackColorBkg    =   -2147483633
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
      Left            =   5040
      TabIndex        =   11
      Top             =   7680
      Width           =   855
   End
   Begin VB.Label Label2 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Hasta Fecha:"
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
      Height          =   195
      Left            =   0
      TabIndex        =   10
      Top             =   240
      Width           =   1155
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
      Left            =   6000
      TabIndex        =   9
      Top             =   7680
      Width           =   2775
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
      TabIndex        =   8
      Top             =   7800
      Width           =   3855
   End
   Begin VB.Label lblflato 
      Height          =   495
      Left            =   0
      TabIndex        =   7
      Top             =   8280
      Width           =   1215
   End
End
Attribute VB_Name = "FormBALANCEDEUDORESPROVEEDORES"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit



Dim conn As New ADODB.Connection

Const formato = "#######,##0.00"




Dim Y As Single


Private Sub btnCancelar_Click()
Unload Me
End Sub


Private Sub btnOk_Click()
Call CalcularSaldos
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
    Printer.Print "Proveedor"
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


Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
lblflato.Caption = ""
End Sub

Private Sub Form_Unload(Cancel As Integer)

    On Error Resume Next
    conn.Close


End Sub

Private Sub gridbalance_DblClick()



FormCTACTEPROVEEDORES.TextFechaDesde.Text = "01/01/" & Year(Date) - 1
FormCTACTEPROVEEDORES.lblidx.Caption = Me.gridbalance.TextMatrix(Me.gridbalance.RowSel, 0)
FormCTACTEPROVEEDORES.lblcodcliente.Caption = Me.gridbalance.TextMatrix(Me.gridbalance.RowSel, 1)
FormCTACTEPROVEEDORES.lblnombrecliente.Caption = Me.gridbalance.TextMatrix(Me.gridbalance.RowSel, 2)
Call FormCTACTEPROVEEDORES.Ejecutar
FormCTACTEPROVEEDORES.Show vbModal




End Sub

Private Sub gridbalance_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)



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
    BackColor = &H80&
Else
    BackColor = &H8000000F
    lblflato.BorderStyle = 0
End If


  



End Sub

Private Sub lblflato_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
lblflato.Caption = "*"
End Sub

Private Sub TextHasta_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
    TextHasta.Text = Format(Date, "dd/mm/yyyy")
Else
    KeyAscii = fmtFecha(TextHasta, KeyAscii)
End If
End Sub

Private Sub CalcularSaldosNNNN()





Dim sql As String


Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim rsCtaCte As New ADODB.Recordset
Set rsCtaCte = New ADODB.Recordset


Dim rsClientes As New ADODB.Recordset
Set rsClientes = New ADODB.Recordset

Dim contador As Integer
Dim saldo As Currency
Dim Suma As Currency
Dim clientes As Integer

Suma = 0
contador = 0
clientes = 0
gridbalance.Rows = 1

'sql = " SELECT Clientes.id, Clientes.CodCli, Clientes.RazonSoc, Clientes.Activo " & _
      " From clientes " & _
      " Where (((clientes.Activo) = True)) ORDER BY Clientes.RazonSoc "


sql = " SELECT Proveedores.Id, Proveedores.Codigo, Proveedores.RazonSoc, Proveedores.Nombfantasia, Proveedores.SaldoAnt, Proveedores.Activo " & _
      " From Proveedores Where (((Proveedores.Activo) = True)) ORDER BY Proveedores.RazonSoc "

rsClientes.Open sql, conn, adLockOptimistic

If (rsClientes.BOF And rsClientes.EOF) = False Then
    rsClientes.MoveLast
    ProgressBar1.Min = 0
    ProgressBar1.Max = rsClientes.RecordCount
    rsClientes.MoveFirst
    Do While Not rsClientes.EOF
        saldo = 0
        
        sql = " SELECT SaldosIni.Id, SaldosIni.CP, SaldosIni.Idcp, SaldosIni.cod, SaldosIni.tipo, SaldosIni.fechaalta, SaldosIni.fechamod, SaldosIni.saldo " & _
              " From SaldosIni WHERE (((SaldosIni.CP)='P') AND ((SaldosIni.Idcp) =   " & rsClientes!Id & "  ))"

        rs.Open sql, conn, adLockOptimistic
        If (rs.EOF And rs.BOF) = False Then
            If rs.Fields!Tipo = "D" Then
                saldo = saldo + rs.Fields!saldo
            Else
                saldo = saldo - rs.Fields!saldo
            End If
        End If
        rs.Close

        sql = " SELECT [Altas de Datos].ID, [Altas de Datos].FECHA, [Altas de Datos].NUMERO, [Altas de Datos].Idprov, [Altas de Datos].CODIGO, [Altas de Datos].RAZONSOCIAL, [Altas de Datos].TOTAL, [Altas de Datos].TIPO, [Altas de Datos].Anulado, [Altas de Datos].FLATO " & _
              " From [Altas de Datos] " & _
              " Where ((([Altas de Datos].Fecha )<= #" & Format(TextHasta.Text, "mm/dd/yyyy") & "# ) AND (([Altas de Datos].IDprov) = " & rsClientes!Id & " ) And (([Altas de Datos].Anulado) = False) And (([Altas de Datos].FLATO) = 0)) " & _
              " ORDER BY [Altas de Datos].FECHA, [Altas de Datos].NUMERO "

        rsCtaCte.Open sql, conn, adLockOptimistic
        With rsCtaCte
        If (rsCtaCte.BOF And rsCtaCte.EOF) = False Then
            rsCtaCte.MoveFirst
            Do While Not .EOF
                Select Case !Tipo
                    Case 1, 2, 4, 5:
                        'If .Fields!Fecha < .Fields!FechaVto And Not Int(.Fields!impreci) = Int(.Fields!TotalCdesCtacte) Then
                        'saldo = saldo + !TotalCdesCtacte
                        'Else
                        saldo = saldo + !total
                        'End If
                    Case 3, 7:
                        saldo = saldo - !total
                
                End Select
                .MoveNext
            Loop
        End If
        End With
        rsCtaCte.Close
        If chkconsaldo.Value = 1 Then
            If saldo <> 0 Then
                gridbalance.Rows = gridbalance.Rows + 1
                
                gridbalance.TextMatrix(gridbalance.Rows - 1, 0) = rsClientes!Id
                gridbalance.TextMatrix(gridbalance.Rows - 1, 1) = rsClientes!Codigo
                gridbalance.TextMatrix(gridbalance.Rows - 1, 2) = rsClientes!RazonSoc
                gridbalance.TextMatrix(gridbalance.Rows - 1, 3) = Format(saldo, fmtIMPORTE2)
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
            gridbalance.TextMatrix(gridbalance.Rows - 1, 0) = rsClientes!Id
            gridbalance.TextMatrix(gridbalance.Rows - 1, 1) = rsClientes!Codigo
            gridbalance.TextMatrix(gridbalance.Rows - 1, 2) = rsClientes!RazonSoc
            gridbalance.TextMatrix(gridbalance.Rows - 1, 3) = Format(saldo, fmtIMPORTE2)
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
EtiTotal.Caption = Format(Suma, formato)

rsClientes.Close

ProgressBar1.Value = 0

lblclientes.Caption = "Se cargaron " & clientes & "  Proveedores  "

End Sub












Private Sub CalcularSaldos()

Dim sql As String


Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim rsCtaCte As New ADODB.Recordset
Set rsCtaCte = New ADODB.Recordset


Dim rsClientes As New ADODB.Recordset
Set rsClientes = New ADODB.Recordset

Dim contador As Integer
Dim saldo As Currency
Dim Suma As Currency
Dim clientes As Integer

Suma = 0
contador = 0
clientes = 0
gridbalance.Rows = 1

'sql = " SELECT Clientes.id, Clientes.CodCli, Clientes.RazonSoc, Clientes.Activo " & _
      " From clientes " & _
      " Where (((clientes.Activo) = True)) ORDER BY Clientes.RazonSoc "


sql = " SELECT Proveedores.Id, Proveedores.Codigo, Proveedores.RazonSoc, Proveedores.Nombfantasia, Proveedores.SaldoAnt, Proveedores.Activo " & _
      " From Proveedores Where (((Proveedores.Activo) = True)) ORDER BY Proveedores.RazonSoc "

rsClientes.Open sql, conn, adLockOptimistic

If (rsClientes.BOF And rsClientes.EOF) = False Then
    rsClientes.MoveLast
    ProgressBar1.Min = 0
    ProgressBar1.Max = rsClientes.RecordCount
    rsClientes.MoveFirst
    Do While Not rsClientes.EOF
        saldo = 0
        
        sql = " SELECT SaldosIni.Id, SaldosIni.CP, SaldosIni.Idcp, SaldosIni.cod, SaldosIni.tipo, SaldosIni.fechaalta, SaldosIni.fechamod, SaldosIni.saldo " & _
              " From SaldosIni WHERE (((SaldosIni.CP)='P') AND ((SaldosIni.Idcp) =   " & rsClientes!Id & "  ))"

        rs.Open sql, conn, adLockOptimistic
        If (rs.EOF And rs.BOF) = False Then
            If rs.Fields!Tipo = "D" Then
                saldo = saldo + rs.Fields!saldo
            Else
                saldo = saldo - rs.Fields!saldo
            End If
        End If
        rs.Close

        sql = " SELECT [Altas de Datos].ID, [Altas de Datos].FECHA, [Altas de Datos].NUMERO, [Altas de Datos].Idprov, [Altas de Datos].CODIGO, [Altas de Datos].RAZONSOCIAL, [Altas de Datos].TOTAL, [Altas de Datos].TIPO, [Altas de Datos].Anulado, [Altas de Datos].FLATO " & _
              " From [Altas de Datos] " & _
              " Where ((([Altas de Datos].Fecha )<= #" & Format(TextHasta.Text, "mm/dd/yyyy") & "# ) AND (([Altas de Datos].IDprov) = " & rsClientes!Id & " ) And (([Altas de Datos].Anulado) = False) And (([Altas de Datos].FLATO) = " & Me.lblflato.BorderStyle & "     )) " & _
              " ORDER BY [Altas de Datos].FECHA, [Altas de Datos].NUMERO "

        rsCtaCte.Open sql, conn, adLockOptimistic
        With rsCtaCte
        If (rsCtaCte.BOF And rsCtaCte.EOF) = False Then
            rsCtaCte.MoveFirst
            Do While Not .EOF
                Select Case !Tipo
                    Case 1, 2, 4, 5:
                        'If .Fields!Fecha < .Fields!FechaVto And Not Int(.Fields!impreci) = Int(.Fields!TotalCdesCtacte) Then
                        'saldo = saldo + !TotalCdesCtacte
                        'Else
                        saldo = saldo + !total
                        'End If
                    Case 3, 7:
                        saldo = saldo - !total
                
                End Select
                .MoveNext
            Loop
        End If
        End With
        rsCtaCte.Close
        If chkconsaldo.Value = 1 Then
            If saldo <> 0 Then
                gridbalance.Rows = gridbalance.Rows + 1
                
                gridbalance.TextMatrix(gridbalance.Rows - 1, 0) = rsClientes!Id
                gridbalance.TextMatrix(gridbalance.Rows - 1, 1) = rsClientes!Codigo
                gridbalance.TextMatrix(gridbalance.Rows - 1, 2) = rsClientes!RazonSoc
                gridbalance.TextMatrix(gridbalance.Rows - 1, 3) = Format(saldo, fmtIMPORTE2)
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
            gridbalance.TextMatrix(gridbalance.Rows - 1, 0) = rsClientes!Id
            gridbalance.TextMatrix(gridbalance.Rows - 1, 1) = rsClientes!Codigo
            gridbalance.TextMatrix(gridbalance.Rows - 1, 2) = rsClientes!RazonSoc
            gridbalance.TextMatrix(gridbalance.Rows - 1, 3) = Format(saldo, fmtIMPORTE2)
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
EtiTotal.Caption = Format(Suma, formato)

rsClientes.Close

ProgressBar1.Value = 0

lblclientes.Caption = "Se cargaron " & clientes & "  Proveedores  "

End Sub









