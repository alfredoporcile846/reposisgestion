VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEstadoStock 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Consulta de Estado de Stock"
   ClientHeight    =   7395
   ClientLeft      =   4215
   ClientTop       =   2010
   ClientWidth     =   9765
   Icon            =   "frmEstadoStock.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7395
   ScaleWidth      =   9765
   Begin MSComDlg.CommonDialog Controles 
      Left            =   3120
      Top             =   6480
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Frame Frame2 
      Caption         =   "Ordenar por.."
      Height          =   615
      Left            =   0
      TabIndex        =   18
      Top             =   960
      Width           =   9735
      Begin VB.ComboBox cmbOrden 
         Height          =   315
         Index           =   2
         Left            =   6600
         Style           =   2  'Dropdown List
         TabIndex        =   21
         Top             =   240
         Width           =   3015
      End
      Begin VB.ComboBox cmbOrden 
         Height          =   315
         Index           =   1
         Left            =   3480
         Style           =   2  'Dropdown List
         TabIndex        =   20
         Top             =   240
         Width           =   3015
      End
      Begin VB.ComboBox cmbOrden 
         Height          =   315
         Index           =   0
         Left            =   360
         Style           =   2  'Dropdown List
         TabIndex        =   19
         Top             =   240
         Width           =   3015
      End
   End
   Begin VB.TextBox txtdeschasta 
      Height          =   285
      Left            =   5760
      TabIndex        =   15
      Text            =   "Text2"
      Top             =   720
      Width           =   2175
   End
   Begin VB.TextBox txtdescdesde 
      Height          =   285
      Left            =   2760
      TabIndex        =   14
      Text            =   "Text1"
      Top             =   720
      Width           =   2175
   End
   Begin VB.TextBox txtcodhasta 
      Height          =   285
      Left            =   5760
      TabIndex        =   10
      Text            =   "Text2"
      Top             =   360
      Width           =   2175
   End
   Begin VB.TextBox txtcoddesde 
      Height          =   285
      Left            =   2760
      TabIndex        =   9
      Text            =   "Text1"
      Top             =   360
      Width           =   2175
   End
   Begin VB.ComboBox cmbtipos 
      Height          =   315
      Left            =   2040
      Style           =   2  'Dropdown List
      TabIndex        =   6
      Top             =   0
      Width           =   5895
   End
   Begin VB.Frame Frame1 
      Height          =   1095
      Left            =   0
      TabIndex        =   0
      Top             =   6240
      Width           =   9735
      Begin VB.CommandButton BtnexpExcel 
         Caption         =   "&Excel"
         Height          =   735
         Left            =   5400
         Picture         =   "frmEstadoStock.frx":0442
         Style           =   1  'Graphical
         TabIndex        =   22
         ToolTipText     =   "Exporta el listado a un archivo de Excel"
         Top             =   240
         Width           =   855
      End
      Begin VB.CommandButton btnLimpiar 
         Caption         =   "&Limpiar"
         Height          =   735
         Left            =   7080
         Picture         =   "frmEstadoStock.frx":0884
         Style           =   1  'Graphical
         TabIndex        =   5
         ToolTipText     =   "Limpia los combos para filtrar datos"
         Top             =   240
         Width           =   855
      End
      Begin VB.CommandButton cmdConsultar 
         Caption         =   "&Consultar"
         Default         =   -1  'True
         Height          =   735
         Left            =   7920
         Picture         =   "frmEstadoStock.frx":1AD2
         Style           =   1  'Graphical
         TabIndex        =   3
         ToolTipText     =   "Realiza la consulta de estado de stock"
         Top             =   240
         Width           =   855
      End
      Begin VB.CommandButton btnImprimir 
         Caption         =   "&Imprimir"
         Height          =   735
         Left            =   6240
         Picture         =   "frmEstadoStock.frx":2DF8
         Style           =   1  'Graphical
         TabIndex        =   2
         ToolTipText     =   "Imprime el Listado de estado de stock mostrado en pantalla"
         Top             =   240
         Width           =   855
      End
      Begin VB.CommandButton btnSalir 
         Caption         =   "Salir"
         Height          =   735
         Left            =   8760
         Picture         =   "frmEstadoStock.frx":323A
         Style           =   1  'Graphical
         TabIndex        =   1
         ToolTipText     =   "Sale de la consulta de Stock"
         Top             =   240
         Width           =   855
      End
   End
   Begin MSFlexGridLib.MSFlexGrid Grd 
      Height          =   4695
      Left            =   0
      TabIndex        =   4
      Top             =   1560
      Width           =   9735
      _ExtentX        =   17171
      _ExtentY        =   8281
      _Version        =   393216
      Rows            =   3
      FixedRows       =   0
      RowHeightMin    =   285
      MergeCells      =   1
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      Caption         =   "Hasta"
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
      Left            =   5040
      TabIndex        =   17
      Top             =   720
      Width           =   630
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      Caption         =   "Desde"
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
      Left            =   2040
      TabIndex        =   16
      Top             =   720
      Width           =   705
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      Caption         =   "Descripcion"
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
      Left            =   240
      TabIndex        =   13
      Top             =   720
      Width           =   1260
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      Caption         =   "Hasta"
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
      Left            =   5040
      TabIndex        =   12
      Top             =   360
      Width           =   630
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Desde"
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
      Left            =   2040
      TabIndex        =   11
      Top             =   360
      Width           =   705
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Codigo"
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
      Left            =   240
      TabIndex        =   8
      Top             =   360
      Width           =   765
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Tipo de productos"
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
      TabIndex        =   7
      Top             =   0
      Width           =   1920
   End
End
Attribute VB_Name = "frmEstadoStock"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit



Dim aux As String


Dim sqlord As String
Dim BL As String

Dim xordensql As String



Dim conn As New ADODB.Connection




Private Sub BtnexpExcel_Click()
    
    
    
On Error GoTo cancelar
Dim NombreArchivo As String

'Controles.Filter = "Archivos de texto (*.txt)|*.txt|texto enriquecido_(*.rtf)|*.rtf|archivos de cllipper5(*.prg)|*.prg| todos los archivos(*.*)|*.* "

Controles.Filter = "Archivos de Excel (*.xls)|*.xls|*.* "
Controles.FilterIndex = 1
Controles.ShowSave
NombreArchivo = Controles.FileName

'If Controles.FilterIndex <> 2 Then
'    Texto.SaveFile NombreArchivo, rtfText
'Else
'If Right(NombreArchivo, 3) <> "rtf" Then
'    NombreArchivo = Left(NombreArchivo, Len(NombreArchivo) - 3) & "rtf"
'End If
'Texto.SaveFile NombreArchivo

'If Exportar_Excel(App.Path & "\libro1.xls", Grd) Then
If Exportar_Excel(NombreArchivo, Grd) Then
    MsgBox " Datos exportados en " & NombreArchivo, vbInformation
End If



cancelar:
Exit Sub

    



End Sub

Private Sub btnImprimir_Click()


Call Imprimir

End Sub

Private Sub btnLimpiar_Click()



Call ConfGrilla
Call levantotipos

Call combosorden

Me.txtcoddesde.Text = ""
Me.txtcodhasta.Text = ""
Me.txtdescdesde.Text = ""
Me.txtdeschasta.Text = ""







End Sub

Private Sub btnsalir_Click()
Unload Me


End Sub




Private Sub Cmborden_Click(Index As Integer)

sqlord = Me.cmbOrden(0).Text

If Len(Trim$(Me.cmbOrden(1).Text)) > 0 Then
    sqlord = IIf(Len(sqlord) > 0, sqlord & ", " & Me.cmbOrden(1).Text, Me.cmbOrden(1).Text)
End If

If Len(Trim$(Me.cmbOrden(2).Text)) > 0 Then
    sqlord = IIf(Len(sqlord) > 0, sqlord & ", " & Me.cmbOrden(2).Text, Me.cmbOrden(2).Text)
End If






End Sub

Private Sub cmdConsultar_Click()

Call ConfGrilla
Call loadbus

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

Call ConfGrilla
Call combosorden
Call levantotipos
Me.txtcoddesde.Text = ""
Me.txtcodhasta.Text = ""
Me.txtdescdesde.Text = ""
Me.txtdeschasta.Text = ""



    Call PieDeFormulario(Me)
End Sub






















Private Sub loadbus()
    
    
    Dim rs As New ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    Dim sql1 As String
    
    Dim sql As String
    
    Dim i0 As Integer
    
    sql = ""
    
    
    If Len(Trim$(Me.txtcoddesde.Text)) > 0 And Len(Trim$(Me.txtcodhasta.Text)) > 0 Then
        sql1 = " AND Productos.Codigoart  Between " & "'" & Me.txtcoddesde.Text & "'" & " AND " & "'" & Me.txtcodhasta.Text & "'"
    End If
    
    
    If Len(Trim$(Me.txtdescdesde.Text)) > 0 And Len(Trim$(Me.txtdeschasta.Text)) > 0 Then
        sql1 = IIf(Len(sql1) > 0, sql1 & " AND " & "Productos.Descripcion  Between " & "'" & Me.txtdescdesde.Text & "'" & " AND " & "'" & Me.txtdeschasta.Text & "'", " AND   Productos.Descripcion     Between " & "'" & Me.txtdescdesde.Text & "'" & " AND " & "'" & Me.txtdeschasta.Text & "'")
    End If
    
    
    If Not Me.cmbtipos.Text = "Todos" Then
        sql1 = IIf(Len(sql1) > 0, sql1 & " AND " & "Tipodeproductos.Descripcion=" & "'" & Me.cmbtipos.Text & "'", " AND Tipodeproductos.Descripcion=" & "'" & Me.cmbtipos.Text & "'")
    End If
    
    sql = " SELECT Stock.IdArticulo, Productos.Codigoart, Productos.Descripcion, Productos.tipo, Tipodeproductos.Descripcion, Sum([Stock].[Cantidad]*IIf([Stock].[EoS]='E',1,-1)) AS Stock, Stock.Anulado , Productos.UnidadVta  " & _
          " FROM (Stock INNER JOIN Productos ON Stock.IdArticulo = Productos.ID) INNER JOIN Tipodeproductos ON Productos.tipo = Tipodeproductos.Codigo " & _
          " GROUP BY Stock.IdArticulo, Productos.Codigoart, Productos.Descripcion, Productos.tipo, Tipodeproductos.Descripcion, Stock.Anulado ,  Productos.UnidadVta  " & _
          " HAVING  ((Stock.Anulado)=False) " & sql1 & _
          IIf(Len(sqlord) > 0, "  ORDER BY " & sqlord, " ORDER BY Productos.Descripcion ")
    
    
    
    
    
    rs.Open sql, conn, adLockOptimistic
    
    If (rs.BOF And rs.EOF) = False Then
        rs.MoveFirst
        Do While Not rs.EOF
            Me.Grd.AddItem ""
            i0 = i0 + 1
            
            '.TextMatrix(0, 0) = ""
            '.TextMatrix(0, 1) = "##"
            '.TextMatrix(0, 2) = "Tipo"
            '.TextMatrix(0, 3) = "Codigo"
            '.TextMatrix(0, 4) = "Descripción"
            '.TextMatrix(0, 5) = "Stock"
            '.TextMatrix(0, 6) = "Unid."
            '.TextMatrix(0, 7) = ""
            '.TextMatrix(0, 8) = ""
            '.TextMatrix(0, 9) = ""
            '.TextMatrix(0, 10) = ""
            '.TextMatrix(0, 11) = ""

            
            
            
            
            
            Grd.TextMatrix(Grd.Rows - 1, 1) = i0
            Grd.TextMatrix(Grd.Rows - 1, 2) = rs.Fields("Descripcion").Value
            Grd.TextMatrix(Grd.Rows - 1, 3) = rs.Fields("Codigoart").Value
            Grd.TextMatrix(Grd.Rows - 1, 4) = rs.Fields("Descripcion").Value
            Grd.TextMatrix(Grd.Rows - 1, 5) = rs.Fields("Stock").Value
            Grd.TextMatrix(Grd.Rows - 1, 6) = rs.Fields("UnidadVta").Value
            Grd.TextMatrix(Grd.Rows - 1, 7) = ""
            Grd.TextMatrix(Grd.Rows - 1, 8) = ""
            Grd.TextMatrix(Grd.Rows - 1, 9) = ""
            Grd.TextMatrix(Grd.Rows - 1, 10) = ""
            Grd.TextMatrix(Grd.Rows - 1, 11) = rs.Fields("IdArticulo").Value
                
            rs.MoveNext
        Loop
    End If
    rs.Close
    
    
                
                
                    

End Sub








Private Function ConfGrilla()
    Dim s As Integer
    With Me.Grd
        
        '.FixedCols = 0
        '.FixedCols = 1
        
        .Clear
        .Cols = 12
        .FixedCols = 2

        .Rows = 1
        
        .ColWidth(0) = 0
        .ColWidth(1) = 500
        .ColWidth(2) = 2000
        .ColWidth(3) = 1500
        .ColWidth(4) = 3500
        .ColWidth(5) = 1000
        .ColWidth(6) = 800
        .ColWidth(7) = 0
        .ColWidth(8) = 0
        .ColWidth(9) = 0
        .ColWidth(10) = 0
        .ColWidth(11) = 0
        
        .TextMatrix(0, 0) = ""
        .TextMatrix(0, 1) = "##"
        .TextMatrix(0, 2) = "Tipo"
        .TextMatrix(0, 3) = "Codigo"
        .TextMatrix(0, 4) = "Descripción"
        .TextMatrix(0, 5) = "Stock"
        .TextMatrix(0, 6) = "Unid."
        .TextMatrix(0, 7) = ""
        .TextMatrix(0, 8) = ""
        .TextMatrix(0, 9) = ""
        .TextMatrix(0, 10) = ""
        .TextMatrix(0, 11) = ""
        
        
        For s = 2 To 11
            .Row = 0
            .Col = s
            .CellFontBold = True
            .CellBackColor = vbCyan
        
        Next s
        
        
        .ColAlignment(7) = 1
        
        '.MergeCol(2) = True
        '.MergeCol(3) = True
        '.MergeCol(4) = True
        '.MergeCol(5) = True
        
        '.MergeRow(0) = True

        
        
    End With
    
End Function













Private Sub Imprimir()

Dim nDesp As Long
Dim sTemp As String
Dim lPrintHeader As Boolean

Printer.PaperSize = vbPRPSA4
Printer.ScaleMode = vbCentimeters


BL$ = "                                                                                            "






lPrintHeader = True
    
    
For nDesp = 1 To Grd.Rows - 1
    If lPrintHeader Then
        PrintHead
        lPrintHeader = False
    End If
    Printer.FontBold = False
    
    
    
    
    Printer.Font.Bold = False
    Printer.Font.Size = 8
    Printer.Font.Name = "Tahoma"
    
    
    
            '.TextMatrix(0, 1) = "##"
            '.TextMatrix(0, 2) = "Tipo"
            '.TextMatrix(0, 3) = "Codigo"
            '.TextMatrix(0, 4) = "Descripción"
            '.TextMatrix(0, 5) = "Stock"
            '.TextMatrix(0, 6) = "Unid."

    

    
    sTemp = Left(Grd.TextMatrix(nDesp, 2), 20)
    Printer.CurrentX = 0.5 '- Printer.TextWidth(sTemp)
    Printer.Print sTemp;
        
        
        
    sTemp = Left(Grd.TextMatrix(nDesp, 3), 15)
    Printer.CurrentX = 3.5  '- Printer.TextWidth(sTemp)
    Printer.Print sTemp;
        
    sTemp = Left(Grd.TextMatrix(nDesp, 4), 30)
    Printer.CurrentX = 6 '- Printer.TextWidth(sTemp)
    Printer.Print sTemp;
        
    
    
    'sTemp = Left(Grd.TextMatrix(nDesp, 5), 10)
    
    'sTemp = Right("00,000", Len(Format(Grd.TextMatrix(nDesp, 5), "#,##0")))
    'Printer.CurrentX = 14 + Printer.TextWidth("00,000") - Printer.TextWidth(sTemp)
    'Printer.Print Format(sTemp, "#,##0");
        
    
    
    aux = Right("00,000", Len(Format(Grd.TextMatrix(nDesp, 5), "#,##0")))
    Printer.CurrentX = 14 + Printer.TextWidth("00,000") - Printer.TextWidth(aux)
    Printer.Print Format(Grd.TextMatrix(nDesp, 5), "#,##0");

    
    'aux = Right("00,000.00", Len(Format(gridDetalle.TextMatrix(nDesp, 5), "#,##0.00")))
    'Printer.CurrentX = 14 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
    'Printer.Print Format(gridDetalle.TextMatrix(nDesp, 5), "#,##0.00");

    
    
    
    
    
    
    
    'sTemp = Grd.TextMatrix(nDesp, 6)
    sTemp = Right(Grd.TextMatrix(nDesp, 6), 10)
    Printer.CurrentX = 17 - Printer.TextWidth(sTemp)
    Printer.Print sTemp
            
    
    
    
    
    'sTemp = Grd.TextMatrix(nDesp, 9)
    'Printer.CurrentX = 17.5
    'Printer.Print sTemp
    
    If (Printer.Height - Printer.CurrentY) <= (4) Then
        Printer.Print
        Printer.Print
        lPrintHeader = True
        Printer.NewPage
    End If
    
Next
Printer.Print

Printer.Line (1.5, Printer.CurrentY + 0.2)-(19, Printer.CurrentY + 0.2)
'Printer.CurrentY = Printer.CurrentY + 0.2

'Printer.Font.Bold = True
'Printer.Font.Size = 10
'Printer.Font.Name = "Tahoma"

'sTemp = "Neto negocio:"
'Printer.CurrentX = 13
'Printer.Print sTemp;
'Printer.CurrentX = 16
'Printer.Print Me.lblNegocio.Caption

'sTemp = "Neto exterior:"
'Printer.CurrentX = 13
'Printer.Print sTemp;
'Printer.CurrentX = 16
'Printer.Print Me.lblExterior.Caption

'sTemp = "Total:"
'Printer.CurrentX = 13
'Printer.Print sTemp;
'Printer.CurrentX = 16
'Printer.Print Me.lblTotal

'Printer.Line (1.5, Printer.CurrentY + 0.2)-(19, Printer.CurrentY + 0.2)
'Printer.CurrentY = Printer.CurrentY + 0.2


Printer.EndDoc
End Sub







Private Sub PrintHead()
Dim sTemp As String

Printer.PaperSize = vbPRPSA4
Printer.ScaleMode = vbCentimeters
Printer.Font.Underline = False

'ENCABEZADO

Printer.Font.Bold = False
Printer.Font.Size = 16
Printer.Font.Name = "Tahoma"

Printer.Font.Size = 12

sTemp = "Estado de Stock"

Printer.CurrentX = 1
Printer.Print sTemp
sTemp = "Fecha  " & Date
Printer.CurrentX = 1
Printer.Print sTemp
Printer.Print
    

        
            '.TextMatrix(0, 1) = "##"
            '.TextMatrix(0, 2) = "Tipo"
            '.TextMatrix(0, 3) = "Codigo"
            '.TextMatrix(0, 4) = "Descripción"
            '.TextMatrix(0, 5) = "Stock"
            '.TextMatrix(0, 6) = "Unid."






sTemp = "Tipo"
Printer.CurrentX = 0.5
Printer.Print sTemp;
    
sTemp = "Codigo"
Printer.CurrentX = 3.5
Printer.Print sTemp;
    
    
sTemp = "Descripcion"
Printer.CurrentX = 6
Printer.Print sTemp;
    

sTemp = "Cant."
Printer.CurrentX = 14
Printer.Print sTemp;

sTemp = "Unid."
Printer.CurrentX = 16
Printer.Print sTemp


    
    
Printer.Print
    

End Sub


Private Sub Form_Unload(Cancel As Integer)

    On Error Resume Next
    conn.Close

End Sub








Private Function levantotipos()

Dim sql As String
Dim a As String
Dim b As String

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset


sql = " SELECT Tipodeproductos.Codigo, Tipodeproductos.Descripcion " & _
      " From Tipodeproductos ORDER BY Tipodeproductos.Descripcion "



rs.Open sql, conn, adLockOptimistic

Me.cmbtipos.Clear
Me.cmbtipos.AddItem "Todos"

If (rs.BOF And rs.EOF) = False Then
    rs.MoveFirst
    Do While Not rs.EOF
        'a = rs.Fields("Codigo").Value
        b = rs.Fields("Descripcion").Value
        cmbtipos.AddItem b '& "-" & a
        rs.MoveNext
    Loop
End If

rs.Close



cmbtipos.ListIndex = 0



End Function




Private Sub Grd_DblClick()

If Me.Grd.Rows > 1 Then
    frmMovdeStock.lblidproducto.Caption = Me.Grd.TextMatrix(Me.Grd.RowSel, 11)
    frmMovdeStock.Label2.Caption = Me.Grd.TextMatrix(Me.Grd.RowSel, 3)
    frmMovdeStock.Label5.Caption = Me.Grd.TextMatrix(Me.Grd.RowSel, 4)
    frmMovdeStock.DTPicker1.Value = "01/01/2010"
    frmMovdeStock.Show vbModal
End If

End Sub

Private Sub txtcoddesde_KeyPress(KeyAscii As Integer)

Dim f As String
f = UCase(Chr(KeyAscii))
KeyAscii = Asc(f)


End Sub

Private Sub txtcodhasta_KeyPress(KeyAscii As Integer)

Dim f As String
f = UCase(Chr(KeyAscii))
KeyAscii = Asc(f)


End Sub

Private Sub txtdescdesde_KeyPress(KeyAscii As Integer)
Dim f As String
f = UCase(Chr(KeyAscii))
KeyAscii = Asc(f)


End Sub

Private Sub txtdeschasta_KeyPress(KeyAscii As Integer)

Dim f As String
f = UCase(Chr(KeyAscii))
KeyAscii = Asc(f)


End Sub






Private Sub combosorden()
Dim i As Integer
    For i = 0 To 2
        Me.cmbOrden(i).Clear
        Me.cmbOrden(i).AddItem "Productos.Descripcion"
        Me.cmbOrden(i).AddItem "Productos.Codigoart"
        Me.cmbOrden(i).AddItem "Tipodeproductos.Descripcion"
    Next i
End Sub



    Private Function Exportar_Excel(sOutputPath As String, FlexGrid As Object) As Boolean
      
        On Error GoTo Error_Handler
      
        Dim o_Excel     As Object
        Dim o_Libro     As Object
        Dim o_Hoja      As Object
        Dim Fila        As Long
        Dim Columna     As Long
          
        ' -- Crea el objeto Excel, el objeto workBook y el objeto sheet
        Set o_Excel = CreateObject("Excel.Application")
        Set o_Libro = o_Excel.Workbooks.Add
        Set o_Hoja = o_Libro.Worksheets.Add
          
        ' -- Bucle para Exportar los datos
        With FlexGrid
            For Fila = 1 To .Rows - 1
                For Columna = 0 To .Cols - 1
                    o_Hoja.Cells(Fila, Columna + 1).Value = .TextMatrix(Fila, Columna)
                Next
            Next
        End With
        o_Libro.Close True, sOutputPath
        ' -- Cerrar Excel
        o_Excel.Quit
        ' -- Terminar instancias
        Call ReleaseObjects(o_Excel, o_Libro, o_Hoja)
        Exportar_Excel = True
    Exit Function
      
    ' -- Controlador de Errores
Error_Handler:
        ' -- Cierra la hoja y el la aplicación Excel
        If Not o_Libro Is Nothing Then: o_Libro.Close False
        If Not o_Excel Is Nothing Then: o_Excel.Quit
        Call ReleaseObjects(o_Excel, o_Libro, o_Hoja)
        If Err.Number <> 1004 Then MsgBox Err.Description, vbCritical
    End Function
    
    
    ' -------------------------------------------------------------------
    ' \\ -- Eliminar objetos para liberar recursos
    ' -------------------------------------------------------------------
    Private Sub ReleaseObjects(o_Excel As Object, o_Libro As Object, o_Hoja As Object)
        If Not o_Excel Is Nothing Then Set o_Excel = Nothing
        If Not o_Libro Is Nothing Then Set o_Libro = Nothing
        If Not o_Hoja Is Nothing Then Set o_Hoja = Nothing
    End Sub
    
    
    
   


