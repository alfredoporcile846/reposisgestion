VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEntradasysalidas 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Entradas y salidas de stock"
   ClientHeight    =   7665
   ClientLeft      =   1830
   ClientTop       =   2190
   ClientWidth     =   9285
   Icon            =   "frmEntradasysalidas.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7665
   ScaleWidth      =   9285
   Begin VB.Frame Frame2 
      Height          =   1095
      Left            =   0
      TabIndex        =   7
      Top             =   6480
      Width           =   9255
      Begin VB.CommandButton BtnexpExcel 
         Caption         =   "&Excel"
         Height          =   735
         Left            =   4920
         Picture         =   "frmEntradasysalidas.frx":0442
         Style           =   1  'Graphical
         TabIndex        =   12
         ToolTipText     =   "Exporta el listado a un archivo de Excel"
         Top             =   240
         Width           =   855
      End
      Begin VB.CommandButton BtnSalir 
         Caption         =   "Salir"
         Height          =   735
         Left            =   8280
         Picture         =   "frmEntradasysalidas.frx":0884
         Style           =   1  'Graphical
         TabIndex        =   11
         ToolTipText     =   "Sale de la consulta de Stock"
         Top             =   240
         Width           =   855
      End
      Begin VB.CommandButton Command3 
         Caption         =   "&Imprimir"
         Height          =   735
         Left            =   5760
         Picture         =   "frmEntradasysalidas.frx":0CC6
         Style           =   1  'Graphical
         TabIndex        =   10
         ToolTipText     =   "Imprime el Listado de estado de stock mostrado en pantalla"
         Top             =   240
         Width           =   855
      End
      Begin VB.CommandButton Command2 
         Caption         =   "&Consultar"
         Default         =   -1  'True
         Height          =   735
         Left            =   7440
         Picture         =   "frmEntradasysalidas.frx":1108
         Style           =   1  'Graphical
         TabIndex        =   9
         ToolTipText     =   "Realiza la consulta de estado de stock"
         Top             =   240
         Width           =   855
      End
      Begin VB.CommandButton Command1 
         Caption         =   "&Limpiar"
         Height          =   735
         Left            =   6600
         Picture         =   "frmEntradasysalidas.frx":242E
         Style           =   1  'Graphical
         TabIndex        =   8
         ToolTipText     =   "Limpia los combos para filtrar datos"
         Top             =   240
         Width           =   855
      End
      Begin MSComDlg.CommonDialog Controles 
         Left            =   1560
         Top             =   360
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
      End
   End
   Begin VB.Frame Frame4 
      Height          =   375
      Left            =   0
      TabIndex        =   6
      Top             =   600
      Width           =   9255
   End
   Begin VB.Frame Frame1 
      Height          =   615
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9240
      Begin MSComCtl2.DTPicker DTPicker2 
         Height          =   300
         Left            =   3120
         TabIndex        =   1
         Top             =   120
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   529
         _Version        =   393216
         Format          =   58130433
         CurrentDate     =   38836
      End
      Begin MSComCtl2.DTPicker DTPicker1 
         Height          =   300
         Left            =   720
         TabIndex        =   2
         Top             =   180
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   529
         _Version        =   393216
         Format          =   58130433
         CurrentDate     =   38836
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Hasta"
         Height          =   195
         Left            =   2520
         TabIndex        =   4
         Top             =   180
         Width           =   420
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Desde"
         Height          =   195
         Left            =   120
         TabIndex        =   3
         Top             =   180
         Width           =   465
      End
   End
   Begin MSFlexGridLib.MSFlexGrid Grd 
      Height          =   5535
      Left            =   0
      TabIndex        =   5
      Top             =   960
      Width           =   9240
      _ExtentX        =   16298
      _ExtentY        =   9763
      _Version        =   393216
      FixedCols       =   0
      AllowBigSelection=   0   'False
   End
End
Attribute VB_Name = "frmEntradasysalidas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit



Dim conn As New ADODB.Connection



Dim sqlord As String
Dim real(3) As String
Dim fdesde As String
Dim fhasta As String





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

Private Sub BtnSalir_Click()
Unload Me
End Sub




Private Sub Command1_Click()
    Call ConfGrilla
End Sub

Private Sub Command2_Click()

Call ConfGrilla
Call busqueda1


End Sub

Private Sub Command3_Click()

Call Imprimir

End Sub

Private Sub Form_Load()








If Principal.lblFlato.BorderStyle = 0 Then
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




Me.DTPicker1.Value = "01/" & Format(Now(), "MM/YYYY")

Me.DTPicker2.Value = Date

        
        





    Call PieDeFormulario(Me)
End Sub










Private Sub combosorden()
Dim i As Integer
    For i = 0 To 3
    
    
    Next i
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
        .ColWidth(1) = 600
        .ColWidth(2) = 0
        .ColWidth(3) = 0
        .ColWidth(4) = 0
        .ColWidth(5) = 0
        .ColWidth(6) = 0
        .ColWidth(7) = 1400
        .ColWidth(8) = 3500
        .ColWidth(9) = 1000
        .ColWidth(10) = 1000
        .ColWidth(11) = 1000
        
        .TextMatrix(0, 0) = ""
        .TextMatrix(0, 1) = "##"
        .TextMatrix(0, 2) = ""
        .TextMatrix(0, 3) = ""
        .TextMatrix(0, 4) = ""
        .TextMatrix(0, 5) = ""
        .TextMatrix(0, 6) = ""
        .TextMatrix(0, 7) = "Codigo"
        .TextMatrix(0, 8) = "Descripción"
        .TextMatrix(0, 9) = "Entradas"
        .TextMatrix(0, 10) = "Salidas"
        .TextMatrix(0, 11) = "Total"
        '.TextMatrix(0, 12) = ""
        
        
        For s = 2 To 11
            .Row = 0
            .Col = s
            .CellFontBold = True
            .CellBackColor = vbCyan
        
        Next s
        
        
        .ColAlignment(8) = 1
        
        '.MergeCol(2) = True
        '.MergeCol(3) = True
        '.MergeCol(4) = True
        '.MergeCol(5) = True
        
        '.MergeRow(0) = True

        
        
    End With
    
End Function



Private Sub busqueda1()

Dim sql1 As String
Dim sSql As String
Dim nLinea As Long
Dim nTotal As Currency
Dim SS As String


    Dim rs As New ADODB.Recordset
    Set rs = New ADODB.Recordset


    
sSql = ""
SS = ""

    


sSql = " SELECT stock.IdArticulo, stock.Anulado, Productos.Codigoart, Productos.Descripcion, Sum([stock].[cantidad]*IIf([stock].[EoS]='S',1,0)) AS Salidas, Sum([stock].[cantidad]*IIf([stock].[EoS]='E',1,0)) AS Entradas, Sum([stock].[cantidad]*IIf([stock].[EoS]='E',1,-1)) AS Total " & _
       " FROM Productos INNER JOIN stock ON Productos.ID = stock.IdArticulo " & _
       " WHERE ((stock.Fecha) Between #" & Format(Me.DTPicker1.Value, "mm/dd/yyyy") & "#" & " and # " & Format(Me.DTPicker2.Value, "mm/dd/yyyy") & "#) " & _
       " GROUP BY stock.IdArticulo, stock.Anulado, Productos.Codigoart, Productos.Descripcion " & _
       " Having (((stock.Anulado) = False)) " & _
       " ORDER BY Productos.Descripcion "






        '.TextMatrix(0, 7) = "Codigo"
        '.TextMatrix(0, 8) = "Descripción"
        '.TextMatrix(0, 9) = "Entradas"
        '.TextMatrix(0, 10) = "Salidas"
        '.TextMatrix(0, 11) = "Total"





rs.Open sSql, conn, adLockOptimistic
If (rs.BOF And rs.EOF) = False Then
    rs.MoveFirst
    While Not rs.EOF
        Grd.AddItem ""
        Grd.TextMatrix(Grd.Rows - 1, 1) = Grd.Rows - 1
        Grd.TextMatrix(Grd.Rows - 1, 3) = ""
        Grd.TextMatrix(Grd.Rows - 1, 4) = ""
        Grd.TextMatrix(Grd.Rows - 1, 5) = ""
        Grd.TextMatrix(Grd.Rows - 1, 6) = ""
        Grd.TextMatrix(Grd.Rows - 1, 7) = rs.Fields("Codigoart").Value
        Grd.TextMatrix(Grd.Rows - 1, 8) = rs.Fields("Descripcion").Value
        Grd.TextMatrix(Grd.Rows - 1, 9) = rs.Fields("Entradas").Value
        Grd.TextMatrix(Grd.Rows - 1, 10) = rs.Fields("Salidas").Value
        Grd.TextMatrix(Grd.Rows - 1, 11) = rs.Fields("Total").Value
        rs.MoveNext
    Wend
End If


rs.Close


End Sub

















Private Sub Imprimir()

Dim nDesp As Long
Dim sTemp As String
Dim lPrintHeader As Boolean



Printer.Orientation = 2
Printer.PaperSize = vbPRPSA4
Printer.ScaleMode = vbCentimeters


'BL$ = "                                                                                            "






lPrintHeader = True
    
    
For nDesp = 1 To Grd.Rows - 1
    If lPrintHeader Then
        PrintHead
        lPrintHeader = False
    End If
    Printer.FontBold = False
    
    
    
        '.TextMatrix(0, 3) = "Rubro" x5
        '.TextMatrix(0, 4) = "Familia" x7
        '.TextMatrix(0, 5) = "Marca"x10
        '.TextMatrix(0, 6) = "Proveedor" x14
        '.TextMatrix(0, 7) = "Codigo" x16
        '.TextMatrix(0, 8) = "Descripción" x23
        '.TextMatrix(0, 9) = "Entradas" x25
        '.TextMatrix(0, 10) = "Salidas" x27
        '.TextMatrix(0, 11) = "Neto" x29

    Printer.Font.Bold = False
    Printer.Font.Size = 8
    Printer.Font.Name = "Tahoma"

    
      
        
    sTemp = Grd.TextMatrix(nDesp, 7)
    Printer.CurrentX = 2 ' - Printer.TextWidth(sTemp)
    Printer.Print sTemp;
            
            
            
    
    'sTemp = Right(Grd.TextMatrix(nDesp, 7), 35)
    sTemp = Left(Grd.TextMatrix(nDesp, 8), 50)
    Printer.CurrentX = 5 '- Printer.TextWidth(sTemp)
    Printer.Print sTemp;
    
    sTemp = Grd.TextMatrix(nDesp, 9)
    Printer.CurrentX = 16 - Printer.TextWidth(sTemp)
    Printer.Print sTemp;
    
    sTemp = Grd.TextMatrix(nDesp, 10)
    Printer.CurrentX = 19 - Printer.TextWidth(sTemp)
    Printer.Print sTemp;
    
    sTemp = Grd.TextMatrix(nDesp, 11)
    Printer.CurrentX = 22 - Printer.TextWidth(sTemp)
    Printer.Print sTemp
    
    
    
    
    
    If (Printer.Height - Printer.CurrentY) <= (4) Then
        Printer.Print
        Printer.Print
        lPrintHeader = True
        Printer.NewPage
    End If
    
Next
Printer.Print

'Printer.Line (1.5, Printer.CurrentY + 0.2)-(19, Printer.CurrentY + 0.2)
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
Printer.Orientation = 2
Printer.Font.Underline = False

'ENCABEZADO

Printer.Font.Bold = False
Printer.Font.Size = 16
Printer.Font.Name = "Tahoma"

Printer.CurrentY = 0.5
Printer.CurrentX = 14.5


'Printer.FontBold = True

Printer.Font.Size = 12
sTemp = "Consulta de entradas y salidas"
Printer.CurrentX = 1
Printer.Print sTemp
sTemp = "Fecha  " & Date
Printer.CurrentX = 1
Printer.Print sTemp
Printer.Print
    



        


        
        
        '.TextMatrix(0, 3) = "Rubro" x5
        '.TextMatrix(0, 4) = "Familia" x7
        '.TextMatrix(0, 5) = "Marca"x10
        '.TextMatrix(0, 6) = "Proveedor" x14
        '.TextMatrix(0, 7) = "Codigo" x16
        '.TextMatrix(0, 8) = "Descripción" x23
        '.TextMatrix(0, 9) = "Entradas" x25
        '.TextMatrix(0, 10) = "Salidas" x27
        '.TextMatrix(0, 11) = "Neto" x29
        


sTemp = "Codigo"
Printer.CurrentX = 2
Printer.Print sTemp;

sTemp = "Descripcion"
Printer.CurrentX = 5
Printer.Print sTemp;
    
sTemp = "Entradas"
Printer.CurrentX = 15
Printer.Print sTemp;
    
    
sTemp = "Salidas"
Printer.CurrentX = 18
Printer.Print sTemp;
    
sTemp = "Neto"
Printer.CurrentX = 21
Printer.Print sTemp
    
    
Printer.Print
    

End Sub






Private Sub Form_Unload(Cancel As Integer)
    On Error Resume Next
    conn.Close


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
    
    
    









