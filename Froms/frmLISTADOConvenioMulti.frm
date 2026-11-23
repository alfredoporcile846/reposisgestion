VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmLISTADOConvenioMulti 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Listado Convenio Multilateral"
   ClientHeight    =   7770
   ClientLeft      =   4425
   ClientTop       =   1440
   ClientWidth     =   12585
   Icon            =   "frmLISTADOConvenioMulti.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7770
   ScaleWidth      =   12585
   Begin VB.Frame Frame3 
      Caption         =   "Provincias"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4575
      Left            =   6360
      TabIndex        =   17
      Top             =   1560
      Width           =   6135
      Begin VB.CommandButton Command6 
         Caption         =   "Quitar marcas"
         Height          =   735
         Left            =   5160
         TabIndex        =   20
         Top             =   960
         Width           =   855
      End
      Begin VB.CommandButton Command5 
         Caption         =   "Marca todos"
         Height          =   735
         Left            =   5160
         TabIndex        =   19
         Top             =   240
         Width           =   855
      End
      Begin MSComctlLib.ListView Listcompbte 
         Height          =   4215
         Left            =   120
         TabIndex        =   18
         Top             =   240
         Width           =   4935
         _ExtentX        =   8705
         _ExtentY        =   7435
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         Checkboxes      =   -1  'True
         FullRowSelect   =   -1  'True
         GridLines       =   -1  'True
         _Version        =   393217
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         BorderStyle     =   1
         Appearance      =   1
         NumItems        =   0
      End
   End
   Begin VB.Frame Frame2 
      Height          =   1095
      Left            =   0
      TabIndex        =   13
      Top             =   6120
      Width           =   12495
      Begin VB.CommandButton btnPDF 
         Caption         =   "&Genera PDF"
         Height          =   735
         Left            =   8990
         Style           =   1  'Graphical
         TabIndex        =   22
         ToolTipText     =   "Exporta el listado a un archivo de Excel"
         Top             =   240
         Width           =   855
      End
      Begin VB.CommandButton BtnexpExcel 
         Caption         =   "&Excel"
         Height          =   735
         Left            =   9840
         Picture         =   "frmLISTADOConvenioMulti.frx":0442
         Style           =   1  'Graphical
         TabIndex        =   16
         ToolTipText     =   "Exporta el listado a un archivo de Excel"
         Top             =   240
         Width           =   855
      End
      Begin VB.CommandButton BtnSalir 
         Cancel          =   -1  'True
         Caption         =   "Salir"
         Height          =   735
         Left            =   11520
         Picture         =   "frmLISTADOConvenioMulti.frx":0884
         Style           =   1  'Graphical
         TabIndex        =   15
         ToolTipText     =   "Sale de la consulta de Stock"
         Top             =   240
         Width           =   855
      End
      Begin VB.CommandButton Command3 
         Caption         =   "&Imprimir"
         Height          =   735
         Left            =   10680
         Picture         =   "frmLISTADOConvenioMulti.frx":0CC6
         Style           =   1  'Graphical
         TabIndex        =   14
         ToolTipText     =   "Imprime el Listado de estado de stock mostrado en pantalla"
         Top             =   240
         Width           =   855
      End
      Begin VB.Label lbltotalnG 
         AutoSize        =   -1  'True
         Caption         =   "0.00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   2760
         TabIndex        =   24
         Top             =   240
         Width           =   540
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Total Neto Gravado:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   120
         TabIndex        =   23
         Top             =   240
         Width           =   2430
      End
   End
   Begin VB.Frame Frame1 
      Height          =   1575
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   12495
      Begin VB.ComboBox cmbIVA 
         Height          =   315
         Left            =   6600
         Style           =   2  'Dropdown List
         TabIndex        =   25
         Top             =   1080
         Width           =   1095
      End
      Begin VB.ComboBox cmbanomes 
         Height          =   315
         Left            =   2280
         Style           =   2  'Dropdown List
         TabIndex        =   12
         Top             =   720
         Width           =   1815
      End
      Begin VB.ComboBox Cmbanocompleto 
         Height          =   315
         Left            =   2280
         Style           =   2  'Dropdown List
         TabIndex        =   11
         Top             =   360
         Width           =   1815
      End
      Begin VB.CommandButton btnprovincias 
         Caption         =   "Provincias"
         Height          =   375
         Left            =   8040
         TabIndex        =   10
         Top             =   360
         Visible         =   0   'False
         Width           =   1815
      End
      Begin VB.CommandButton Command1 
         Caption         =   "&Limpiar"
         Height          =   735
         Left            =   10680
         Picture         =   "frmLISTADOConvenioMulti.frx":1108
         Style           =   1  'Graphical
         TabIndex        =   8
         ToolTipText     =   "Limpia los combos para filtrar datos"
         Top             =   480
         Width           =   855
      End
      Begin VB.CommandButton Command2 
         Caption         =   "&Consultar"
         Default         =   -1  'True
         Height          =   735
         Left            =   11520
         Picture         =   "frmLISTADOConvenioMulti.frx":2356
         Style           =   1  'Graphical
         TabIndex        =   7
         ToolTipText     =   "Realiza la consulta de estado de stock"
         Top             =   480
         Width           =   855
      End
      Begin VB.ComboBox cmbmes 
         Height          =   315
         Left            =   4200
         Style           =   2  'Dropdown List
         TabIndex        =   6
         Top             =   720
         Width           =   1095
      End
      Begin VB.TextBox txtfechahasta 
         Height          =   315
         Left            =   4200
         TabIndex        =   5
         Text            =   "Text1"
         Top             =   1080
         Width           =   1815
      End
      Begin VB.TextBox txtfechadesde 
         Height          =   315
         Left            =   2280
         TabIndex        =   4
         Text            =   "Text1"
         Top             =   1080
         Width           =   1815
      End
      Begin VB.OptionButton OptDefinirPediodo 
         Caption         =   "Definir periodo"
         Height          =   495
         Left            =   240
         TabIndex        =   3
         Top             =   960
         Width           =   1935
      End
      Begin VB.OptionButton OptMescompleto 
         Caption         =   "Mes Completo"
         Height          =   495
         Left            =   240
         TabIndex        =   2
         Top             =   600
         Value           =   -1  'True
         Width           =   1935
      End
      Begin VB.OptionButton Optanocompleto 
         Caption         =   "Anio Completo"
         Height          =   495
         Left            =   240
         TabIndex        =   1
         Top             =   240
         Width           =   1935
      End
      Begin MSComDlg.CommonDialog Controles 
         Left            =   7200
         Top             =   480
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "IVA:"
         Height          =   195
         Left            =   6120
         TabIndex        =   26
         Top             =   1080
         Width           =   300
      End
   End
   Begin MSFlexGridLib.MSFlexGrid Grd 
      Height          =   4575
      Left            =   0
      TabIndex        =   9
      Top             =   1560
      Width           =   6360
      _ExtentX        =   11218
      _ExtentY        =   8070
      _Version        =   393216
      FixedCols       =   0
      AllowBigSelection=   0   'False
   End
   Begin VB.Label lbldetallee 
      AutoSize        =   -1  'True
      BorderStyle     =   1  'Fixed Single
      Height          =   375
      Left            =   0
      TabIndex        =   21
      Top             =   8280
      Width           =   5025
   End
End
Attribute VB_Name = "frmLISTADOConvenioMulti"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit



Dim conn As New ADODB.Connection

Dim i As Integer

Dim lFirstActivate As Boolean



Dim printerpdfsn As Boolean
Dim printeractual As String
Dim printerqueuso As String



Dim aux As String
Dim BL As String

Dim tngravado As Double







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
If Exportar_Excel(NombreArchivo, Me.Grd) Then
    MsgBox " Datos exportados en " & NombreArchivo, vbInformation
End If



cancelar:
Exit Sub

    


End Sub

Private Sub btnPDF_Click()

printerpdfsn = True
Call ImprimirListado


End Sub

Private Sub btnprovincias_Click()

'frmSelectPROVINCIA.Show vbModal

End Sub

Private Sub BtnSalir_Click()

Unload Me


End Sub

Private Sub Command1_Click()

Call LimpioPantalla
Call InitGrid
Call Cargarlist
    
For i = 1 To Me.Listcompbte.ListItems.Count
    Me.Listcompbte.ListItems(i).Checked = True
Next i




End Sub

Private Sub Command2_Click()


Call InitGrid

If Me.lbldetallee.Caption = "" Then
    MsgBox " - Marque una Provincia - ", vbInformation, "Atencion"
    Exit Sub
End If

Call datosbusqueda

End Sub


Private Sub Command3_Click()


printerpdfsn = False
Call ImprimirListado


End Sub

Private Sub Command5_Click()

For i = 1 To Me.Listcompbte.ListItems.Count
    Me.Listcompbte.ListItems(i).Checked = True
    
Next i

Call sumosaldogriil


End Sub

Private Sub Command6_Click()

For i = 1 To Me.Listcompbte.ListItems.Count
    Me.Listcompbte.ListItems(i).Checked = False
    
Next i

Call sumosaldogriil



End Sub

Private Sub Form_Activate()





If lFirstActivate Then
    
    lFirstActivate = False
    
    
    
    printeractual = Printer.DeviceName

    
    
    Set conn = New ADODB.Connection
    conn.ConnectionString = Connect
    conn.Open
    
    'Set rsprovincias = New ADODB.Recordset
    'rsprovincias.Open Allprovincias, conn, adOpenDynamic, adLockOptimistic
    
    
    
    Call LimpioPantalla
    Call InitGrid
    Call ConfListcompbte
    Call Cargarlist
    
    
    
    For i = 1 To Me.Listcompbte.ListItems.Count
        Me.Listcompbte.ListItems(i).Checked = True
    Next i

    Call sumosaldogriil

    
    
    
End If






End Sub

Private Sub Form_Load()








Call CenterWin(Me)
lFirstActivate = True





    Call PieDeFormulario(Me)
End Sub

Private Sub Form_Unload(Cancel As Integer)

    On Error Resume Next
    conn.Close
    


End Sub











Private Sub LimpioPantalla()


Me.txtfechadesde.Text = ""
Me.txtfechahasta.Text = ""
Call llenocomb


End Sub











Private Sub llenocomb()
    
    
    
    Me.Cmbanocompleto.Clear
    Me.cmbanomes.Clear
    Me.cmbmes.Clear
    
    Me.cmbIVA.Clear
    
    
    
    
    Dim i As Integer
    For i = 1 To 12
        Me.cmbmes.AddItem Format(i, "00")
    Next i
    
    For i = 1990 To 2050
        Me.Cmbanocompleto.AddItem i
        Me.cmbanomes.AddItem i
        
    Next i
    
    
    
    
    
    Me.Cmbanocompleto.Text = Year(Date)
    Me.cmbanomes.Text = Year(Date)
    i = Format(Now, "mm")
    Me.cmbmes.Text = Format(i, "00")
    
    
    Me.cmbIVA.AddItem "10.5"
    Me.cmbIVA.AddItem "21"
    Me.cmbIVA.Text = "10.5"
    
    
    
End Sub








Private Sub InitGrid()
    Dim nDesp As Long
    Dim s As Integer
    
    With Grd
        .Clear
        .Cols = 6
        .Rows = 1
        .Font.Size = 8
        
        .TextMatrix(0, 0) = ""
        .TextMatrix(0, 1) = ""
        .TextMatrix(0, 2) = "Provincia"
        .TextMatrix(0, 3) = "Mes"
        .TextMatrix(0, 4) = "Neto Gravado"
        
        
        .ColWidth(0) = 0
        .ColWidth(1) = 0
        .ColWidth(2) = 3500
        .ColWidth(3) = 600
        .ColWidth(4) = 1700
        .ColWidth(5) = 0
        
        .ColAlignment(1) = 1
        .ColAlignment(2) = 1
        .ColAlignment(3) = 1
        .ColAlignment(4) = 7
        
        
        For s = 0 To 5
            .Row = 0
            .Col = s
            .CellFontBold = True
            .CellBackColor = vbCyan
        Next s

        
    
    
    
    End With
End Sub


















Private Sub Listcompbte_ItemCheck(ByVal Item As MSComctlLib.ListItem)

    If Item.Checked = True Then
        Item.Selected = True
    Else
        Item.Selected = False
    End If
    Call sumosaldogriil


End Sub

Private Sub txtfechadesde_KeyPress(KeyAscii As Integer)

     
     
     KeyAscii = fmtFecha(txtfechadesde, KeyAscii)
     


End Sub

Private Sub txtfechahasta_KeyPress(KeyAscii As Integer)

     KeyAscii = fmtFecha(txtfechahasta, KeyAscii)


End Sub




Private Sub Cargarlist()
    Dim indice As Integer
    
    Dim rs As New ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim sql As String
    
    
    sql = " SELECT Provincias.Id, Provincias.Codigo, Provincias.Descripcion " & _
          " From Provincias ORDER BY Provincias.Descripcion  "
    
    
    rs.Open sql, conn, adOpenDynamic, adLockOptimistic

    If (rs.BOF And rs.EOF) = False Then
        rs.MoveFirst
        indice = 1
        
        Listcompbte.ListItems.Clear
        Do While Not rs.EOF
            Listcompbte.ListItems.Add , , ""
            Listcompbte.ListItems(indice).SubItems(1) = rs.Fields!Id
            Listcompbte.ListItems(indice).SubItems(2) = rs.Fields!Descripcion
            rs.MoveNext
            indice = indice + 1
        Loop
        Listcompbte.Refresh
    Else
        Listcompbte.ListItems.Clear
    End If
    
    rs.Close
    
    
End Sub










Private Sub ConfListcompbte()

    With Me.Listcompbte
        
        
        
        
        
        '.ListItems.Clear
        
        
        ' El tipo de Listview que queremos es del tipo "reporte"
        .View = lvwReport
        ' Que muestre las líneas de separación entre datos
        .Gridlines = True
        ' Que no se puedan modificar los datos del listview
        .LabelEdit = lvwManual
        ' Añadimos las cabeceras
        .ColumnHeaders.Add , , "", 400
        .ColumnHeaders.Add , , "ID", 0
        .ColumnHeaders.Add , , "Nombre", 3000, lvwColumnLeft
        
        '.ColumnHeaders.Add , , "Tipo", 800, lvwColumnLeft
        '.ColumnHeaders.Add , , "Nro", 1500, lvwColumnLeft
        '.ColumnHeaders.Add , , "Nombre", 2400, lvwColumnLeft
        '.ColumnHeaders.Add , , "IVA", 1200, lvwColumnLeft
        '.ColumnHeaders.Add , , "CUIT", 1400, lvwColumnLeft
        '.ColumnHeaders.Add , , "Importe", 1200, lvwColumnRight
        '.ColumnHeaders.Add , , "CAE", 1500, lvwColumnLeft
        '.ColumnHeaders.Add , , "Nro_FE ", 1200, lvwColumnLeft
        '.ColumnHeaders.Add , , "Vto_CAE", 1000, lvwColumnLeft
        '.ColumnHeaders.Add , , "", 500, lvwColumnLeft
        '.ColumnHeaders.Add , , "", 0, lvwColumnLeft
        
    End With

End Sub





Private Sub sumosaldogriil()


Dim i As Integer

Me.lbldetallee.Caption = ""

For i = 1 To Me.Listcompbte.ListItems.Count
    If Me.Listcompbte.ListItems(i).Checked = True Then
       Me.lbldetallee.Caption = Me.lbldetallee.Caption & "'" & Me.Listcompbte.ListItems(i).SubItems(2) & "'" & ","
    End If
Next i



End Sub









Private Sub datosbusquedaoldddddk()
    Dim indice As Integer
    
    Dim rs As New ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim sql As String
    
    
    tngravado = 0
    
    
    
    If Me.Optanocompleto.Value = True Then
        
        sql = " SELECT Ctacte.Provincia, Format([ctacte].[fecha],'YYYY') AS fAno, Ctacte.Autorizado, Sum(IIf([ctacte].[tipo]=1,[ctacte].[neto],[ctacte].[neto]*-1)) AS Tiponeto " & _
              " From Ctacte " & _
              " Where (((Ctacte.Tipo) = 1 Or (Ctacte.Tipo) = 3)) " & _
              " GROUP BY Ctacte.Provincia, Format([ctacte].[fecha],'YYYY'), Ctacte.Autorizado " & _
              " HAVING (((Ctacte.Provincia) In ( " & Me.lbldetallee.Caption & " )) AND ((Format([ctacte].[fecha],'YYYY'))= '" & Cmbanocompleto.Text & "' ) AND ((Ctacte.Autorizado)=True)) " & _
              " ORDER BY Ctacte.Provincia "

    
    
    
    ElseIf Me.OptMescompleto.Value = True Then
        
        sql = " SELECT Ctacte.Provincia, Format([ctacte].[fecha],'MM') AS fmes, Format([ctacte].[fecha],'YYYY') AS fAno, Ctacte.Autorizado, Sum(IIf([ctacte].[tipo]=1,[ctacte].[neto],[ctacte].[neto]*-1)) AS Tiponeto " & _
              " From Ctacte " & _
              " Where (((Ctacte.Tipo) = 1 Or (Ctacte.Tipo) = 3)) " & _
              " GROUP BY Ctacte.Provincia, Format([ctacte].[fecha],'MM'), Format([ctacte].[fecha],'YYYY'), Ctacte.Autorizado " & _
              " HAVING (((Ctacte.Provincia) In ( " & Me.lbldetallee.Caption & "  )) AND ((Format([ctacte].[fecha],'MM'))= '" & Me.cmbmes.Text & "' ) AND ((Format([ctacte].[fecha],'YYYY'))= '" & Me.cmbanomes.Text & "') AND ((Ctacte.Autorizado)=True)) " & _
              " ORDER BY Ctacte.Provincia "

    
    
    ElseIf Me.OptDefinirPediodo.Value = True Then
    
        
        sql = " SELECT Ctacte.Provincia, Ctacte.Autorizado, Sum(IIf([ctacte].[tipo]=1,[ctacte].[neto],[ctacte].[neto]*-1)) AS Tiponeto " & _
              " From Ctacte " & _
              " WHERE (((Ctacte.Tipo)=1 Or (Ctacte.Tipo)=3) AND ((Ctacte.Fecha) Between    #" & Format(txtfechadesde.Text, "mm/dd/yyyy") & "#" & " and # " & Format(txtfechahasta.Text, "mm/dd/yyyy") & "#)) " & _
              " GROUP BY Ctacte.Provincia, Ctacte.Autorizado " & _
              " HAVING (((Ctacte.Provincia) In (  " & Me.lbldetallee.Caption & "  )) AND ((Ctacte.Autorizado)=True)) " & _
              " ORDER BY Ctacte.Provincia "

    
    
    
    
    
    
    End If
    
    
    
    
    rs.Open sql, conn, adOpenDynamic, adLockOptimistic

    If (rs.BOF And rs.EOF) = False Then
        rs.MoveFirst
        
        
        Do While Not rs.EOF
            Me.Grd.AddItem "" & vbTab & ""
            
            Me.Grd.TextMatrix(Me.Grd.Rows - 1, 2) = rs.Fields!Provincia
            Me.Grd.TextMatrix(Me.Grd.Rows - 1, 3) = Format(rs.Fields!Tiponeto, fmtIMPORTE2)
            
            
                    
            tngravado = tngravado + rs.Fields!Tiponeto
            
            
        
            rs.MoveNext
        Loop
    End If
    rs.Close
    
    lbltotalnG.Caption = Format(tngravado, fmtIMPORTE2)
    
    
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
          
          
        
        
        
        'para formatear a fecha:
        'objXL.Columns(x).Select
        'objXL.Selection.NumberFormat = "dd/MM/yyyy"

        'x es el numero de columna que quereis formatear y objXL el objeto Excel que habeis creado.
        
        
        
          
          
        ' -- Bucle para Exportar los datos
        With FlexGrid
            For Fila = 0 To .Rows - 1
                For Columna = 0 To .Cols - 1
                    
                    'o_Hoja.
                    
                    If Columna = 1 And Fila >= 1 Then
                        o_Hoja.Cells(Fila + 1, Columna + 1).Value = .TextMatrix(Fila, Columna) & "."
                        
                        'o_Excel.Columns(Columna).Select
                        'o_Excel.Selection.NumberFormat = "DD/MM/AAAA"

                    
                    
                    Else
                        o_Hoja.Cells(Fila + 1, Columna + 1).Value = .TextMatrix(Fila, Columna)
                    End If
                    'MsgBox o_Hoja.Cells(Fila + 1, Columna + 1).Value
                
                Next Columna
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
    
    














Private Sub ImprimirListado()


Dim nDesp As Long
Dim sTemp As String
Dim lPrintHeader As Boolean


If printerpdfsn = False Then
    printerqueuso = printeractual
Else
    printerqueuso = "MagicPDF"
End If
    
    


Dim Prt As Printer
' Establece la impresora que se utilizará para imprimir
For Each Prt In Printers
    If Prt.DeviceName = printerqueuso Then
        Set Printer = Prt
    End If
Next


Printer.Orientation = 1
Printer.PaperSize = vbPRPSA4
Printer.ScaleMode = vbCentimeters


BL$ = "                                                                                            "

lPrintHeader = True
    
    
For nDesp = 1 To Grd.Rows - 1
    If lPrintHeader Then
        Call PrintHead
        lPrintHeader = False
    End If
    Printer.FontBold = False
    Printer.Font.Bold = False
    Printer.Font.Size = 8
    Printer.Font.Name = "Tahoma"

    
      
      
    'Printer.CurrentX = 2.9
    'Printer.Print Left$(GridIva.TextMatrix(nLinea, 4) & "" + BL$, 30);
  
      
      
      
      
      
      
        
    sTemp = Left$(Grd.TextMatrix(nDesp, 2) & "" + BL$, 35)
    Printer.CurrentX = 0
    Printer.Print sTemp;
    
    
    aux = Right("000,000.00", Len(Format(Grd.TextMatrix(nDesp, 3), "#,##0.00")))
    Printer.CurrentX = 11 + Printer.TextWidth("000,000.00") - Printer.TextWidth(aux)
    Printer.Print Format(Grd.TextMatrix(nDesp, 3), "#,##0.00")

            
            
            
            
            
            
    If (Printer.Height - Printer.CurrentY) <= (5) Then
        lPrintHeader = True
        Printer.NewPage
    End If
    
Next






Printer.CurrentY = Printer.CurrentY + 0.5
Printer.Line (0, Printer.CurrentY)-(Printer.ScaleWidth, Printer.CurrentY)
Printer.CurrentY = Printer.CurrentY + 0.2

Printer.CurrentX = 0
Printer.Print "Total Neto Gravado:";
aux = Right("000,000.00", Len(Format(Me.lbltotalnG.Caption, "#,##0.00")))
Printer.CurrentX = 11 + Printer.TextWidth("000,000.00") - Printer.TextWidth(aux)
Printer.Print Format(Me.lbltotalnG.Caption, "#,##0.00")

Printer.CurrentY = Printer.CurrentY + 0.2
Printer.Line (0, Printer.CurrentY)-(Printer.ScaleWidth, Printer.CurrentY)




    
    
    




Printer.EndDoc



End Sub




















Private Sub PrintHead()

Dim sTitulo As String
    


Printer.PaperSize = vbPRPSA4
Printer.ScaleMode = vbCentimeters
Printer.Orientation = 1


Printer.FontName = "MS Sans Serif"
Printer.FontSize = 14
Printer.FontBold = True
    
sTitulo = " MAC S.A. "
Printer.CurrentY = 0.2
Printer.CurrentX = (Printer.ScaleWidth - Printer.TextWidth(sTitulo)) / 2
Printer.Print sTitulo
    
    
Printer.FontBold = True
Printer.FontSize = 10
sTitulo = "Resumen de facturación por provincia"
Printer.CurrentX = (Printer.ScaleWidth - Printer.TextWidth(sTitulo)) / 2
Printer.Print sTitulo
    
Printer.CurrentY = Printer.CurrentY + 0.5



Printer.CurrentX = 0
'Printer.Print "Desde: " & txtdesde.Text & " hasta el: " & txthasta.Text;


If Me.Optanocompleto.Value = True Then
    Printer.Print "Periodo Anio " & Me.Cmbanocompleto.Text;
ElseIf Me.OptMescompleto.Value = True Then
    Printer.Print "Periodo Mes " & Me.cmbmes.Text & " del Anio " & Me.cmbanomes.Text;
ElseIf Me.OptDefinirPediodo.Value = True Then
    Printer.Print "Desde: " & Me.txtfechadesde.Text & " hasta el: " & Me.txtfechahasta.Text;
End If



Printer.CurrentX = 18
Printer.Print "Pagina: " & Printer.Page
    


Printer.FontSize = 8
Printer.CurrentY = Printer.CurrentY + 0.3
Printer.Line (0, Printer.CurrentY)-(Printer.ScaleWidth, Printer.CurrentY)

    
Printer.CurrentY = Printer.CurrentY + 0.2
    
    


Printer.CurrentX = 0
Printer.Print "Provincia";

Printer.CurrentX = 11
Printer.Print "Neto Gravado"


Printer.CurrentY = Printer.CurrentY + 0.4
Printer.Line (0, Printer.CurrentY)-(Printer.ScaleWidth, Printer.CurrentY)
Printer.CurrentY = Printer.CurrentY + 0.2
    
    
    
End Sub


















Private Sub datosbusqueda()
    Dim indice As Integer
    
    Dim rs As New ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim sql As String
    
    
    tngravado = 0
    
    
    
    If Me.Optanocompleto.Value = True Then
        
        'sql = " SELECT Ctacte.Provincia, Format([ctacte].[fecha],'YYYY') AS fAno, Ctacte.Autorizado, Sum(IIf([ctacte].[tipo]=1,[ctacte].[neto],[ctacte].[neto]*-1)) AS Tiponeto " & _
              " From Ctacte " & _
              " Where (((Ctacte.Tipo) = 1 Or (Ctacte.Tipo) = 3)) " & _
              " GROUP BY Ctacte.Provincia, Format([ctacte].[fecha],'YYYY'), Ctacte.Autorizado " & _
              " HAVING (((Ctacte.Provincia) In ( " & Me.lbldetallee.Caption & " )) AND ((Format([ctacte].[fecha],'YYYY'))= '" & Cmbanocompleto.Text & "' ) AND ((Ctacte.Autorizado)=True)) " & _
              " ORDER BY Ctacte.Provincia "

        'sql = "  SELECT  Ctacte.Provincia, Format([ctacte].[fecha],'MM') AS fmes, Format([ctacte].[fecha],'YYYY') AS fAno, Ctacte.Autorizado, Sum(IIf([ctacte].[tipo]=3,[ctacte].[neto]*-1,[ctacte].[neto])) AS Tiponeto, Sum(IIf([ctacte].[tipo]=3,[ctacte].[total]*-1,[ctacte].[total])) AS Ttotal " & _
              " From Ctacte " & _
              " Where (  " & IIf(Me.cmbIVA.Text = "21", "((Ctacte.IVA21) > 0) AND ", " ((Ctacte.IVA21)=0) AND  ") & "    ((Ctacte.Tipo) = 1 Or (Ctacte.Tipo) = 3 Or (Ctacte.Tipo) = 2)) " & _
              " GROUP BY Ctacte.Provincia, Format([ctacte].[fecha],'MM'), Format([ctacte].[fecha],'YYYY'), Ctacte.Autorizado " & _
              " HAVING (((Ctacte.Provincia) In ( " & Me.lbldetallee.Caption & " )) AND ((Format([ctacte].[fecha],'YYYY'))= '" & Cmbanocompleto.Text & "' ) AND ((Ctacte.Autorizado)=True)) " & _
              " ORDER BY Ctacte.Provincia "

        'Exit Sub
        
        
        
        
        
        
        
        sql = " SELECT Ctacte.Provincia, Format([ctacte].[fecha],'MM') AS fmes, Format([ctacte].[fecha],'YYYY') AS fAno, Ctacte.Autorizado, Sum(IIf([ctacte].[letra]='A',IIf([ctacte].[tipo]=3,[ctacte].[neto]*-1,[ctacte].[neto]),IIf([ctacte].[tipo]=3,([ctacte].[neto]/1.21)*-1,[ctacte].[neto]/1.21))) AS Tiponeto, Sum(IIf([ctacte].[tipo]=3,[ctacte].[total]*-1,[ctacte].[total])) AS Ttotal " & _
              " From ctacte " & _
              " Where (((ctacte.Tipo) = 1 Or (ctacte.Tipo) = 3 Or (ctacte.Tipo) = 2)) " & _
              " GROUP BY Ctacte.Provincia, Format([ctacte].[fecha],'MM'), Format([ctacte].[fecha],'YYYY'), Ctacte.Autorizado " & _
              " HAVING (((Format([ctacte].[fecha],'YYYY'))=2019) AND ((Ctacte.Autorizado)=True)) " & _
              " ORDER BY Format([ctacte].[fecha],'MM') "
        
        
        
        
        
        
        
        
        
        
        
        
    
    ElseIf Me.OptMescompleto.Value = True Then
        
        
        
        'sql = " SELECT Ctacte.Provincia, Format([ctacte].[fecha],'MM') AS fmes, Format([ctacte].[fecha],'YYYY') AS fAno, Ctacte.Autorizado, Sum(IIf([ctacte].[tipo]=1,[ctacte].[neto],[ctacte].[neto]*-1)) AS Tiponeto " & _
              " From Ctacte " & _
              " Where (((Ctacte.Tipo) = 1 Or (Ctacte.Tipo) = 3)) " & _
              " GROUP BY Ctacte.Provincia, Format([ctacte].[fecha],'MM'), Format([ctacte].[fecha],'YYYY'), Ctacte.Autorizado " & _
              " HAVING (((Ctacte.Provincia) In ( " & Me.lbldetallee.Caption & "  )) AND ((Format([ctacte].[fecha],'MM'))= '" & Me.cmbmes.Text & "' ) AND ((Format([ctacte].[fecha],'YYYY'))= '" & Me.cmbanomes.Text & "') AND ((Ctacte.Autorizado)=True)) " & _
              " ORDER BY Ctacte.Provincia "

    
        'sql = "  SELECT  Ctacte.Provincia, Format([ctacte].[fecha],'MM') AS fmes, Format([ctacte].[fecha],'YYYY') AS fAno, Ctacte.Autorizado, Sum(IIf([ctacte].[tipo]=3,[ctacte].[neto]*-1,[ctacte].[neto])) AS Tiponeto, Sum(IIf([ctacte].[tipo]=3,[ctacte].[total]*-1,[ctacte].[total])) AS Ttotal " & _
              " From Ctacte " & _
              " Where ( " & IIf(Me.cmbIVA.Text = "21", "((Ctacte.IVA21)>0) AND ", " ((Ctacte.IVA21)=0) AND  ") & " ((Ctacte.Tipo) = 1 Or (Ctacte.Tipo) = 3 Or (Ctacte.Tipo) = 2)) " & _
              " GROUP BY Ctacte.Provincia, Format([ctacte].[fecha],'MM'), Format([ctacte].[fecha],'YYYY'), Ctacte.Autorizado " & _
              " HAVING (((Ctacte.Provincia) In ( " & Me.lbldetallee.Caption & "  )) AND ((Format([ctacte].[fecha],'MM'))= '" & Me.cmbmes.Text & "' ) AND ((Format([ctacte].[fecha],'YYYY'))= '" & Me.cmbanomes.Text & "') AND ((Ctacte.Autorizado)=True)) " & _
              " ORDER BY Ctacte.Provincia "

    
    
    
    
    
            
            
         sql = " SELECT Ctacte.Provincia, Format([ctacte].[fecha],'MM') AS fmes, Format([ctacte].[fecha],'YYYY') AS fAno, Ctacte.Autorizado, Sum(IIf([ctacte].[tipo]=3,[ctacte].[neto]*-1,[ctacte].[neto])) AS Tiponeto, Sum(IIf([ctacte].[tipo]=3,[ctacte].[total]*-1,[ctacte].[total])) AS Ttotal, Sum(IIf([ctacte].[tipo]=3,[ctacte].[retenibr]*-1,[ctacte].[retenibr])) AS TtotalIIBB, Sum(IIf([ctacte].[tipo]=3,[ctacte].[NetoNoGrav]*-1,[ctacte].[NetoNoGrav])) AS TtotalNOGrav " & _
               " From Ctacte " & _
               " GROUP BY Ctacte.Provincia, Format([ctacte].[fecha],'MM'), Format([ctacte].[fecha],'YYYY'), Ctacte.Autorizado " & _
               " HAVING (((Ctacte.Provincia) In ( " & Me.lbldetallee.Caption & "  )) AND ((Format([ctacte].[fecha],'MM'))= '" & Me.cmbmes.Text & "' ) AND ((Format([ctacte].[fecha],'YYYY'))= '" & Me.cmbanomes.Text & "') AND ((Ctacte.Autorizado)=True)) " & _
               " ORDER BY Ctacte.Provincia "

            
    
    
    
    
    
    
    
    
    
    
    ElseIf Me.OptDefinirPediodo.Value = True Then
        
        Exit Sub
        
        
        
        'sql = " SELECT Ctacte.Provincia, Ctacte.Autorizado, Sum(IIf([ctacte].[tipo]=1,[ctacte].[neto],[ctacte].[neto]*-1)) AS Tiponeto " & _
              " From Ctacte " & _
              " WHERE (((Ctacte.Tipo)=1 Or (Ctacte.Tipo)=3) AND ((Ctacte.Fecha) Between    #" & Format(txtfechadesde.Text, "mm/dd/yyyy") & "#" & " and # " & Format(txtfechahasta.Text, "mm/dd/yyyy") & "#)) " & _
              " GROUP BY Ctacte.Provincia, Ctacte.Autorizado " & _
              " HAVING (((Ctacte.Provincia) In (  " & Me.lbldetallee.Caption & "  )) AND ((Ctacte.Autorizado)=True)) " & _
              " ORDER BY Ctacte.Provincia "

    
        'sql = "  SELECT  Ctacte.Provincia, Format([ctacte].[fecha],'MM') AS fmes, Format([ctacte].[fecha],'YYYY') AS fAno, Ctacte.Autorizado, Sum(IIf([ctacte].[tipo]=3,[ctacte].[neto]*-1,[ctacte].[neto])) AS Tiponeto, Sum(IIf([ctacte].[tipo]=3,[ctacte].[total]*-1,[ctacte].[total])) AS Ttotal " & _
              " From Ctacte " & _
              " Where ( " & IIf(Me.cmbIVA.Text = "21", " ((Ctacte.IVA21)>0) AND ", " ((Ctacte.IVA21)=0) AND ") & " ((Ctacte.Tipo) = 1 Or (Ctacte.Tipo) = 3 Or (Ctacte.Tipo) = 2)) " & _
              " GROUP BY Ctacte.Provincia, Format([ctacte].[fecha],'MM'), Format([ctacte].[fecha],'YYYY'), Ctacte.Autorizado " & _
              " HAVING (((Ctacte.Provincia) In (  " & Me.lbldetallee.Caption & "  )) AND ((Ctacte.Autorizado)=True)) " & _
              " ORDER BY Ctacte.Provincia "
    
    
    
    End If
    
    
    
    
    rs.Open sql, conn, adOpenDynamic, adLockOptimistic

    If (rs.BOF And rs.EOF) = False Then
        rs.MoveFirst
        
        
        Do While Not rs.EOF
            
            
            
            Me.Grd.AddItem "" & vbTab & ""
            
            
            Me.Grd.TextMatrix(Me.Grd.Rows - 1, 2) = rs.Fields!Provincia
            
            'If Me.cmbIVA.Text = "21" Then
                
                'Grd.TextMatrix(Me.Grd.Rows - 1, 3) = ((rs.Fields!ttotal - rs.Fields!TtotalNOGrav - rs.Fields!TtotalIIBB) / 1.21)
                
                
                Grd.TextMatrix(Me.Grd.Rows - 1, 3) = rs.Fields!fmes
                
                Grd.TextMatrix(Me.Grd.Rows - 1, 4) = Format(rs.Fields!Tiponeto, fmtIMPORTE2)
                
                
                'Grd.TextMatrix(Me.Grd.Rows - 1, 3) = Format(Grd.TextMatrix(Me.Grd.Rows - 1, 3), fmtIMPORTE2)
                
                
                'tngravado = tngravado + ((rs.Fields!ttotal - rs.Fields!TtotalNOGrav - rs.Fields!TtotalIIBB) / 1.21)
                tngravado = tngravado + rs.Fields!Tiponeto
                
                'tngravado = Format(tngravado, fmtIMPORTE2)
                
            
            'Else
                
            '    Me.Grd.TextMatrix(Me.Grd.Rows - 1, 3) = Format(rs.Fields!ttotal / 1.105, fmtIMPORTE2)
                'Me.Grd.TextMatrix(Me.Grd.Rows - 1, 3) = Format(rs.Fields!Tiponeto, fmtIMPORTE2)
            '    tngravado = tngravado + rs.Fields!ttotal / 1.105
                'tngravado = tngravado + rs.Fields!Tiponeto
             
            'End If
            
            
            
            rs.MoveNext
        Loop
    End If
    rs.Close
    
    lbltotalnG.Caption = tngravado
    
    
End Sub










