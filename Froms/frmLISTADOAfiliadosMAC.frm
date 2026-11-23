VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Begin VB.Form frmLISTADOClientesPropeg 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "   Listado de Clientes"
   ClientHeight    =   9210
   ClientLeft      =   6300
   ClientTop       =   1890
   ClientWidth     =   13995
   Icon            =   "frmLISTADOAfiliadosMAC.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   0
   ScaleWidth      =   0
   Begin VB.CommandButton Command3 
      Height          =   315
      Left            =   12960
      Picture         =   "frmLISTADOAfiliadosMAC.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   40
      Top             =   3120
      Width           =   375
   End
   Begin VB.ComboBox cmbestado 
      Height          =   315
      Left            =   8280
      Style           =   2  'Dropdown List
      TabIndex        =   30
      Top             =   2040
      Width           =   1695
   End
   Begin VB.CommandButton BtnCantLetras 
      Caption         =   "Letras por Cols"
      Height          =   375
      Left            =   7320
      TabIndex        =   29
      Top             =   360
      Width           =   1335
   End
   Begin VB.PictureBox Picture1 
      Height          =   705
      Left            =   15840
      Picture         =   "frmLISTADOAfiliadosMAC.frx":09CC
      ScaleHeight     =   645
      ScaleWidth      =   1455
      TabIndex        =   28
      Top             =   240
      Visible         =   0   'False
      Width           =   1515
   End
   Begin Threed.SSCommand SSBtnADD 
      Height          =   375
      Left            =   3120
      TabIndex        =   15
      Top             =   1200
      Width           =   375
      _Version        =   65536
      _ExtentX        =   661
      _ExtentY        =   661
      _StockProps     =   78
      Caption         =   ">"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.ComboBox cmbOrden 
      Height          =   315
      Left            =   15840
      Style           =   2  'Dropdown List
      TabIndex        =   13
      Top             =   960
      Width           =   2295
   End
   Begin VB.ComboBox cmbListcampos 
      Height          =   315
      Left            =   16320
      Style           =   2  'Dropdown List
      TabIndex        =   12
      Top             =   1680
      Width           =   2415
   End
   Begin VB.CommandButton Command2 
      Caption         =   "&Consultar"
      Default         =   -1  'True
      Height          =   735
      Left            =   12840
      Picture         =   "frmLISTADOAfiliadosMAC.frx":1970
      Style           =   1  'Graphical
      TabIndex        =   10
      ToolTipText     =   "Realiza la consulta de estado de stock"
      Top             =   360
      Width           =   855
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Limpiar"
      Height          =   735
      Left            =   12840
      Picture         =   "frmLISTADOAfiliadosMAC.frx":2C96
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Limpia los combos para filtrar datos"
      Top             =   1200
      Width           =   855
   End
   Begin Threed.SSCommand SSBtnProvincias 
      Height          =   495
      Left            =   7320
      TabIndex        =   6
      Top             =   840
      Width           =   1335
      _Version        =   65536
      _ExtentX        =   2355
      _ExtentY        =   873
      _StockProps     =   78
      Caption         =   "Provincias"
   End
   Begin VB.CheckBox CheckDadosdeBaja 
      Caption         =   "Incluir dados de baja"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   16800
      TabIndex        =   5
      Top             =   2760
      Width           =   2895
   End
   Begin VB.Frame Frame2 
      Height          =   855
      Left            =   0
      TabIndex        =   0
      Top             =   8160
      Width           =   13935
      Begin VB.CommandButton BtnImprimir 
         Caption         =   "&Imprimir"
         Height          =   735
         Left            =   12120
         Picture         =   "frmLISTADOAfiliadosMAC.frx":3EE4
         Style           =   1  'Graphical
         TabIndex        =   4
         ToolTipText     =   "Imprime el Listado de estado de stock mostrado en pantalla"
         Top             =   120
         Width           =   855
      End
      Begin VB.CommandButton BtnSalir 
         Cancel          =   -1  'True
         Caption         =   "Salir"
         Height          =   735
         Left            =   12960
         Picture         =   "frmLISTADOAfiliadosMAC.frx":4326
         Style           =   1  'Graphical
         TabIndex        =   3
         ToolTipText     =   "Sale de la consulta de Stock"
         Top             =   120
         Width           =   855
      End
      Begin VB.CommandButton BtnexpExcel 
         Caption         =   "&Excel"
         Height          =   735
         Left            =   11280
         Picture         =   "frmLISTADOAfiliadosMAC.frx":4768
         Style           =   1  'Graphical
         TabIndex        =   2
         ToolTipText     =   "Exporta el listado a un archivo de Excel"
         Top             =   120
         Width           =   855
      End
      Begin VB.CommandButton btnPDF 
         Caption         =   "&Genera PDF"
         Height          =   735
         Left            =   10440
         Style           =   1  'Graphical
         TabIndex        =   1
         ToolTipText     =   "Exporta el listado a un archivo de Excel"
         Top             =   120
         Width           =   855
      End
      Begin VB.Label lbltotalReg 
         AutoSize        =   -1  'True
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
         Height          =   195
         Left            =   1200
         TabIndex        =   37
         Top             =   240
         Width           =   840
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Registros:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   120
         TabIndex        =   36
         Top             =   240
         Width           =   870
      End
   End
   Begin Threed.SSCommand SSBtnPosiciondeIVA 
      Height          =   495
      Left            =   8640
      TabIndex        =   7
      Top             =   840
      Width           =   1335
      _Version        =   65536
      _ExtentX        =   2355
      _ExtentY        =   873
      _StockProps     =   78
      Caption         =   "Posicion de IVA"
   End
   Begin MSFlexGridLib.MSFlexGrid Grd 
      Height          =   4575
      Left            =   0
      TabIndex        =   11
      Top             =   3480
      Width           =   13920
      _ExtentX        =   24553
      _ExtentY        =   8070
      _Version        =   393216
      FixedCols       =   0
      BackColorBkg    =   16777215
      AllowBigSelection=   0   'False
      AllowUserResizing=   1
   End
   Begin MSFlexGridLib.MSFlexGrid Gridcamposelegidos 
      Height          =   2895
      Left            =   3600
      TabIndex        =   14
      Top             =   240
      Width           =   3600
      _ExtentX        =   6350
      _ExtentY        =   5106
      _Version        =   393216
      FixedRows       =   0
      FixedCols       =   0
      BackColorBkg    =   16777215
      AllowBigSelection=   0   'False
      GridLines       =   0
   End
   Begin Threed.SSCommand SSBtnQuitar 
      Height          =   375
      Left            =   3120
      TabIndex        =   16
      Top             =   1560
      Width           =   375
      _Version        =   65536
      _ExtentX        =   661
      _ExtentY        =   661
      _StockProps     =   78
      Caption         =   "<"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSFlexGridLib.MSFlexGrid GridcamposDisponibles 
      Height          =   2895
      Left            =   0
      TabIndex        =   19
      Top             =   240
      Width           =   3000
      _ExtentX        =   5292
      _ExtentY        =   5106
      _Version        =   393216
      FixedRows       =   0
      FixedCols       =   0
      BackColorBkg    =   16777215
      AllowBigSelection=   0   'False
      GridLines       =   0
   End
   Begin Threed.SSCommand SSBtnADDTodo 
      Height          =   375
      Left            =   3120
      TabIndex        =   26
      Top             =   2400
      Width           =   375
      _Version        =   65536
      _ExtentX        =   661
      _ExtentY        =   661
      _StockProps     =   78
      Caption         =   ">>"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin Threed.SSCommand SSBtnQuitarTodo 
      Height          =   375
      Left            =   3120
      TabIndex        =   27
      Top             =   2760
      Width           =   375
      _Version        =   65536
      _ExtentX        =   661
      _ExtentY        =   661
      _StockProps     =   78
      Caption         =   "<<"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSComDlg.CommonDialog Controles 
      Left            =   15840
      Top             =   5640
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin Threed.SSCommand BtnOrdenarr 
      Height          =   315
      Left            =   13320
      TabIndex        =   31
      Top             =   3120
      Width           =   375
      _Version        =   65536
      _ExtentX        =   661
      _ExtentY        =   556
      _StockProps     =   78
      Caption         =   "...."
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin Threed.SSCommand BtnVendedores 
      Height          =   495
      Left            =   9960
      TabIndex        =   32
      Top             =   840
      Width           =   1335
      _Version        =   65536
      _ExtentX        =   2355
      _ExtentY        =   873
      _StockProps     =   78
      Caption         =   "Vendedores"
   End
   Begin Threed.SSCommand BtnTransporte 
      Height          =   495
      Left            =   7320
      TabIndex        =   35
      Top             =   1320
      Width           =   1335
      _Version        =   65536
      _ExtentX        =   2355
      _ExtentY        =   873
      _StockProps     =   78
      Caption         =   "Transporte"
   End
   Begin VB.Label lblOrdenar 
      BorderStyle     =   1  'Fixed Single
      Height          =   315
      Left            =   0
      TabIndex        =   41
      Top             =   3120
      Width           =   12975
   End
   Begin VB.Label lblfiltroTransporteee 
      BorderStyle     =   1  'Fixed Single
      Height          =   255
      Left            =   16440
      TabIndex        =   39
      Top             =   7440
      Width           =   2415
   End
   Begin VB.Label lblfiltroVendedor 
      BorderStyle     =   1  'Fixed Single
      Height          =   255
      Left            =   15600
      TabIndex        =   38
      Top             =   6720
      Width           =   2415
   End
   Begin VB.Label lblordennn 
      BorderStyle     =   1  'Fixed Single
      Height          =   255
      Left            =   15480
      TabIndex        =   34
      Top             =   3120
      Width           =   2415
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Estado:"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   7320
      TabIndex        =   33
      Top             =   2040
      Width           =   765
   End
   Begin VB.Label lblfiltrobajaSN 
      BorderStyle     =   1  'Fixed Single
      Caption         =   "((Afiliados.Estado) In ('Activo'))"
      Height          =   255
      Left            =   16800
      TabIndex        =   25
      Top             =   5160
      Width           =   3495
   End
   Begin VB.Label lblfiltroSeguro 
      BorderStyle     =   1  'Fixed Single
      Height          =   255
      Left            =   16800
      TabIndex        =   24
      Top             =   4800
      Width           =   4575
   End
   Begin VB.Label lblfiltroOcup 
      BorderStyle     =   1  'Fixed Single
      Height          =   255
      Left            =   16800
      TabIndex        =   23
      Top             =   4440
      Width           =   4575
   End
   Begin VB.Label lblfiltroplan 
      BorderStyle     =   1  'Fixed Single
      Height          =   255
      Left            =   16800
      TabIndex        =   22
      Top             =   4080
      Width           =   4575
   End
   Begin VB.Label lblfiltroIVA 
      BorderStyle     =   1  'Fixed Single
      Height          =   255
      Left            =   16800
      TabIndex        =   21
      Top             =   3720
      Width           =   4575
   End
   Begin VB.Label lblfiltroProv 
      BorderStyle     =   1  'Fixed Single
      Height          =   255
      Left            =   15600
      TabIndex        =   20
      Top             =   2280
      Width           =   2415
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      Caption         =   "Campos Elegidos"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   3600
      TabIndex        =   18
      Top             =   0
      Width           =   1380
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      Caption         =   "Campos disponibles"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   0
      TabIndex        =   17
      Top             =   0
      Width           =   1605
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Ordenamiento por :"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   11760
      TabIndex        =   8
      Top             =   2760
      Width           =   1965
   End
End
Attribute VB_Name = "frmLISTADOClientesPropeg"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim conn As New ADODB.Connection

Dim i As Integer

Dim lFirstActivate As Boolean



Dim printerpdfsn As Boolean
Dim printeractual As String
Dim printerqueuso As String



Dim aux As String
Dim BL As String

Dim tngravado As Double


Dim camposselect As String








Private Sub BtnCantLetras_Click()


If Me.Gridcamposelegidos.Rows > 0 Then
    With frmLetrasporColumnas
        .lbldestinofrom.Caption = "LISTClientes"
        'frmLISTADOClientesPropeg
        
        .Show vbModal
    End With
End If



End Sub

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

Private Sub BtnImprimir_Click()

printerpdfsn = False
Call ImprimirListado


End Sub

Private Sub BtnOrdenarr_Click()



With frmBUS_ParaOrdenar
    
    .lbldestino.Caption = "LISTClientes"
    'frmLISTADOClientesPropeg
    .Show vbModal

End With


End Sub

Private Sub btnPDF_Click()

printerpdfsn = True
Call ImprimirListado


End Sub

Private Sub BtnSalir_Click()

Unload Me


End Sub



Private Sub BtnTransporte_Click()


With frmMarcarTransporteee
    .lbldestinofrom.Caption = "LISTClientes"
    .Show vbModal
End With


End Sub

Private Sub BtnVendedores_Click()

With frmMarcarVendedorr
    
    .lbldestinofrom.Caption = "LISTClientes"
    .Show vbModal

End With



End Sub

Private Sub CheckDadosdeBaja_Click()
 
With CheckDadosdeBaja
    
    If .Value = 0 Then
        Me.lblfiltrobajaSN.Caption = " ((Afiliados.Estado) In ('Activo')) "
    Else
        Me.lblfiltrobajaSN.Caption = " ((Afiliados.Estado) In ('Baja','Activo')) "
    End If

End With


End Sub

Private Sub Command1_Click()

CheckDadosdeBaja.Value = 0

lblfiltrobajaSN.Caption = " ((Afiliados.Estado) In ('Activo')) "
lblfiltroIVA.Caption = ""
lblfiltroOcup.Caption = ""
lblfiltroplan.Caption = ""
lblfiltroProv.Caption = ""
lblfiltroSeguro.Caption = ""

Call InitGridcamposElegidos
Call InitGrid
Call cargocmb


End Sub






Private Sub Command2_Click()


If Me.Gridcamposelegidos.Rows > 0 Then
    
    Call InitGrid
    Call datosbusqueda

End If


End Sub


Private Sub Command3_Click()

lblOrdenar.Caption = ""

End Sub




Private Sub Form_Activate()




If lFirstActivate Then
    
    lFirstActivate = False
    
    
    
    printeractual = Printer.DeviceName

    
    
    Set conn = New ADODB.Connection
    conn.ConnectionString = Connect
    conn.Open
    
    
    Call InitGridcamposDisponibles
    Call cargoGridcamposDisponibles
    
    
    Call InitGridcamposElegidos
    
    
    With cmbestado
        .Clear
        .AddItem "Todos"
        .AddItem "Verdadero"
        .AddItem "False"
        .Text = "Todos"
    End With

    
    
    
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
























Private Sub ImprimirListado()

Dim nDesp As Long
Dim gcol As Long
Dim Printcol As Double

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
    
If lPrintHeader Then
    Call PrintHead
    lPrintHeader = False
End If
    

With Grd
    For nDesp = 1 To .Rows - 1
        
        If lPrintHeader Then
            Call PrintHead
            lPrintHeader = False
        End If
        
        Printer.FontBold = False
        Printer.Font.Bold = False
        Printer.Font.Size = 8
        Printer.Font.Name = "Tahoma"
        
        For gcol = 0 To .Cols - 1
            
            If gcol = 0 Then
                Printer.CurrentX = 0
                Printer.Print .TextMatrix(nDesp, gcol);
                'Printer.Print Left$(.TextMatrix(nDesp, gcol) & "" & BL$, 25);
            ElseIf gcol = .Cols - 1 Then
                Printer.CurrentX = Printcol
                Printer.Print .TextMatrix(nDesp, gcol)
            Else
                Printer.CurrentX = Printcol
                Printer.Print .TextMatrix(nDesp, gcol);
            End If
            
            Printcol = Printcol + (.ColWidth(gcol) / 620)
        
        Next gcol
        
        Printcol = 0
        
        If (Printer.Height - Printer.CurrentY) <= (16810) Then
            lPrintHeader = True
            Printer.NewPage
        End If
    
    Next nDesp

End With

Printer.EndDoc



End Sub






Private Sub PrintHead()

Dim sTitulo As String
    
Dim nDesp As Long
Dim gcol As Long
Dim Printcol As Double


Printer.PaperSize = vbPRPSA4
Printer.ScaleMode = vbCentimeters
Printer.Orientation = 1


Printer.FontName = "MS Sans Serif"
Printer.FontSize = 10
Printer.FontBold = True
    

Printer.PaintPicture Picture1.Picture, 0, Printer.CurrentY, 1700, 700, , , 1500, 1000


Printer.CurrentY = Printer.CurrentY + 0.5

sTitulo = "LISTADO DE CLIENTES"

Printer.CurrentX = (Printer.ScaleWidth - Printer.TextWidth(sTitulo)) / 2
Printer.FontUnderline = True
Printer.Print sTitulo;
    
Printer.FontUnderline = False
Printer.CurrentX = 17.5
Printer.Print "Pagina: " & Printer.Page
    
Printer.FontSize = 8
Printer.CurrentY = Printer.CurrentY + 0.4
Printer.Line (0, Printer.CurrentY)-(Printer.ScaleWidth, Printer.CurrentY)

    
Printer.CurrentY = Printer.CurrentY + 0.2

With Grd
    For nDesp = 0 To 0
        Printer.FontBold = False
        Printer.Font.Bold = False
        Printer.Font.Size = 8
        Printer.Font.Name = "Tahoma"
        
        For gcol = 0 To .Cols - 1
            
            If gcol = 0 Then
                Printer.CurrentX = 0
                Printer.Print UCase(.TextMatrix(nDesp, gcol));
                'Printer.Print Left$(.TextMatrix(nDesp, gcol) & "" & BL$, 25);
            ElseIf gcol = .Cols - 1 Then
                Printer.CurrentX = Printcol
                Printer.Print UCase(.TextMatrix(nDesp, gcol))
            Else
                Printer.CurrentX = Printcol
                Printer.Print UCase(.TextMatrix(nDesp, gcol));
            End If
            
            Printcol = Printcol + (.ColWidth(gcol) / 620)
        
        Next gcol
        
        Printcol = 0
    
    Next nDesp
End With

Printer.FontSize = 8
Printer.CurrentY = Printer.CurrentY + 0.2
Printer.Line (0, Printer.CurrentY)-(Printer.ScaleWidth, Printer.CurrentY)

Printer.CurrentY = Printer.CurrentY + 0.2


    
End Sub






Private Sub InitGridcamposElegidos()
    Dim nDesp As Long
    Dim s As Integer
    
    With Gridcamposelegidos
        .Clear
        .Cols = 8
        .Rows = 0
        .Font.Size = 10
        
        
        .ColWidth(0) = 0
        .ColWidth(1) = 0
        .ColWidth(2) = 0
        .ColWidth(3) = 0
        .ColWidth(4) = 2000
        .ColWidth(5) = 500
        .ColWidth(6) = 0
        
        .ColWidth(7) = 0
        
        
        '.ColAlignment(1) = 1
        '.ColAlignment(2) = 1
        '.ColAlignment(3) = 7
        
        
        
        'For s = 0 To 4
        '    .Row = 0
        '    .Col = s
        '    .CellFontBold = True
        '    .CellBackColor = vbCyan
        'Next s

        
    
    
    
    End With
End Sub















Private Sub InitGridcamposDisponibles()
    Dim nDesp As Long
    Dim s As Integer
    
    With Me.GridcamposDisponibles
        .Clear
        .Cols = 7
        .Rows = 0
        .Font.Size = 10
        
        .ColWidth(0) = 0
        .ColWidth(1) = 0
        .ColWidth(2) = 0
        .ColWidth(3) = 0
        .ColWidth(4) = 2500
        .ColWidth(5) = 0
        .ColWidth(6) = 0   ' para los ordenamientos
        
        
        
        
        '.ColAlignment(1) = 1
        '.ColAlignment(2) = 1
        '.ColAlignment(3) = 7
        
        
        
        'For s = 0 To 4
        '    .Row = 0
        '    .Col = s
        '    .CellFontBold = True
        '    .CellBackColor = vbCyan
        'Next s

        
    
    
    
    End With
End Sub




Private Sub cargoGridcamposDisponibles()
    
    'columnas 5 que son 4
    
    With Me.GridcamposDisponibles
        .Clear
        
        '.AddItem "" & vbTab & ""
        '.TextMatrix(.Rows - 1, 2) = "1"
        '.TextMatrix(.Rows - 1, 3) = "Nrotexto"
        '.TextMatrix(.Rows - 1, 4) = "Numero"
        
        
        
        
        
        
       ' SELECT Clientes.CodCli, Clientes.RazonSoc, Clientes.DomFiscal, Clientes.Localidad, Clientes.Email, Clientes.CodigoPos, Clientes.Te, Clientes.Cuit, Clientes.Iva, Clientes.Activo, Clientes.FIngreso, Clientes.Vendedor, Clientes.Transporte, Clientes.condventa, Clientes.Sucursales, Provincias.Descripcion, Transporte.RazonSocial, Vendedor.Nombre
'FROM ((Clientes INNER JOIN Provincias ON Clientes.prov = Provincias.Id) LEFT JOIN Transporte ON Clientes.Transporte = Transporte.Codigo) LEFT JOIN Vendedor ON Clientes.Vendedor = Vendedor.Id;

        
        
        
        
        .AddItem "" & vbTab & ""
        .TextMatrix(.Rows - 1, 2) = "1"
        .TextMatrix(.Rows - 1, 3) = "CodCli"
        .TextMatrix(.Rows - 1, 4) = "Codigo"
        
        
        
        .AddItem "" & vbTab & ""
        .TextMatrix(.Rows - 1, 2) = "3"
        .TextMatrix(.Rows - 1, 3) = "RazonSoc"
        .TextMatrix(.Rows - 1, 4) = "Nombre"
        
        
        
        
        .AddItem "" & vbTab & ""
        .TextMatrix(.Rows - 1, 2) = "1.5"
        .TextMatrix(.Rows - 1, 3) = "IVA"
        .TextMatrix(.Rows - 1, 4) = "IVA"
        
        
        
        
        .AddItem "" & vbTab & ""
        .TextMatrix(.Rows - 1, 2) = "1.5"
        .TextMatrix(.Rows - 1, 3) = "Clientes.CUIT as cuitcl "
        .TextMatrix(.Rows - 1, 4) = "CUIT"
        .TextMatrix(.Rows - 1, 5) = "cuitcl"
        .TextMatrix(.Rows - 1, 6) = "Clientes.CUIT"
        
        
        
        .AddItem "" & vbTab & ""
        .TextMatrix(.Rows - 1, 2) = "2.5"
        .TextMatrix(.Rows - 1, 3) = "DomFiscal"
        .TextMatrix(.Rows - 1, 4) = "Domicilio"
        
        
        
        
        .AddItem "" & vbTab & ""
        .TextMatrix(.Rows - 1, 2) = "2"
        .TextMatrix(.Rows - 1, 3) = "Clientes.Localidad as LOCcl  "
        .TextMatrix(.Rows - 1, 4) = "Localidad"
        .TextMatrix(.Rows - 1, 5) = "LOCcl"
        .TextMatrix(.Rows - 1, 6) = "Clientes.Localidad"
        
        
        .AddItem "" & vbTab & ""
        .TextMatrix(.Rows - 1, 2) = "1"
        .TextMatrix(.Rows - 1, 3) = "Clientes.CodigoPos as cpcl "
        .TextMatrix(.Rows - 1, 4) = "CP"
        .TextMatrix(.Rows - 1, 5) = "cpcl"
        .TextMatrix(.Rows - 1, 6) = "Clientes.CodigoPos"
        
        .AddItem "" & vbTab & ""
        .TextMatrix(.Rows - 1, 2) = "2"
        .TextMatrix(.Rows - 1, 3) = "Provincias.Descripcion as Provcl "
        .TextMatrix(.Rows - 1, 4) = "Provincia"
        .TextMatrix(.Rows - 1, 5) = "Provcl"
        .TextMatrix(.Rows - 1, 6) = " Provincias.Descripcion "
        
        
        
        
        .AddItem "" & vbTab & ""
        .TextMatrix(.Rows - 1, 2) = "1"
        .TextMatrix(.Rows - 1, 3) = "Clientes.Te as tefcl"
        .TextMatrix(.Rows - 1, 4) = "Te"
        .TextMatrix(.Rows - 1, 5) = "tefcl"
        .TextMatrix(.Rows - 1, 6) = "Clientes.Te "
        
        
        .AddItem "" & vbTab & ""
        .TextMatrix(.Rows - 1, 2) = "2.5"
        .TextMatrix(.Rows - 1, 3) = "Email"
        .TextMatrix(.Rows - 1, 4) = "Email"
        
        
        
        .AddItem "" & vbTab & ""
        .TextMatrix(.Rows - 1, 2) = "1.2"
        .TextMatrix(.Rows - 1, 3) = "FIngreso"
        .TextMatrix(.Rows - 1, 4) = "FIngreso"
        
        
        
        .AddItem "" & vbTab & ""
        .TextMatrix(.Rows - 1, 2) = "2"
        .TextMatrix(.Rows - 1, 3) = "Transporte.RazonSocial as transcl "
        .TextMatrix(.Rows - 1, 4) = "Transporte"
        .TextMatrix(.Rows - 1, 5) = "transcl"
        .TextMatrix(.Rows - 1, 6) = "Transporte.RazonSocial"
        
        
        
        .AddItem "" & vbTab & ""
        .TextMatrix(.Rows - 1, 2) = "2"
        .TextMatrix(.Rows - 1, 3) = "Vendedor.Nombre as vendcl"
        .TextMatrix(.Rows - 1, 4) = "Vendedor"
        .TextMatrix(.Rows - 1, 5) = "vendcl"
        .TextMatrix(.Rows - 1, 6) = "Vendedor.Nombre"
        
        
        
        .AddItem "" & vbTab & ""
        .TextMatrix(.Rows - 1, 2) = "2"
        .TextMatrix(.Rows - 1, 3) = "activo"
        .TextMatrix(.Rows - 1, 4) = "Estado"
        
        
        
        
        
        
         
         
         
    End With
End Sub




Private Sub GridcamposDisponibles_DblClick()

Dim i As Integer

Dim yaesta As Boolean

yaesta = False


With Me.Gridcamposelegidos
    For i = 0 To .Rows - 1
        If .TextMatrix(i, 3) = Me.GridcamposDisponibles.TextMatrix(Me.GridcamposDisponibles.RowSel, 3) Then
            yaesta = True
        End If
    Next i
    
    If yaesta = False Then
        .AddItem "" & vbTab & ""
        .TextMatrix(.Rows - 1, 2) = GridcamposDisponibles.TextMatrix(Me.GridcamposDisponibles.RowSel, 2)
        .TextMatrix(.Rows - 1, 3) = GridcamposDisponibles.TextMatrix(Me.GridcamposDisponibles.RowSel, 3)
        .TextMatrix(.Rows - 1, 4) = GridcamposDisponibles.TextMatrix(Me.GridcamposDisponibles.RowSel, 4)
        .TextMatrix(.Rows - 1, 5) = 0
        
        'If GridcamposDisponibles.TextMatrix(Me.GridcamposDisponibles.RowSel, 5) = "" Then
        '    .TextMatrix(.Rows - 1, 6) = GridcamposDisponibles.TextMatrix(Me.GridcamposDisponibles.RowSel, 3)
        'Else
        '    .TextMatrix(.Rows - 1, 6) = GridcamposDisponibles.TextMatrix(Me.GridcamposDisponibles.RowSel, 5)
        'End If
        
        
        If GridcamposDisponibles.TextMatrix(Me.GridcamposDisponibles.RowSel, 5) = "" Then
            .TextMatrix(.Rows - 1, 6) = GridcamposDisponibles.TextMatrix(Me.GridcamposDisponibles.RowSel, 3)
            .TextMatrix(.Rows - 1, 7) = GridcamposDisponibles.TextMatrix(Me.GridcamposDisponibles.RowSel, 3)
        Else
            .TextMatrix(.Rows - 1, 6) = GridcamposDisponibles.TextMatrix(Me.GridcamposDisponibles.RowSel, 5)
            .TextMatrix(.Rows - 1, 7) = GridcamposDisponibles.TextMatrix(Me.GridcamposDisponibles.RowSel, 6)
        End If
        
        
        
        
    End If

End With



Call cargocmb





End Sub

Private Sub Gridcamposelegidos_DblClick()

With Me.Gridcamposelegidos
    
    If .Rows <= 1 Then
        Call InitGridcamposElegidos
    Else
        .RemoveItem (.RowSel)
    End If
    
End With



Call cargocmb



End Sub


Private Sub SSBtnADD_Click()

Dim i As Integer

Dim yaesta As Boolean

yaesta = False


With Me.Gridcamposelegidos
    For i = 0 To .Rows - 1
        If .TextMatrix(i, 3) = Me.GridcamposDisponibles.TextMatrix(Me.GridcamposDisponibles.RowSel, 3) Then
            yaesta = True
        End If
    Next i
    
    If yaesta = False Then
        .AddItem "" & vbTab & ""
        .TextMatrix(.Rows - 1, 2) = GridcamposDisponibles.TextMatrix(Me.GridcamposDisponibles.RowSel, 2)
        .TextMatrix(.Rows - 1, 3) = GridcamposDisponibles.TextMatrix(Me.GridcamposDisponibles.RowSel, 3)
        .TextMatrix(.Rows - 1, 4) = GridcamposDisponibles.TextMatrix(Me.GridcamposDisponibles.RowSel, 4)
        .TextMatrix(.Rows - 1, 5) = 0
        
        If GridcamposDisponibles.TextMatrix(Me.GridcamposDisponibles.RowSel, 5) = "" Then
            .TextMatrix(.Rows - 1, 6) = GridcamposDisponibles.TextMatrix(Me.GridcamposDisponibles.RowSel, 3)
            .TextMatrix(.Rows - 1, 7) = GridcamposDisponibles.TextMatrix(Me.GridcamposDisponibles.RowSel, 3)
        Else
            .TextMatrix(.Rows - 1, 6) = GridcamposDisponibles.TextMatrix(Me.GridcamposDisponibles.RowSel, 5)
            .TextMatrix(.Rows - 1, 7) = GridcamposDisponibles.TextMatrix(Me.GridcamposDisponibles.RowSel, 6)
        End If
        
        
    End If

End With



Call cargocmb


End Sub

Private Sub SSBtnADDTodo_Click()



Call InitGridcamposElegidos

Dim i As Integer

With Me.GridcamposDisponibles
    For i = 0 To .Rows - 1
        Gridcamposelegidos.AddItem "" & vbTab & ""
        
        Gridcamposelegidos.TextMatrix(Gridcamposelegidos.Rows - 1, 2) = .TextMatrix(i, 2)
        Gridcamposelegidos.TextMatrix(Gridcamposelegidos.Rows - 1, 3) = .TextMatrix(i, 3)
        Gridcamposelegidos.TextMatrix(Gridcamposelegidos.Rows - 1, 4) = .TextMatrix(i, 4)
        Gridcamposelegidos.TextMatrix(Gridcamposelegidos.Rows - 1, 5) = 0
        
        If GridcamposDisponibles.TextMatrix(i, 5) = "" Then
            Gridcamposelegidos.TextMatrix(Gridcamposelegidos.Rows - 1, 6) = .TextMatrix(i, 3)
            Gridcamposelegidos.TextMatrix(Gridcamposelegidos.Rows - 1, 7) = .TextMatrix(i, 3)
        Else
            Gridcamposelegidos.TextMatrix(Gridcamposelegidos.Rows - 1, 6) = .TextMatrix(i, 5)
            Gridcamposelegidos.TextMatrix(Gridcamposelegidos.Rows - 1, 7) = .TextMatrix(i, 6)
        End If
        
        
        
        
    Next i
End With


Call cargocmb



End Sub




Private Sub SSBtnPosiciondeIVA_Click()


With frmMarcarCondicionIVA
    .lbldestinofrom.Caption = "LISTClientes"
    'frmLISTADOClientesPropeg
    
    .Show vbModal
End With



End Sub

Private Sub SSBtnProvincias_Click()

With frmMarcarPROVINCIAS
    
    .lbldestinofrom.Caption = "LISTClientes"
    
    .Show vbModal

End With





'.lbldestinofrom.Caption = "LISTClientes"
'frmLISTADOClientesPropeg
    




End Sub

Private Sub SSBtnQuitar_Click()

With Me.Gridcamposelegidos
    
    If .Rows <= 1 Then
        Call InitGridcamposElegidos
    Else
        .RemoveItem (.RowSel)
    End If
    
End With



Call cargocmb


End Sub

Private Sub SSBtnQuitarTodo_Click()


Call InitGridcamposElegidos


End Sub














Private Sub cargocmb()


Dim nDesp As Long
Dim s As Integer
    
Dim xcampo As Boolean
    
    
xcampo = False
    
    
cmbListcampos.Clear
cmbOrden.Clear
    
With Gridcamposelegidos
    For s = 0 To .Rows - 1
        Me.cmbListcampos.AddItem .TextMatrix(s, 4)
        xcampo = True
    Next s
End With
    

If xcampo Then
    Me.cmbListcampos.ListIndex = 0
    Me.cmbOrden.AddItem "Ascendente"
    Me.cmbOrden.AddItem "Descendente"
    Me.cmbOrden.ListIndex = 0
End If


With cmbestado
    .Clear
    .AddItem "Todos"
    .AddItem "Verdadero"
    .AddItem "False"
    .Text = "Todos"
End With






End Sub


























Private Sub datosbusqueda()
    Dim indice As Integer
    Dim i As Integer
    Dim rs As New ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    Dim sql As String
    Dim sqlorder As String
    
    lbltotalReg.Caption = 0
    
    sql = ""
    
    
    
    If Len(Trim$(Me.lblfiltroIVA.Caption)) > 0 Then
        sql = IIf(Len(Trim$(sql)) > 0, sql & " AND " & lblfiltroIVA.Caption, lblfiltroIVA.Caption)
    End If
    
    
    If Len(Trim$(lblfiltroTransporteee.Caption)) > 0 Then
        sql = IIf(Len(Trim$(sql)) > 0, sql & " AND " & lblfiltroTransporteee.Caption, lblfiltroTransporteee.Caption)
    End If
    
    
    
    If Len(Trim$(Me.lblfiltroProv.Caption)) > 0 Then
        sql = IIf(Len(Trim$(sql)) > 0, sql & " AND " & lblfiltroProv.Caption, lblfiltroProv.Caption)
    End If
    
    
    
    If Me.cmbestado.Text <> "Todos" Then
        sql = IIf(Len(Trim$(sql)) > 0, sql & " AND Activo= " & Me.cmbestado.Text, " activo= " & cmbestado.Text)
    End If
    
    
    If Len(Trim$(lblfiltroVendedor.Caption)) > 0 Then
        sql = IIf(Len(Trim$(sql)) > 0, sql & " AND " & lblfiltroVendedor.Caption, lblfiltroVendedor.Caption)
    End If
    
    
    
    
    
    
    
    
  sql = " SELECT   " & camposselect & "   , Clientes.Vendedor   , Clientes.Transporte, Clientes.condventa, Clientes.Sucursales  " & _
        " FROM ((Clientes INNER JOIN Provincias ON Clientes.prov = Provincias.Id) LEFT JOIN Transporte ON Clientes.Transporte = Transporte.Codigo) LEFT JOIN Vendedor ON Clientes.Vendedor = Vendedor.Id  " & _
         IIf(Len(Trim$(sql)) > 0, " WHERE " & sql, "") & _
         IIf(Len(Trim$(Me.lblOrdenar.Caption)) > 0, " ORDER BY " & lblOrdenar.Caption, "")
    
    
    
    
    
    'MsgBox sql
    
    
    
    rs.Open sql, conn, adOpenDynamic, adLockOptimistic

    If (rs.BOF And rs.EOF) = False Then
        rs.MoveFirst
        Do While Not rs.EOF
            With Me.Grd
                .AddItem "" & vbTab & ""
                
                 'Printer.Print   Left$(.TextMatrix(nDesp, gcol) & "" & BL$, 25);
                
                
                For i = 0 To Me.Gridcamposelegidos.Rows - 1
                        
                        
                        
                        'sql = GetRightCode2SRTt(Gridcamposelegidos.TextMatrix(i, 3))
                        
                        'If sql = "" Then
                            sql = Gridcamposelegidos.TextMatrix(i, 6)
                        
                        'End If
                        
                        
                        If CDbl(Gridcamposelegidos.TextMatrix(i, 5)) = 0 Then
                            Grd.TextMatrix(Me.Grd.Rows - 1, i) = IIf(IsNull(rs(sql)), "", rs(sql))
                        Else
                            Me.Grd.TextMatrix(Me.Grd.Rows - 1, i) = IIf(IsNull(rs(sql)), "", Left$(rs(sql) & "" & BL$, CDbl(Me.Gridcamposelegidos.TextMatrix(i, 5))))
                        End If
                            
                    
                    
                Next i
                
            End With
            rs.MoveNext
        Loop
    End If
    
    
    
    lbltotalReg.Caption = Grd.Rows - 1
    
    
    rs.Close
    
    
    
    
End Sub














Private Sub InitGrid()
    Dim nDesp As Long
    Dim s As Integer
    
    Dim j As Integer
    
    camposselect = ""
    
    
    With Grd
        .Clear
        .Cols = Gridcamposelegidos.Rows
        .Rows = 1
        .Font.Size = 8
        
        For j = 0 To Me.Gridcamposelegidos.Rows - 1
            .TextMatrix(0, j) = Gridcamposelegidos.TextMatrix(j, 4)
            .ColWidth(j) = CDbl(Gridcamposelegidos.TextMatrix(j, 2)) * 1000
            .ColAlignment(j) = 1
            
            .Row = 0
            .Col = j
            .CellFontBold = True
            .CellBackColor = vbCyan

            
            If Gridcamposelegidos.TextMatrix(j, 3) <> "" Then
                camposselect = IIf(camposselect = "", Gridcamposelegidos.TextMatrix(j, 3), camposselect & ", " & Gridcamposelegidos.TextMatrix(j, 3))
            End If
            
        
        Next j
        
    End With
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
                    
                    'o_Excel.Columns(Columna + 1).Select
                    'o_Excel.Selection.NumberFormat = "@"
                    'o_Hoja.Cells(Fila, Columna + 1).value = CStr(.TextMatrix(Fila, Columna))
                    o_Excel.Columns(Columna + 1).Select
                    o_Excel.Selection.NumberFormat = "@"
                    o_Hoja.Cells(Fila + 1, Columna + 1).Value = .TextMatrix(Fila, Columna)
                
                Next Columna
            
            Next Fila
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
    
    





Private Function Campoparaclinica(ncampo As Integer)
    
    With Me.Gridcamposelegidos
        .AddItem "" & vbTab & ""
        .TextMatrix(.Rows - 1, 2) = GridcamposDisponibles.TextMatrix(ncampo, 2)
        .TextMatrix(.Rows - 1, 3) = GridcamposDisponibles.TextMatrix(ncampo, 3)
        .TextMatrix(.Rows - 1, 4) = GridcamposDisponibles.TextMatrix(ncampo, 4)
        .TextMatrix(.Rows - 1, 5) = 0
    End With
    
    Call cargocmb
    
    
End Function
















Function GetLeftCodesrt(s As String)
Dim nDesp As Long
Dim nMax As Long

    nMax = Len(s)
    For nDesp = 1 To nMax
        If Mid(s, nDesp, 4) = " as " Then
            GetLeftCodesrt = LTrim(RTrim(Left(s, nDesp - 1)))
            Exit For
        End If
    Next
End Function




Function GetRightCode2SRTt(s As String)
Dim nDesp As Long
Dim nMax As Long
    nMax = Len(s)
    For nDesp = nMax To 1 Step -1
        If Mid(s, nDesp, 4) = " as " Then
            GetRightCode2SRTt = LTrim(RTrim(Mid(s, nDesp + 4)))
            Exit For
        End If
    Next
End Function




