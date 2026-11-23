VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmImportActprecios 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Importar Actualizacion de Precios"
   ClientHeight    =   6735
   ClientLeft      =   6090
   ClientTop       =   2085
   ClientWidth     =   6435
   ControlBox      =   0   'False
   Icon            =   "frmImportActprecios.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6735
   ScaleWidth      =   6435
   Begin TabDlg.SSTab SSTab1 
      Height          =   6615
      Left            =   6480
      TabIndex        =   26
      Top             =   0
      Width           =   6375
      _ExtentX        =   11245
      _ExtentY        =   11668
      _Version        =   393216
      Style           =   1
      Tabs            =   2
      Tab             =   1
      TabHeight       =   520
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "Articulos no encontrados"
      TabPicture(0)   =   "frmImportActprecios.frx":0442
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "Framenoencontrados"
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "No actualizados"
      TabPicture(1)   =   "frmImportActprecios.frx":045E
      Tab(1).ControlEnabled=   -1  'True
      Tab(1).Control(0)=   "Label6"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).Control(1)=   "Label7"
      Tab(1).Control(1).Enabled=   0   'False
      Tab(1).Control(2)=   "lblcantnoedit"
      Tab(1).Control(2).Enabled=   0   'False
      Tab(1).Control(3)=   "GridNoactualizados"
      Tab(1).Control(3).Enabled=   0   'False
      Tab(1).Control(4)=   "btnIMPnoencontrados"
      Tab(1).Control(4).Enabled=   0   'False
      Tab(1).Control(5)=   "optEDITNINGUNO"
      Tab(1).Control(5).Enabled=   0   'False
      Tab(1).Control(6)=   "optEDITTODOS"
      Tab(1).Control(6).Enabled=   0   'False
      Tab(1).Control(7)=   "Command1"
      Tab(1).Control(7).Enabled=   0   'False
      Tab(1).Control(8)=   "Command2"
      Tab(1).Control(8).Enabled=   0   'False
      Tab(1).ControlCount=   9
      Begin VB.CommandButton Command2 
         Caption         =   "&Ficha"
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
         Left            =   2640
         TabIndex        =   37
         Top             =   5880
         Width           =   1095
      End
      Begin VB.CommandButton Command1 
         Caption         =   "&Eliminar todos los marcados"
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
         TabIndex        =   36
         Top             =   5880
         Width           =   1455
      End
      Begin VB.OptionButton optEDITTODOS 
         Caption         =   "Seleccionar todos"
         Height          =   255
         Left            =   120
         TabIndex        =   35
         Top             =   600
         Width           =   1695
      End
      Begin VB.OptionButton optEDITNINGUNO 
         Caption         =   "Ninguno"
         Height          =   255
         Left            =   1920
         TabIndex        =   34
         Top             =   600
         Value           =   -1  'True
         Width           =   975
      End
      Begin VB.CommandButton btnIMPnoencontrados 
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
         Height          =   615
         Left            =   1560
         TabIndex        =   33
         Top             =   5880
         Width           =   1095
      End
      Begin VB.Frame Framenoencontrados 
         Enabled         =   0   'False
         Height          =   6015
         Left            =   -74940
         TabIndex        =   29
         Top             =   360
         Width           =   6255
         Begin VB.OptionButton optninguno 
            Caption         =   "Ninguno"
            Height          =   255
            Left            =   120
            TabIndex        =   32
            Top             =   480
            Value           =   -1  'True
            Width           =   1695
         End
         Begin VB.OptionButton opttodos 
            Caption         =   "Seleccionar todos"
            Height          =   255
            Left            =   120
            TabIndex        =   31
            Top             =   240
            Width           =   1695
         End
         Begin MSFlexGridLib.MSFlexGrid Grid 
            Height          =   4935
            Left            =   120
            TabIndex        =   30
            Top             =   840
            Width           =   6015
            _ExtentX        =   10610
            _ExtentY        =   8705
            _Version        =   393216
            FixedCols       =   0
            MergeCells      =   1
         End
      End
      Begin MSFlexGridLib.MSFlexGrid GridNoactualizados 
         Height          =   5055
         Left            =   120
         TabIndex        =   27
         Top             =   840
         Width           =   5895
         _ExtentX        =   10398
         _ExtentY        =   8916
         _Version        =   393216
         FixedCols       =   0
         MergeCells      =   1
      End
      Begin VB.Label lblcantnoedit 
         Caption         =   "0"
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
         Left            =   3960
         TabIndex        =   40
         Top             =   600
         Width           =   1095
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Cant.:"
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
         Left            =   3240
         TabIndex        =   39
         Top             =   600
         Width           =   840
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Articulos del proveedor que no fueron actualizados"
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
         Left            =   120
         TabIndex        =   28
         Top             =   360
         Width           =   5295
      End
   End
   Begin VB.ComboBox cmbRubro 
      Height          =   315
      Left            =   0
      Style           =   2  'Dropdown List
      TabIndex        =   22
      Top             =   4680
      Visible         =   0   'False
      Width           =   3135
   End
   Begin VB.ComboBox cmbMarca 
      Height          =   315
      Left            =   3240
      Style           =   2  'Dropdown List
      TabIndex        =   21
      Top             =   4680
      Visible         =   0   'False
      Width           =   3135
   End
   Begin VB.TextBox txtDesIngNuevos 
      Height          =   315
      Left            =   0
      TabIndex        =   19
      Top             =   4080
      Visible         =   0   'False
      Width           =   6375
   End
   Begin VB.TextBox txtFuente 
      Height          =   315
      Left            =   0
      TabIndex        =   14
      Top             =   600
      Width           =   5535
   End
   Begin VB.CommandButton btnArchivo 
      Caption         =   "Planilla"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   5520
      TabIndex        =   10
      Top             =   600
      Width           =   855
   End
   Begin VB.Frame Frame1 
      Height          =   855
      Left            =   0
      TabIndex        =   7
      Top             =   5760
      Width           =   6375
      Begin VB.CommandButton Btnimprimirnoecontrador 
         Caption         =   "Imprimir no encontrados"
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
         TabIndex        =   25
         Top             =   150
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.CommandButton cmdIngNuevos 
         Caption         =   "Ingresar No Encontrados"
         Enabled         =   0   'False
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
         Left            =   1440
         TabIndex        =   18
         Top             =   150
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.CommandButton cmdGuardar 
         Caption         =   "Guardar"
         Enabled         =   0   'False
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
         Left            =   2760
         TabIndex        =   17
         Top             =   150
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.CommandButton cmdProcesar 
         Caption         =   "Procesar"
         Enabled         =   0   'False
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
         Left            =   3960
         TabIndex        =   9
         Top             =   150
         Width           =   1095
      End
      Begin VB.CommandButton cmdSalir 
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
         Height          =   615
         Left            =   5160
         TabIndex        =   8
         Top             =   150
         Width           =   1095
      End
   End
   Begin VB.Frame fraResumen 
      Caption         =   "Resumen"
      Height          =   1575
      Left            =   0
      TabIndex        =   0
      Top             =   1920
      Visible         =   0   'False
      Width           =   6375
      Begin VB.TextBox txtNoencontrados 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Enabled         =   0   'False
         ForeColor       =   &H000000FF&
         Height          =   285
         Left            =   1680
         TabIndex        =   15
         Top             =   1080
         Width           =   1215
      End
      Begin VB.TextBox txtNuevos 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Enabled         =   0   'False
         ForeColor       =   &H000000FF&
         Height          =   285
         Left            =   4560
         TabIndex        =   3
         Top             =   480
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.TextBox txtActualizados 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Enabled         =   0   'False
         ForeColor       =   &H000000FF&
         Height          =   285
         Left            =   1680
         TabIndex        =   2
         Top             =   720
         Width           =   1215
      End
      Begin VB.TextBox txtLeidos 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Enabled         =   0   'False
         ForeColor       =   &H000000FF&
         Height          =   285
         Left            =   1680
         TabIndex        =   1
         Top             =   360
         Width           =   1215
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "No encontrados: "
         Height          =   195
         Left            =   60
         TabIndex        =   16
         Top             =   1080
         Width           =   1500
      End
      Begin VB.Label lblActualizados 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Actualizados :"
         Height          =   195
         Left            =   60
         TabIndex        =   6
         Top             =   720
         Width           =   1500
      End
      Begin VB.Label lblNuevos 
         AutoSize        =   -1  'True
         Caption         =   "Nuevos :"
         Height          =   195
         Left            =   3840
         TabIndex        =   5
         Top             =   480
         Visible         =   0   'False
         Width           =   645
      End
      Begin VB.Label lblLeidos 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Total Leidos :"
         Height          =   195
         Left            =   60
         TabIndex        =   4
         Top             =   360
         Width           =   1500
      End
   End
   Begin MSComDlg.CommonDialog dlgPlanilla 
      Left            =   5880
      Top             =   0
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      DialogTitle     =   "Planillas Excel"
      Filter          =   "*.xls"
   End
   Begin MSFlexGridLib.MSFlexGrid Gridtemp 
      Height          =   255
      Left            =   4080
      TabIndex        =   38
      Top             =   3480
      Visible         =   0   'False
      Width           =   2295
      _ExtentX        =   4048
      _ExtentY        =   450
      _Version        =   393216
      FixedCols       =   0
      MergeCells      =   1
   End
   Begin VB.Label Label9 
      Caption         =   "Comienzo fila 2 "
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
      TabIndex        =   42
      Top             =   1320
      Width           =   5055
   End
   Begin VB.Label Label8 
      Caption         =   "Codigo = Columna2 ; Precio final en Columna6 "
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
      TabIndex        =   41
      Top             =   1560
      Width           =   5055
   End
   Begin VB.Label Label16 
      BackStyle       =   0  'Transparent
      Caption         =   "Rubros"
      Height          =   315
      Left            =   0
      TabIndex        =   24
      Top             =   4440
      Visible         =   0   'False
      Width           =   1500
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Marca"
      Height          =   315
      Left            =   3240
      TabIndex        =   23
      Top             =   4440
      Visible         =   0   'False
      Width           =   1500
   End
   Begin VB.Label Label4 
      Caption         =   "Descripcion de los Articulos a ingresar como Nuevos "
      Height          =   255
      Left            =   0
      TabIndex        =   20
      Top             =   3840
      Visible         =   0   'False
      Width           =   4815
   End
   Begin VB.Label Label1 
      Caption         =   "Indique la ubicacion de la planilla a importar"
      Height          =   255
      Left            =   0
      TabIndex        =   13
      Top             =   360
      Width           =   4815
   End
   Begin VB.Label lblStatus 
      Caption         =   "..."
      Height          =   255
      Left            =   0
      TabIndex        =   12
      Top             =   960
      Width           =   5055
   End
   Begin VB.Label Label2 
      Caption         =   "Label2"
      Height          =   375
      Left            =   0
      TabIndex        =   11
      Top             =   5280
      Visible         =   0   'False
      Width           =   3735
   End
End
Attribute VB_Name = "frmImportActprecios"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'actulizacion de precios
Dim xlApp As Excel.Application
Dim xlBook As Excel.Workbook
Dim xlSheet As Excel.Worksheet


Private Const Articulo = 2
Private Const PRECIO = 6



Dim conn As New ADODB.Connection




Dim fuentenueva As String
Dim nRecargo As Double


Private Sub btnArchivo_Click()
  With Me.dlgPlanilla
        fraResumen.Visible = False
        '.CancelError = True
        cmdProcesar.Enabled = False
        .Filter = "Planillas Excel (*.xls)|*.xls|Planilla Excel"
        .ShowOpen
        
        If .FileName <> "" Then
            txtFuente.Text = .FileName
            
            If (Dir(.FileName) <> "") Then
                cmdProcesar.Enabled = True
            End If
        End If
    End With

End Sub

Private Sub btnIMPnoencontrados_Click()

Call ImprimirNOEDIT

End Sub

Private Sub Btnimprimirnoecontrador_Click()
    Call Imprimir
End Sub

Private Sub cmbMarca_KeyPress(KeyAscii As Integer)

'KeyAscii = 0

End Sub

Private Sub cmbRubro_KeyPress(KeyAscii As Integer)


'KeyAscii = 0


End Sub

Private Sub cmdGuardar_Click()
If Len(Trim$(Me.txtDesIngNuevos.Text)) = 0 Then
    MsgBox "Debe Ingresar una Descripcion para estos Articuos", vbInformation, "Atencion"
    Exit Sub
End If

If Len(Trim$(Me.cmbMarca.Text)) = 0 Then
    MsgBox "Debe Ingresar una Marca para estos Articuos", vbInformation, "Atencion"
    Exit Sub
End If

If Len(Trim$(Me.cmbRubro.Text)) = 0 Then
    MsgBox "Debe Ingresar un Rubro para estos Articuos", vbInformation, "Atencion"
    Exit Sub
End If

'Call NuevosssArticulos
'Call NvoarticulosXSelect

MsgBox "Articulos Ingresados Correctamente", vbInformation, "Atencion"





Call CGrid
Framenoencontrados.Enabled = False
Label4.Visible = False
txtDesIngNuevos.Visible = False
cmdIngNuevos.Visible = False
cmdGuardar.Visible = False
Btnimprimirnoecontrador.Visible = False
txtDesIngNuevos.Enabled = False
Label16.Visible = False
Label5.Visible = False
Me.cmbMarca.Visible = False
Me.cmbRubro.Visible = False
fraResumen.Visible = False
btnArchivo.Enabled = True


End Sub

Private Sub cmdIngNuevos_Click()

Me.txtDesIngNuevos.Enabled = True
Me.cmdGuardar.Enabled = True
Me.cmbMarca.Enabled = True
Me.cmbRubro.Enabled = True
Framenoencontrados.Enabled = True

'Me.cmbMarca.Text = "Otra - 056"
'Me.cmbRubro.Text = "Otro - 68"


Me.txtDesIngNuevos.SetFocus
btnArchivo.Enabled = False



End Sub

Private Sub cmdProcesar_Click()
    
    
    MousePointer = 11
    Call AbrirHoja
    Call ImportarArticulos
    MousePointer = 11
    
    Me.lblcantnoedit.Caption = 0
    'Call CONFINOEDIT
    'Call DATANOEDIT
    
    
    MousePointer = 1

 
 
 

End Sub

Private Sub cmdsalir_Click()
'cerrarhoja
 
Unload frmImportActprecios

End Sub



Private Sub AbrirHoja()
    Set xlApp = New Excel.Application
    xlApp.Workbooks.Open Me.txtFuente, , True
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

'Call levantaMarcas
'Call levantarubrosaca

'Call CentrarWin(Me)


Call CGrid
Call CONFINOEDIT

SSTab1.Tab = 0


'null




    Call PieDeFormulario(Me)
End Sub

Private Sub Form_Unload(Cancel As Integer)
    
    
    On Error Resume Next
    conn.Close
    
    
    
    
    
    
    
    
    
    
    Set xlApp = Nothing
    Set xlBook = Nothing
    Set xlSheet = Nothing


    Unload Me
    
    
End Sub







Private Function GetLeftNombre(s As String) As String
Dim nDesp As Long
    
    For nDesp = Len(s) To 1 Step -1
        If InStr(s, "-") > 0 Then
            GetLeftNombre = RTrim(Left(s, InStr(s, "-") - 1))
        End If
    Next
End Function




Function GetRightCode(s As String)
'derecho
Dim nDesp As Long
Dim nMax As Long
    nMax = Len(s)
    
    GetRightCode = 0
    For nDesp = nMax To 1 Step -1
        If Mid(s, nDesp, 1) = "-" Then
            GetRightCode = LTrim(RTrim(Mid(s, nDesp + 1)))
            Exit For
        End If
    Next
End Function






Private Sub cerrarhoja()
    xlApp.Workbooks.Close
    'Set xlApp = New excel.Application
    'xlApp.Workbooks.Close Me.txtFuente, , True
End Sub




Private Function GetDescuento(nImporte, Desc1, Desc2, Desc3) As Double
    nImporte = nImporte - (nImporte * (Desc1 / 100))
    nImporte = nImporte - (nImporte * (Desc2 / 100))
    nImporte = nImporte - (nImporte * (Desc3 / 100))
    GetDescuento = nImporte
End Function











Private Function CGrid()
Dim s As Integer

    With Me.Grid
        .Clear
        
        .Cols = 5
        .Rows = 1
        
        '.FixedCols = 3

        
        .TextMatrix(0, 0) = ""
        .TextMatrix(0, 1) = ""
        .TextMatrix(0, 2) = "Codigo"
        .TextMatrix(0, 3) = "Proveedor"
        .TextMatrix(0, 4) = "Precio"
        
        '.TextMatrix(0, 5) = "Basico"
        '.TextMatrix(0, 6) = "Bonif1"
        '.TextMatrix(0, 7) = "Bonif2"
        '.TextMatrix(0, 8) = "Bonif3"
        '.TextMatrix(0, 9) = "Utilidad"
        '.TextMatrix(0, 10) = "P. de Vta."
        
        .ColWidth(0) = 0
        .ColWidth(1) = 250
        .ColWidth(2) = 1300
        .ColWidth(3) = 1300
        .ColWidth(4) = 1300
        
        
        '.ColWidth(5) = 1000
        '.ColWidth(6) = 1000
        '.ColWidth(7) = 1000
        '.ColWidth(8) = 1000
        '.ColWidth(9) = 1000
        '.ColWidth(10) = 1000
        
        
        For s = 0 To 4
            .Row = 0
            .Col = s
            .CellFontBold = True
            .CellBackColor = vbCyan
        Next s
        
        
        '.ColAlignment(3) = 1
        
        '.ColAlignment(3) = 1
        '.ColAlignment(4) = 1
        '.ColAlignment(5) = 1
        '.ColAlignment(6) = 1



        
        '.MergeCol(0) = True
        '.MergeCol(1) = True
        
        '.MergeCol(2) = True
        '.MergeCol(3) = True
        '.MergeCol(4) = True
        '.MergeCol(5) = True
        '.MergeCol(6) = True
        '.MergeCol(7) = True
        '.MergeCol(8) = True
        
        '.MergeCol(3) = True
        '.MergeCol(3) = True
        '.MergeCol(3) = True
        '.MergeRow(0) = True
        
        
        
        
        
        
        
        
        
    End With
End Function



Private Sub Imprimir()

Dim nDesp As Long
Dim sTemp As String

Dim lPrintHeader As Boolean

Printer.Orientation = 1
Printer.PaperSize = vbPRPSA4
Printer.ScaleMode = vbCentimeters

lPrintHeader = True
    
    
For nDesp = 1 To Me.Grid.Rows - 1
    If lPrintHeader Then
        PrintHead
        lPrintHeader = False
    End If
    Printer.FontBold = False
    
    Printer.Font.Bold = False
    Printer.Font.Size = 8
    Printer.Font.Name = "Tahoma"

    
    'Printer.CurrentX = 5
    'Printer.CurrentX = 7
    'Printer.CurrentX = 9

    
    sTemp = Grid.TextMatrix(nDesp, 2)
    Printer.CurrentX = 1
    Printer.Print sTemp;
        
    sTemp = Grid.TextMatrix(nDesp, 3)
    Printer.CurrentX = 4
    Printer.Print sTemp;
        
    sTemp = Grid.TextMatrix(nDesp, 4)
    Printer.CurrentX = 9
    Printer.Print sTemp
        
    
    If (Printer.Height - Printer.CurrentY) <= (4) Then
        Printer.Print
        Printer.Print
        lPrintHeader = True
        Printer.NewPage
    End If
    
Next
Printer.Print

Printer.Line (1, Printer.CurrentY + 0.2)-(10, Printer.CurrentY + 0.2)
Printer.CurrentY = Printer.CurrentY + 0.2

Printer.Line (1, Printer.CurrentY + 0.2)-(10, Printer.CurrentY + 0.2)
Printer.CurrentY = Printer.CurrentY + 0.2


Printer.EndDoc
End Sub












Private Sub PrintHead()

Dim sTemp As String



Printer.PaperSize = vbPRPSA4
Printer.ScaleMode = vbCentimeters
Printer.Orientation = 1
Printer.Font.Underline = False

'ENCABEZADO

Printer.Font.Bold = False
Printer.Font.Size = 16
Printer.Font.Name = "Tahoma"

Printer.CurrentY = 0.5
Printer.CurrentX = 14.5


'Printer.FontBold = True
sTemp = "TODO MOTOR"
Printer.Print sTemp
    
Printer.Print


Printer.Font.Size = 12

sTemp = "ARTICULOS NO ENCONTRADOS"
Printer.CurrentX = 1
Printer.Print sTemp
sTemp = "Fecha  " & Date
Printer.CurrentX = 1
Printer.Print sTemp
Printer.Print
    

sTemp = "CODIGO"
Printer.CurrentX = 1
Printer.Print sTemp;
    
sTemp = "PROVEEDOR"
Printer.CurrentX = 4
Printer.Print sTemp;
    
    
sTemp = "PRECIO"
Printer.CurrentX = 9
Printer.Print sTemp
    


Printer.Print
    

End Sub















Function selecttodos()
Dim n As Long

For n = 1 To Me.Grid.Rows - 1
    If Not Len(Trim$(Me.Grid.TextMatrix(n, 2))) = 0 Then
        Me.Grid.TextMatrix(n, 1) = "X"
    End If
Next n

End Function



Function selectninguno()
Dim n As Long

For n = 1 To Me.Grid.Rows - 1
    If Not Len(Trim$(Me.Grid.TextMatrix(n, 2))) = 0 Then
        Me.Grid.TextMatrix(n, 1) = ""
    End If
Next n

End Function







Private Sub Grid_DblClick()
    
    If Grid.TextMatrix(Me.Grid.RowSel, 1) = "X" Then
        Grid.TextMatrix(Me.Grid.RowSel, 1) = ""
    Else
        Grid.TextMatrix(Me.Grid.RowSel, 1) = "X"
    End If

End Sub

Private Sub GridNoactualizados_DblClick()

If GridNoactualizados.TextMatrix(Me.GridNoactualizados.RowSel, 0) = "X" Then
    GridNoactualizados.TextMatrix(Me.GridNoactualizados.RowSel, 0) = ""
Else
    GridNoactualizados.TextMatrix(Me.GridNoactualizados.RowSel, 0) = "X"
End If

End Sub


Private Sub optEDITNINGUNO_Click()

Call selectEDITNINGUNO

End Sub

Private Sub optEDITNINGUNO_GotFocus()

If Me.optEDITNINGUNO.Value = True Then
    Call selectEDITNINGUNO
Else
    Call selectEDITtodos
End If


End Sub

Private Sub optEDITTODOS_Click()
Call selectEDITtodos

End Sub

Private Sub optEDITTODOS_GotFocus()

If Me.optEDITTODOS.Value = True Then
    Call selectEDITtodos
Else
    Call selectEDITNINGUNO
End If


End Sub

Private Sub optninguno_Click()
    'If Me.optninguno.Value = True Then
        Call selectninguno
    'Else
     '   Call selecttodos
    'End If
End Sub

Private Sub optninguno_GotFocus()

    If Me.optninguno.Value = True Then
        Call selectninguno
    Else
        Call selecttodos
    End If


End Sub

Private Sub opttodos_Click()
    'If Me.opttodos.Value = True Then
        Call selecttodos
    'Else
    '    Call selectninguno
    'End If
End Sub

Private Sub opttodos_GotFocus()
    If Me.opttodos.Value = True Then
        Call selecttodos
    Else
        Call selectninguno
    End If
End Sub







Private Function CONFINOEDIT()
Dim s As Integer

    With Me.GridNoactualizados
        .Clear
        
        .Cols = 5
        .Rows = 1
        
        '.FixedCols = 3
        
        
        .TextMatrix(0, 0) = ""
        .TextMatrix(0, 1) = "ID"
        .TextMatrix(0, 2) = "Codigo"
        .TextMatrix(0, 3) = "Desc"
        .TextMatrix(0, 4) = "Prov"
        
        .ColWidth(0) = 250
        .ColWidth(1) = 0
        .ColWidth(2) = 1300
        .ColWidth(3) = 3500
        .ColWidth(4) = 500
        
        For s = 0 To 4
            .Row = 0
            .Col = s
            .CellFontBold = True
            .CellBackColor = vbCyan
        Next s
        
    End With
End Function



Private Sub ImprimirNOEDIT()

Dim nDesp As Long
Dim sTemp As String

Dim lPrintHeader As Boolean

Printer.Orientation = 1
Printer.PaperSize = vbPRPSA4
Printer.ScaleMode = vbCentimeters

lPrintHeader = True
    
    
For nDesp = 1 To Me.GridNoactualizados.Rows - 1
    If lPrintHeader Then
        'PrintHead
        Call PrintHeadNOEDIT
        lPrintHeader = False
    End If
    
    Printer.FontBold = False
    Printer.Font.Bold = False
    Printer.Font.Size = 8
    Printer.Font.Name = "Tahoma"

    
    'Printer.CurrentX = 5
    'Printer.CurrentX = 7
    'Printer.CurrentX = 9

    
    sTemp = GridNoactualizados.TextMatrix(nDesp, 2)
    Printer.CurrentX = 1
    Printer.Print sTemp;
        
    sTemp = GridNoactualizados.TextMatrix(nDesp, 3)
    Printer.CurrentX = 4
    Printer.Print sTemp;
        
    sTemp = GridNoactualizados.TextMatrix(nDesp, 4)
    Printer.CurrentX = 12
    Printer.Print sTemp
        
    
    If (Printer.Height - Printer.CurrentY) <= (4) Then
        Printer.Print
        Printer.Print
        lPrintHeader = True
        Printer.NewPage
    End If
    
Next
Printer.Print

Printer.Line (1, Printer.CurrentY + 0.2)-(10, Printer.CurrentY + 0.2)
Printer.CurrentY = Printer.CurrentY + 0.2

Printer.Line (1, Printer.CurrentY + 0.2)-(10, Printer.CurrentY + 0.2)
Printer.CurrentY = Printer.CurrentY + 0.2


Printer.EndDoc
End Sub



Private Sub PrintHeadNOEDIT()

Dim sTemp As String


Printer.PaperSize = vbPRPSA4
Printer.ScaleMode = vbCentimeters
Printer.Orientation = 1
Printer.Font.Underline = False

'ENCABEZADO

Printer.Font.Bold = False
Printer.Font.Size = 16
Printer.Font.Name = "Tahoma"

Printer.CurrentY = 0.5
Printer.CurrentX = 14.5


'Printer.FontBold = True
sTemp = "TODO MOTOR"
Printer.Print sTemp
    
Printer.Print


Printer.Font.Size = 12


        '.TextMatrix(0, 0) = ""
        '.TextMatrix(0, 1) = "ID"
        '.TextMatrix(0, 2) = "Codigo"
        '.TextMatrix(0, 3) = "Desc"
        '.TextMatrix(0, 4) = "Prov"





sTemp = "Articulos del proveedor que no fueron actualizados"
Printer.CurrentX = 1
Printer.Print sTemp
sTemp = "Fecha  " & Date
Printer.CurrentX = 1
Printer.Print sTemp
Printer.Print
    

sTemp = "CODIGO"
Printer.CurrentX = 1
Printer.Print sTemp;
    
sTemp = "DESC"
Printer.CurrentX = 4
Printer.Print sTemp;
    
    
sTemp = "PROV"
Printer.CurrentX = 12
Printer.Print sTemp
    


Printer.Print
    

End Sub




Function selectEDITtodos()
Dim n As Long

For n = 1 To Me.GridNoactualizados.Rows - 1
    If Len(Trim$(Me.GridNoactualizados.TextMatrix(n, 0))) = 0 Then
        Me.GridNoactualizados.TextMatrix(n, 0) = "X"
    End If
Next n

End Function






Function selectEDITNINGUNO()

Dim n As Long

For n = 1 To Me.GridNoactualizados.Rows - 1
    If Not Len(Trim$(Me.GridNoactualizados.TextMatrix(n, 0))) = 0 Then
        Me.GridNoactualizados.TextMatrix(n, 0) = ""
    End If
Next n


End Function




Private Function CONFINOEDITtemp()
Dim s As Integer

    With Me.Gridtemp
        .Clear
        
        .Cols = 5
        .Rows = 1
        
        '.FixedCols = 3
        
        
        .TextMatrix(0, 0) = ""
        .TextMatrix(0, 1) = "ID"
        .TextMatrix(0, 2) = "Codigo"
        .TextMatrix(0, 3) = "Desc"
        .TextMatrix(0, 4) = "Prov"
        
        .ColWidth(0) = 250
        .ColWidth(1) = 0
        .ColWidth(2) = 1300
        .ColWidth(3) = 3500
        .ColWidth(4) = 500
        
        For s = 0 To 4
            .Row = 0
            .Col = s
            .CellFontBold = True
            .CellBackColor = vbCyan
        Next s
        
    End With
End Function















Private Sub ImportarArticulos()

On Error GoTo ImportarArticulos_err




Dim v_articulo As String
Dim v_precio As Double

Dim sql As String


Dim cantActualizados As Integer
Dim nRow As Integer



lblStatus.Caption = "Leyendo informacion de la Hoja Excel"
DoEvents
Set xlBook = xlApp.Workbooks.Open(txtFuente.Text)
Set xlSheet = xlApp.Workbooks(1).ActiveSheet

fuentenueva = txtFuente.Text

nRow = 2
cantActualizados = 0

'Grid.Clear
'Call CGrid

While (Trim(xlSheet.Cells(nRow, Articulo).Value) <> "")
    
    v_articulo = xlSheet.Cells(nRow, Articulo).Value
    
    
    
    If IsNumeric(xlSheet.Cells(nRow, PRECIO).Value) Then
        v_precio = xlSheet.Cells(nRow, PRECIO).Value
    Else
        v_precio = 0
    End If
    
    
    sql = " UPDATE Productos SET Productos.PrecioBase = " & v_precio & " , Productos.PrecioVta = " & v_precio & " " & _
          " WHERE  Productos.Codigoart= '" & v_articulo & "' "
    conn.Execute (sql)
    
    
    
    nRow = nRow + 1
Wend


'txtActualizados.Text = 0
'Me.txtLeidos.Text = 0
'Me.txtNoencontrados.Text = 0


MousePointer = vbNormal
MsgBox "Actualizacion de Precios Finaliza Correctamente", vbOKOnly + vbInformation

'txtFuente.Text = ""

cmdProcesar.Enabled = False

'fraResumen.Visible = True

'txtActualizados.Text = cantActualizados
'Me.txtLeidos.Text = nRow - 2
'Me.txtNoencontrados.Text = Int(txtLeidos.Text) - Int(Me.txtActualizados.Text)

'If Int(txtNoencontrados.Text) > 0 Then
'    Label4.Visible = True
'    txtDesIngNuevos.Visible = True
'    Btnimprimirnoecontrador.Visible = True
'    cmdIngNuevos.Visible = True
'    cmdGuardar.Visible = True
'    txtDesIngNuevos.Enabled = False
'    cmdIngNuevos.Enabled = True
'    Label16.Visible = True
'    Label5.Visible = True
'    cmbMarca.Visible = True
'    cmbRubro.Visible = True
'    cmbMarca.Enabled = False
'    cmbRubro.Enabled = False
'    Framenoencontrados.Enabled = False
'End If


Call cerrarhoja

Exit Sub
ImportarArticulos_err:
    MousePointer = vbNormal
    fraResumen.Visible = False
    MsgBox "Error al importar: " & Err.Description & " " & Err.Number
    
  
  
End Sub








