VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmLISTADOProveepropeg 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   9195
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   14025
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9195
   ScaleWidth      =   14025
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command3 
      Height          =   315
      Left            =   12960
      Picture         =   "frmLISTADOProveepropegNew.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   16
      Top             =   3120
      Width           =   375
   End
   Begin VB.ComboBox cmbestado 
      Height          =   315
      Left            =   8280
      Style           =   2  'Dropdown List
      TabIndex        =   15
      Top             =   2040
      Width           =   1695
   End
   Begin VB.CommandButton BtnCantLetras 
      Caption         =   "Letras por Cols"
      Height          =   375
      Left            =   7320
      TabIndex        =   14
      Top             =   360
      Width           =   1335
   End
   Begin VB.PictureBox Picture 
      Height          =   705
      Left            =   15840
      Picture         =   "frmLISTADOProveepropegNew.frx":058A
      ScaleHeight     =   645
      ScaleWidth      =   1455
      TabIndex        =   13
      Top             =   240
      Visible         =   0   'False
      Width           =   1515
   End
   Begin VB.ComboBox cmbOrden 
      Height          =   315
      Left            =   15840
      Style           =   2  'Dropdown List
      TabIndex        =   12
      Top             =   960
      Width           =   2295
   End
   Begin VB.ComboBox cmbListcampos 
      Height          =   315
      Left            =   16320
      Style           =   2  'Dropdown List
      TabIndex        =   11
      Top             =   1680
      Width           =   2415
   End
   Begin VB.CommandButton Command2 
      Caption         =   "&Consultar"
      Default         =   -1  'True
      Height          =   735
      Left            =   12840
      Picture         =   "frmLISTADOProveepropegNew.frx":152E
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
      Picture         =   "frmLISTADOProveepropegNew.frx":2854
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Limpia los combos para filtrar datos"
      Top             =   1200
      Width           =   855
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
      TabIndex        =   8
      Top             =   2760
      Width           =   2895
   End
   Begin VB.Frame Frame2 
      Height          =   855
      Left            =   0
      TabIndex        =   1
      Top             =   8160
      Width           =   13935
      Begin VB.CommandButton BtnImprimir 
         Caption         =   "&Imprimir"
         Height          =   735
         Left            =   12120
         Picture         =   "frmLISTADOProveepropegNew.frx":3AA2
         Style           =   1  'Graphical
         TabIndex        =   5
         ToolTipText     =   "Imprime el Listado de estado de stock mostrado en pantalla"
         Top             =   120
         Width           =   855
      End
      Begin VB.CommandButton BtnSalir 
         Cancel          =   -1  'True
         Caption         =   "Salir"
         Height          =   735
         Left            =   12960
         Picture         =   "frmLISTADOProveepropegNew.frx":3EE4
         Style           =   1  'Graphical
         TabIndex        =   4
         ToolTipText     =   "Sale de la consulta de Stock"
         Top             =   120
         Width           =   855
      End
      Begin VB.CommandButton BtnexpExcel 
         Caption         =   "&Excel"
         Height          =   735
         Left            =   11280
         Picture         =   "frmLISTADOProveepropegNew.frx":4326
         Style           =   1  'Graphical
         TabIndex        =   3
         ToolTipText     =   "Exporta el listado a un archivo de Excel"
         Top             =   120
         Width           =   855
      End
      Begin VB.CommandButton btnPDF 
         Caption         =   "&Genera PDF"
         Height          =   735
         Left            =   10440
         Style           =   1  'Graphical
         TabIndex        =   2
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
         TabIndex        =   7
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
         TabIndex        =   6
         Top             =   240
         Width           =   870
      End
   End
   Begin VB.CommandButton Command 
      Height          =   495
      Left            =   20040
      TabIndex        =   0
      Top             =   960
      Width           =   735
   End
   Begin MSFlexGridLib.MSFlexGrid Grd 
      Height          =   4575
      Left            =   0
      TabIndex        =   17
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
      TabIndex        =   18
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
   Begin MSComDlg.CommonDialog Controles 
      Left            =   15840
      Top             =   5640
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Label lblOrdenar 
      BorderStyle     =   1  'Fixed Single
      Height          =   315
      Left            =   0
      TabIndex        =   33
      Top             =   3120
      Width           =   12975
   End
   Begin VB.Label lblfiltroTransporteee 
      BorderStyle     =   1  'Fixed Single
      Height          =   255
      Left            =   16440
      TabIndex        =   32
      Top             =   7440
      Width           =   2415
   End
   Begin VB.Label lblfiltroVendedor 
      BorderStyle     =   1  'Fixed Single
      Height          =   255
      Left            =   15600
      TabIndex        =   31
      Top             =   6720
      Width           =   2415
   End
   Begin VB.Label lblordennn 
      BorderStyle     =   1  'Fixed Single
      Height          =   255
      Left            =   15480
      TabIndex        =   30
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
      TabIndex        =   29
      Top             =   2040
      Width           =   765
   End
   Begin VB.Label lblfiltrobajaSN 
      BorderStyle     =   1  'Fixed Single
      Caption         =   "((Afiliados.Estado) In ('Activo'))"
      Height          =   255
      Left            =   16800
      TabIndex        =   28
      Top             =   5160
      Width           =   3495
   End
   Begin VB.Label lblfiltroSeguro 
      BorderStyle     =   1  'Fixed Single
      Height          =   255
      Left            =   16800
      TabIndex        =   27
      Top             =   4800
      Width           =   4575
   End
   Begin VB.Label lblfiltroOcup 
      BorderStyle     =   1  'Fixed Single
      Height          =   255
      Left            =   16800
      TabIndex        =   26
      Top             =   4440
      Width           =   4575
   End
   Begin VB.Label lblfiltroplan 
      BorderStyle     =   1  'Fixed Single
      Height          =   255
      Left            =   16800
      TabIndex        =   25
      Top             =   4080
      Width           =   4575
   End
   Begin VB.Label lblfiltroIVA 
      BorderStyle     =   1  'Fixed Single
      Height          =   255
      Left            =   16800
      TabIndex        =   24
      Top             =   3720
      Width           =   4575
   End
   Begin VB.Label lblfiltroProv 
      BorderStyle     =   1  'Fixed Single
      Height          =   255
      Left            =   15600
      TabIndex        =   23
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
      TabIndex        =   22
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
      TabIndex        =   21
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
      TabIndex        =   20
      Top             =   2760
      Width           =   1965
   End
End
Attribute VB_Name = "frmLISTADOProveepropeg"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
