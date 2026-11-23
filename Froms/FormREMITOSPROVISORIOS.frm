VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form FormREMITOSPROVISORIOS 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "R e m i t o s   P r o v i s o r i o s "
   ClientHeight    =   7320
   ClientLeft      =   -195
   ClientTop       =   3075
   ClientWidth     =   11640
   Icon            =   "FormREMITOSPROVISORIOS.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7320
   ScaleWidth      =   11640
   Begin VB.CommandButton btnAlta 
      Caption         =   "&Nuevo"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   600
      Left            =   8040
      Picture         =   "FormREMITOSPROVISORIOS.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   6600
      Width           =   1170
   End
   Begin VB.CommandButton btnreimprimir 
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
      Height          =   600
      Left            =   9240
      Picture         =   "FormREMITOSPROVISORIOS.frx":09CC
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   6600
      Width           =   1050
   End
   Begin VB.CommandButton btnquit 
      Cancel          =   -1  'True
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
      Height          =   600
      Left            =   10275
      Picture         =   "FormREMITOSPROVISORIOS.frx":119A
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   6600
      Width           =   1170
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   6255
      Left            =   240
      TabIndex        =   3
      Top             =   240
      Width           =   11205
      _ExtentX        =   19764
      _ExtentY        =   11033
      _Version        =   393216
      Style           =   1
      Tabs            =   2
      TabHeight       =   520
      TabCaption(0)   =   "Datos de cliente"
      TabPicture(0)   =   "FormREMITOSPROVISORIOS.frx":12E4
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Frameencabezado"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Framecliente"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Frame1"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "BtnSiguiente"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).ControlCount=   4
      TabCaption(1)   =   "Detalle"
      TabPicture(1)   =   "FormREMITOSPROVISORIOS.frx":1300
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Command3"
      Tab(1).Control(1)=   "Command1"
      Tab(1).Control(2)=   "btnquitaritem"
      Tab(1).Control(3)=   "btnquitartodo"
      Tab(1).Control(4)=   "txtbusquedaxcodigo"
      Tab(1).Control(5)=   "Btnotrosdatos"
      Tab(1).Control(6)=   "gridDetalle"
      Tab(1).ControlCount=   7
      Begin VB.CommandButton BtnSiguiente 
         Caption         =   "&Siguiente >>"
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
         Left            =   9480
         TabIndex        =   47
         Top             =   4440
         Width           =   1335
      End
      Begin VB.CommandButton Command3 
         Caption         =   "Transporte"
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
         Left            =   -66120
         Picture         =   "FormREMITOSPROVISORIOS.frx":131C
         TabIndex        =   45
         ToolTipText     =   "Quitar item seleccionado"
         Top             =   4440
         Width           =   1335
      End
      Begin VB.CommandButton Command1 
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
         Height          =   315
         Left            =   -73320
         Picture         =   "FormREMITOSPROVISORIOS.frx":197A
         TabIndex        =   44
         ToolTipText     =   "Quitar item seleccionado"
         Top             =   4440
         Width           =   855
      End
      Begin VB.Frame Frame1 
         Height          =   975
         Left            =   360
         TabIndex        =   34
         Top             =   3360
         Width           =   10455
         Begin VB.TextBox txtprovdeentrega 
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
            Left            =   1440
            TabIndex        =   37
            Top             =   480
            Width           =   2775
         End
         Begin VB.TextBox txtlocdeentrega 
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
            Left            =   6000
            TabIndex        =   36
            Top             =   120
            Width           =   3855
         End
         Begin VB.TextBox TextEntrega 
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
            Left            =   1440
            TabIndex        =   35
            Top             =   120
            Width           =   3735
         End
         Begin VB.Label Label34 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Prov. de Ent."
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   -50
            TabIndex        =   43
            Top             =   480
            Width           =   1500
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Loc."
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
            Left            =   5400
            TabIndex        =   42
            Top             =   120
            Width           =   450
         End
         Begin VB.Label lblnombrevendedor 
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
            Left            =   6720
            TabIndex        =   41
            Top             =   480
            Width           =   2400
         End
         Begin VB.Label Label35 
            Alignment       =   1  'Right Justify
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
            Height          =   315
            Left            =   4680
            TabIndex        =   40
            Top             =   480
            Width           =   1260
         End
         Begin VB.Label lblcodvendedor 
            Alignment       =   1  'Right Justify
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
            Left            =   6015
            TabIndex        =   39
            Top             =   480
            Width           =   720
         End
         Begin VB.Label Label15 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Lug.de Ent.:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   -50
            TabIndex        =   38
            Top             =   120
            Width           =   1500
         End
      End
      Begin VB.CommandButton btnquitaritem 
         Height          =   315
         Left            =   -64700
         Picture         =   "FormREMITOSPROVISORIOS.frx":1FD8
         Style           =   1  'Graphical
         TabIndex        =   33
         ToolTipText     =   "Quitar item seleccionado"
         Top             =   4440
         Width           =   375
      End
      Begin VB.CommandButton btnquitartodo 
         Height          =   315
         Left            =   -64320
         Picture         =   "FormREMITOSPROVISORIOS.frx":2636
         Style           =   1  'Graphical
         TabIndex        =   32
         ToolTipText     =   "Quita todos los item cargados"
         Top             =   4440
         Width           =   375
      End
      Begin VB.TextBox txtbusquedaxcodigo 
         Height          =   315
         Left            =   -74880
         TabIndex        =   31
         Top             =   4440
         Width           =   1575
      End
      Begin VB.Frame Framecliente 
         Height          =   1815
         Left            =   360
         TabIndex        =   12
         Top             =   1560
         Width           =   10455
         Begin VB.TextBox txtnombredecliente 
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
            Left            =   2400
            TabIndex        =   21
            Top             =   240
            Width           =   4095
         End
         Begin VB.TextBox TextProvin 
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
            Left            =   1440
            TabIndex        =   20
            Top             =   960
            Width           =   2175
         End
         Begin VB.TextBox TextCodigoPos 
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
            Left            =   4200
            TabIndex        =   19
            Top             =   960
            Width           =   975
         End
         Begin VB.TextBox txtdomicilio 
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
            Left            =   1440
            TabIndex        =   18
            Top             =   600
            Width           =   3735
         End
         Begin VB.TextBox Textlocalidad 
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
            Left            =   1440
            TabIndex        =   17
            Top             =   1320
            Width           =   3735
         End
         Begin VB.CommandButton Command2 
            Caption         =   "..."
            Height          =   315
            Left            =   6480
            TabIndex        =   16
            Top             =   240
            Width           =   375
         End
         Begin VB.TextBox TextCuit 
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
            Left            =   7680
            TabIndex        =   15
            Top             =   600
            Width           =   2175
         End
         Begin VB.TextBox Texttelefono 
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
            Left            =   7680
            TabIndex        =   14
            Top             =   960
            Width           =   2175
         End
         Begin VB.ComboBox ComboIva 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Left            =   7680
            TabIndex        =   13
            Text            =   "ComboIva"
            Top             =   1320
            Width           =   2175
         End
         Begin VB.Label lblcodcliente 
            Alignment       =   1  'Right Justify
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
            Left            =   1440
            TabIndex        =   30
            Top             =   240
            Width           =   975
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Nombre:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   465
            TabIndex        =   29
            Top             =   240
            Width           =   900
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Domicilio:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   105
            TabIndex        =   28
            Top             =   600
            Width           =   1260
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Loc.:"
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
            Left            =   780
            TabIndex        =   27
            Top             =   1320
            Width           =   630
         End
         Begin VB.Label Label4 
            Caption         =   "C.P.:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   3720
            TabIndex        =   26
            Top             =   960
            Width           =   375
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Provincia:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   120
            TabIndex        =   25
            Top             =   960
            Width           =   1260
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Condición I.V.A.:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   5760
            TabIndex        =   24
            Top             =   1320
            Width           =   1860
         End
         Begin VB.Label EtiTel 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Tel.:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   6720
            TabIndex        =   23
            Top             =   960
            Width           =   900
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "C.U.I.T. Nº:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   6120
            TabIndex        =   22
            Top             =   600
            Width           =   1500
         End
      End
      Begin VB.Frame Frameencabezado 
         Height          =   1215
         Left            =   360
         TabIndex        =   5
         Top             =   360
         Width           =   10455
         Begin VB.TextBox txtordendecompra 
            Alignment       =   1  'Right Justify
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   300
            Left            =   2400
            TabIndex        =   8
            Top             =   720
            Width           =   1335
         End
         Begin VB.TextBox txtnrodeliquidacion 
            Alignment       =   1  'Right Justify
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   300
            Left            =   5520
            TabIndex        =   7
            Top             =   720
            Width           =   1575
         End
         Begin VB.TextBox TextFecha 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Left            =   2400
            TabIndex        =   6
            Top             =   240
            Width           =   1335
         End
         Begin VB.Label Label32 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Ord. de Compra:"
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
            Left            =   600
            TabIndex        =   11
            Top             =   720
            Width           =   1710
         End
         Begin VB.Label Label30 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Liquidación Nº:"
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
            Left            =   3840
            TabIndex        =   10
            Top             =   720
            Width           =   1635
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Fecha:"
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
            Left            =   -240
            TabIndex        =   9
            Top             =   240
            Width           =   1605
         End
      End
      Begin VB.CommandButton Btnotrosdatos 
         Caption         =   "Otros datos"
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
         Left            =   -67350
         Picture         =   "FormREMITOSPROVISORIOS.frx":2C94
         TabIndex        =   4
         ToolTipText     =   "Quitar item seleccionado"
         Top             =   4440
         Width           =   1215
      End
      Begin MSFlexGridLib.MSFlexGrid gridDetalle 
         Height          =   3975
         Left            =   -74880
         TabIndex        =   46
         Top             =   480
         Width           =   10935
         _ExtentX        =   19288
         _ExtentY        =   7011
         _Version        =   393216
         Rows            =   37
         Cols            =   25
         FixedCols       =   2
         RowHeightMin    =   315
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
   End
End
Attribute VB_Name = "FormREMITOSPROVISORIOS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Msg As String
Dim lInEdit As Boolean
Dim codigo2 As Integer

Dim modif As Boolean

Dim idcomprobante As Long
Dim fccliente As Boolean


Dim conn As New ADODB.Connection



Const fmtNro = "######0.00"


Private Sub btnAlta_Click()


Call LimpioPantalla
Call EnableEdit(True)
Call cargocombostodos

Me.txtordendecompra.Text = 0
Me.txtordendecompra.Text = Format(txtordendecompra.Text, "00000000")

Me.txtnrodeliquidacion.Text = 0
Me.txtnrodeliquidacion.Text = Format(txtnrodeliquidacion.Text, "00000000")

TextFecha.Text = Date
ComboIva.Text = "0 - Consumidor Final"


Command2.SetFocus




End Sub

Private Sub Btnotrosdatos_Click()


FormOTROSDATOSFACTREMITO.Show vbModal


End Sub

Private Sub btnquit_Click()


If lInEdit Then
    Call LimpioPantalla
    Call InitGrid
    EnableEdit False
    fccliente = False
Else
    OPIMPRIMIR = ""
    'If frmTRANSPORTEPORFACTURA.Visible = False Then
    Unload frmTRANSPORTEPORFACTURA
    Unload FormOTROSDATOSFACTREMITO
    
    'End If
    Unload Me
End If




End Sub

Private Sub btnquitaritem_Click()





Dim strMsg As String
Dim nDesp As Long
Dim nDesp2 As Long

If gridDetalle.RowSel > 1 Then

For nDesp = 1 To gridDetalle.Cols - 1
    gridDetalle.TextMatrix(gridDetalle.RowSel, nDesp) = ""
Next
    
For nDesp2 = 1 To gridDetalle.Rows - 1
    If nDesp2 < 29 Then
        If gridDetalle.TextMatrix(nDesp2, 1) = "" Then
            If gridDetalle.TextMatrix(nDesp2 + 1, 1) <> "" Then
                For nDesp = 1 To gridDetalle.Cols - 1
                    gridDetalle.TextMatrix(nDesp2, nDesp) = gridDetalle.TextMatrix(nDesp2 + 1, nDesp)
                    gridDetalle.TextMatrix(nDesp2 + 1, nDesp) = ""
                Next
            End If
        End If
    End If
Next

End If

'modif = True
'EditarLinea True
'Call SumarTotales
'txtCodigo.SetFocus
Call numerargrid




End Sub

Private Sub btnquitartodo_Click()

    Dim strMsg As String
    strMsg = "¿Está seguro que desea anular todos lo datos" & Chr(13) & " cargados en el comprobante?"
    If MsgBox(strMsg, vbYesNo + vbQuestion, "Atención") = vbYes Then
        Call ClearGrid
        
    
    End If





End Sub

Private Sub btnreimprimir_Click()

Call IMPREMITOPQSC1


End Sub

Private Sub BtnSiguiente_Click()

Me.SSTab1.Tab = 1
txtbusquedaxcodigo.SetFocus


End Sub

Private Sub Command1_Click()

OPIMPRIMIR = "REMITOSPROVISORIOSBUSQ"
Aux1 = 0
'frmBUSPRODUCTOSparafacturar.Show vbModal
OPIMPRIMIR = ""


End Sub

Private Sub Command2_Click()

    OPIMPRIMIR = "REMITOSPROVISORIOSBUSQ"
    frmBUSCLIENTES.Show vbModal
    OPIMPRIMIR = ""
    Me.BtnSiguiente.SetFocus



End Sub

Private Sub Command3_Click()

frmTRANSPORTEPORFACTURA.Show vbModal


End Sub

Private Sub Form_Load()

Call CenterWin(Me)



If Principal.lblflato.BorderStyle = 0 Then
    
    Me.BackColor = &H8000000F
    
    conn.ConnectionString = Connect
Else
    Me.BackColor = &H80&
    
    conn.ConnectionString = ConnectPRUEBA
End If

conn.Open



Call LimpioPantalla
Call EnableEdit(False)

'Call combocliente
Call cargocombostodos
Call InitGrid

fccliente = False



idclientefc = 0

Me.SSTab1.Tab = 0





    Call PieDeFormulario(Me)
End Sub











Private Sub LimpioPantalla()


TextFecha.Text = ""








txtordendecompra.Text = ""
txtnrodeliquidacion.Text = ""


lblcodcliente.Caption = ""
TextCuit.Text = ""
Texttelefono.Text = ""
txtdomicilio.Text = ""
TextProvin.Text = ""
Textlocalidad.Text = ""
TextCodigoPos.Text = ""
txtbusquedaxcodigo.Text = "00000000000"
TextEntrega.Text = ""

'TextBultos.Text = ""
'txtkilos.Text = ""


FormOTROSDATOSFACTREMITO.TextBultos.Text = "0"
FormOTROSDATOSFACTREMITO.txtkilos.Text = "0"
FormOTROSDATOSFACTREMITO.txtvalorseguro.Text = "0"
FormOTROSDATOSFACTREMITO.txtobservaciones.Text = ""

lblnombrevendedor.Caption = ""
lblcodvendedor.Caption = ""

frmTRANSPORTEPORFACTURA.Lblcodtransporte.Caption = ""
frmTRANSPORTEPORFACTURA.lblnombtransporte.Caption = ""
txtprovdeentrega.Text = ""
txtlocdeentrega.Text = ""
txtnombredecliente.Text = ""


ComboIva.Clear



idclientefc = 0
idcomprobante = 0

Call ClearGrid



End Sub






Private Sub InitGrid()
    Dim nDesp As Long
    Dim s As Integer
    
    With gridDetalle
        .Clear
        .Cols = 18
        .Rows = 30
        .Font.Size = 8
        
        .TextMatrix(0, 0) = ""
        .TextMatrix(0, 1) = "Fila"
        .TextMatrix(0, 2) = "Código"
        .TextMatrix(0, 3) = "Descripción"
        
        
        .TextMatrix(0, 4) = "Unid."

        
        .TextMatrix(0, 5) = "Cant"
        
        .TextMatrix(0, 6) = "*?"
        
        .TextMatrix(0, 7) = "P. Unit"
        .TextMatrix(0, 8) = "Bonif"
        .TextMatrix(0, 9) = "IVA"
        .TextMatrix(0, 10) = "Importe"
        
        .TextMatrix(0, 11) = "Bultos"
        .TextMatrix(0, 12) = "Lote"
        .TextMatrix(0, 13) = "Partida"
        .TextMatrix(0, 14) = "UnidadVTA"
        .TextMatrix(0, 15) = "" ' idremito pendiente
        .TextMatrix(0, 16) = "" ' impuestocaperco
        .TextMatrix(0, 17) = "" ' pesoprod
        
        .ColWidth(0) = 0
        .ColWidth(1) = 400
        .ColWidth(2) = 800
        .ColWidth(3) = 3800
        .ColWidth(4) = 600
        .ColWidth(5) = 600
        .ColWidth(6) = 500
        
        .ColWidth(7) = 1000
        .ColWidth(8) = 800
        .ColWidth(9) = 500
        .ColWidth(10) = 1000
        .ColWidth(11) = 0
        .ColWidth(12) = 0 '1000
        .ColWidth(13) = 0 '1000
        .ColWidth(14) = 0 '1500
        .ColWidth(15) = 0
        .ColWidth(16) = 0
        .ColWidth(17) = 0
        
        
        .ColAlignment(1) = 1
        .ColAlignment(2) = 1
        .ColAlignment(3) = 1
        
        .ColAlignment(4) = 7
        .ColAlignment(5) = 7
        .ColAlignment(6) = 7
        .ColAlignment(7) = 7
        .ColAlignment(8) = 7
        .ColAlignment(9) = 7
        .ColAlignment(10) = 7
        
        .ColAlignment(11) = 1
        .ColAlignment(12) = 1
        .ColAlignment(13) = 1
        .ColAlignment(14) = 1
        .ColAlignment(15) = 1
        
        
        .ColAlignment(16) = 7
        .ColAlignment(17) = 7
        
        For s = 0 To 17
            .Row = 0
            .Col = s
            .CellFontBold = True
            .CellBackColor = vbCyan
        Next s

        
    
    
    
    End With
End Sub





























Private Sub EnableEdit(lEdit As Boolean)
    lInEdit = lEdit
    
    
    
    Frame1.Enabled = lEdit
    
    Frameencabezado.Enabled = lEdit
    Framecliente.Enabled = lEdit
    gridDetalle.Enabled = lEdit
    txtbusquedaxcodigo.Enabled = lEdit
    TextEntrega.Enabled = lEdit
    
    
    
    
    
    BtnSiguiente.Enabled = lEdit

    
    
    
    Me.Btnotrosdatos.Enabled = lEdit
    
    
    
    Me.btnquitaritem.Enabled = lEdit
    Me.btnquitartodo.Enabled = lEdit
    
    Command1.Enabled = lEdit
    Command3.Enabled = lEdit
    
    btnreimprimir.Enabled = lEdit
    btnAlta.Enabled = Not lEdit
    
    
    
    btnquit.Caption = IIf(lEdit, "Cancelar", "Salir")
    
    
    
    



End Sub





Private Function cargocombostodos()
    '******************
    'Llenado de combos.
    '******************
    
    '---------------------
    'Condiciones de I.V.A.
    '---------------------
    
    ComboIva.Clear
    ComboIva.AddItem "0 - Consumidor Final"
    ComboIva.AddItem "1 - Inscripto"
    ComboIva.AddItem "2 - No Inscripto"
    ComboIva.AddItem "3 - Exento"
    ComboIva.AddItem "4 - Resp. Monotributo"

End Function





Private Sub ClearGrid()
Dim x As Long
Dim Y As Long

    With gridDetalle
        For x = 1 To .Cols - 1
            For Y = 1 To .Rows - 1
                .TextMatrix(Y, x) = ""
            Next
        Next
    End With
    
End Sub










Public Function cargadatos(nrocliente As Long)
    
    Dim sql As String
    Dim rs As New ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    'rs.Open sql, Conn, adLockOptimistic
    'rs.Close
    
    sql = " SELECT  *  From Clientes WHERE  Clientes.id = " & nrocliente
    rs.Open sql, conn, adLockOptimistic
    
    If (rs.BOF And rs.EOF) = False Then
        fccliente = True
    
        
        TextCuit.Text = ""
        Texttelefono.Text = ""
        txtdomicilio.Text = ""
        TextProvin.Text = ""
        Textlocalidad.Text = ""
        TextCodigoPos.Text = ""
        txtnombredecliente.Text = ""
        txtlocdeentrega.Text = ""
        TextEntrega.Text = ""
        idclientefc = 0
        lblnombrevendedor.Caption = ""
        lblcodvendedor.Caption = ""
        
        txtprovdeentrega.Text = ""
        
        frmTRANSPORTEPORFACTURA.Lblcodtransporte.Caption = ""
        frmTRANSPORTEPORFACTURA.lblnombtransporte.Caption = ""

        
        
        
        
        idclientefc = rs.Fields("Id").Value
        
        lblcodcliente.Caption = rs.Fields("CodCli").Value
        
        If Not IsNull(rs.Fields("RazonSoc").Value) Then
            Me.txtnombredecliente.Text = rs.Fields("RazonSoc").Value
        End If
        
        If Not IsNull(rs.Fields("DomCom").Value) Then
            Me.txtdomicilio.Text = rs.Fields("DomCom").Value
        End If
        
        If Not IsNull(rs.Fields("Localidad")) Then
             Textlocalidad.Text = rs.Fields("Localidad")
        End If
        
        If Not IsNull(rs.Fields("CodigoPos")) Then
            TextCodigoPos.Text = rs.Fields("CodigoPos")
        End If
        
        If Not IsNull(rs.Fields("prov")) Then
            TextProvin.Text = Provcliente(idclientefc)
        End If
        
        
        If Not IsNull(rs.Fields("ENT_PROV")) Then
            Me.txtprovdeentrega.Text = ProvclienteDEENTREGA(idclientefc)
        End If

        
        
        
        If Not IsNull(rs.Fields("CUIT")) Then
            TextCuit.Text = rs.Fields("CUIT")
        End If
        
        'If Not IsNull(rs.Fields("horario")) Then
        '    TextHorario.Text = rs.Fields("Horario")
        'End If
        
        If Not IsNull(rs.Fields("te")) Then
            Texttelefono.Text = rs.Fields("te").Value
        End If
        
        If Not IsNull(rs.Fields("LUGARENTREGA")) Then
            TextEntrega.Text = rs.Fields("LUGARENTREGA").Value
        End If
        
        If Not IsNull(rs.Fields("ENT_LOCA")) Then
            txtlocdeentrega.Text = rs.Fields("ENT_LOCA").Value
        End If

        
        
        
        
        If Not IsNull(rs.Fields("IVA")) Then
            ComboIva.Text = rs.Fields("IVA").Value
        Else
            Msg = "Atención!!!" & Chr(13) & Chr(10)
            Msg = Msg & "El cliente que acaba de seleccionar no tiene cargada la condición de I.V.A."
            Msg = Msg & Chr(13) & Chr(10) & "Debe actualizar la base de Clientes "
            Msg = Msg & "o bien ingresarla manualmente cada vez que emita un comprobante del mismo."
            Beep
            MsgBox Msg, 4144, "Error"
        End If
        
        'Call aplicaNroseguniva
        Call cargovendedor
        Call cargotransporte
    
    End If
    rs.Close

End Function





Private Sub Form_Unload(Cancel As Integer)

    On Error Resume Next
    conn.Close


End Sub



Private Function Provcliente(nro As Long) As String

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

rs.Open " SELECT Provincias.Descripcion, Clientes.id " & _
        " FROM Clientes INNER JOIN Provincias ON Clientes.prov = Provincias.Codigo " & _
        " WHERE  Clientes.id =" & nro, conn, adLockOptimistic
        

If (rs.BOF And rs.EOF) = False Then
    Provcliente = rs.Fields("Descripcion").Value
End If
rs.Close

End Function




Private Function ProvclienteDEENTREGA(nro As Long) As String

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

rs.Open " SELECT Provincias.Descripcion, Clientes.id " & _
        " FROM Clientes INNER JOIN Provincias ON Clientes.ENT_PROV = Provincias.Codigo " & _
        " WHERE  Clientes.id =" & nro, conn, adLockOptimistic
        

If (rs.BOF And rs.EOF) = False Then
    ProvclienteDEENTREGA = rs.Fields("Descripcion").Value
End If
rs.Close

End Function















Private Function cargovendedor()


Dim sql As String

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset


sql = " SELECT Vendedor.Codigo, Vendedor.Nombre, Clientes.id, Clientes.CodCli, Clientes.Activo, Vendedor.PorcInic, Vendedor.comisionvta " & _
      " FROM Clientes INNER JOIN Vendedor ON Clientes.Vendedor = Vendedor.Codigo " & _
      " WHERE  Clientes.id = " & idclientefc & "  AND  Clientes.Activo=True "

rs.Open sql, conn, adLockOptimistic
If (rs.EOF And rs.BOF) = False Then
    Me.lblcodvendedor.Caption = rs.Fields("Codigo").Value
    Me.lblnombrevendedor.Caption = rs.Fields("Nombre").Value
End If

rs.Close


End Function




Private Function cargotransporte()

Dim sql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

sql = " SELECT Clientes.id, Clientes.CodCli, Transporte.RazonSocial, Transporte.Codigo, Clientes.Activo " & _
      " FROM Clientes INNER JOIN Transporte ON Clientes.Transporte = Transporte.Codigo " & _
      " WHERE  Clientes.id  = " & idclientefc & "   AND  Clientes.Activo=True "

rs.Open sql, conn, adLockOptimistic

If (rs.EOF And rs.BOF) = False Then
    frmTRANSPORTEPORFACTURA.Lblcodtransporte.Caption = rs.Fields("Codigo").Value
    frmTRANSPORTEPORFACTURA.lblnombtransporte.Caption = rs.Fields("RazonSocial").Value
End If

rs.Close


End Function









Private Sub gridDetalle_DblClick()

    OPIMPRIMIR = "REMITOSPROVISORIOSBUSQ"
    Aux1 = Me.gridDetalle.RowSel
    frmDETALLEDEITEMPORCOMPROBANTE.Show vbModal
    OPIMPRIMIR = ""


End Sub

Private Sub txtbusquedaxcodigo_GotFocus()
    txtbusquedaxcodigo.SelStart = 0
    txtbusquedaxcodigo.SelLength = Len(txtbusquedaxcodigo.Text)


End Sub

Private Sub txtbusquedaxcodigo_KeyPress(KeyAscii As Integer)

Dim f As String
If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    Aux1 = 0
    OPIMPRIMIR = "REMITOSPROVISORIOSBUSQ"
    'frmBUSPRODUCTOSparafacturar.Show vbModal
    OPIMPRIMIR = ""
End If

f = UCase(Chr(KeyAscii))
KeyAscii = Asc(f)



End Sub




Public Function Nrofilalibre() As Integer
Dim i0 As Integer
    For i0 = 1 To Me.gridDetalle.Rows - 1
        If Len(Trim$(gridDetalle.TextMatrix(i0, 2))) = 0 Then
            Nrofilalibre = i0
            Exit For
        End If
    Next i0
End Function


Private Function numerargrid()
Dim i0 As Integer
    For i0 = 1 To Me.gridDetalle.Rows - 1
        If Len(Trim$(gridDetalle.TextMatrix(i0, 2))) > 0 Then
            gridDetalle.TextMatrix(i0, 1) = i0
        End If
    Next i0
End Function



Private Sub txtnrodeliquidacion_GotFocus()

    txtnrodeliquidacion.SelStart = 0
    txtnrodeliquidacion.SelLength = Len(txtnrodeliquidacion.Text)



End Sub

Private Sub txtordendecompra_GotFocus()

    txtordendecompra.SelStart = 0
    txtordendecompra.SelLength = Len(txtordendecompra.Text)


End Sub




Private Sub IMPREMITOPQSC1()




Dim nDesp As Long
Dim sTemp As String


Dim Cont As Integer

Printer.PaperSize = vbPRPSA4
Printer.ScaleMode = vbCentimeters
Printer.Orientation = 1
Printer.Font.Underline = False
'Printer.Font.Bold = False

Printer.FontName = "Times New Roman"
Printer.FontSize = 11
Printer.FontBold = True

With Printer
        
        .CurrentY = 3.9
        
        .CurrentX = 14.2
        sTemp = Left$(Me.TextFecha.Text, 2)
        Printer.Print sTemp;
        .CurrentX = 15.4
        sTemp = Mid$(Me.TextFecha.Text, 4, 2)
        Printer.Print sTemp;
        .CurrentX = 16.6
        sTemp = Mid$(Me.TextFecha.Text, 7, 4)
        Printer.Print sTemp
    
        .CurrentY = 2.7
        .CurrentX = 2
        sTemp = "E-mail: contacto@pqssa.com"
        Printer.Print sTemp
    
        .CurrentY = 3.9
        .CurrentX = 8.5
        sTemp = "II.BB.: CM 902-789367-5"
        Printer.Print sTemp
    
        .CurrentY = 5.7
        .CurrentX = 3
        sTemp = Me.txtnombredecliente.Text
        Printer.Print sTemp
    
        .CurrentX = 3
        sTemp = Me.txtdomicilio.Text & "  " & TextProvin.Text
        Printer.Print sTemp
    
        .CurrentX = 3
        sTemp = Me.Textlocalidad.Text & " - " & Me.TextCodigoPos.Text
        Printer.Print sTemp
    
        .CurrentY = 8
        .CurrentX = 3.9
    
        Cont = 3
        While Not Right(Left(ComboIva.Text, Cont), 3) = " - "
            Cont = Cont + 1
        Wend
        
        sTemp = Right(Me.ComboIva.Text, Len(Me.ComboIva.Text) - Cont)
        Printer.Print sTemp;
    
        .CurrentX = 14.1
        sTemp = Me.TextCuit.Text
        Printer.Print sTemp
    
        .CurrentY = 9
        .CurrentX = 5.3
    
        'Cont = 3
        'While Not Right(Left(ComboCondPago.Text, Cont), 3) = " - "
        '    Cont = Cont + 1
        'Wend
    
        'sTemp = Right(Me.ComboCondPago.Text, Len(Me.ComboCondPago.Text) - Cont)
        'Printer.Print sTemp;

        .CurrentX = 10.5
        sTemp = Me.lblcodcliente.Caption
        Printer.Print sTemp;
        
        
        
        .CurrentX = 13.5
        sTemp = IIf(Me.txtordendecompra.Text = "00000000", "", Me.txtordendecompra.Text)
        Printer.Print sTemp

    
        
        
        
        .CurrentY = 10.7
    
        '.TextMatrix(0, 0) = ""
        '.TextMatrix(0, 1) = "Fila"
        '.TextMatrix(0, 2) = "Código"
        '.TextMatrix(0, 3) = "Descripción"
        '.TextMatrix(0, 4) = "Cant"
        '.TextMatrix(0, 5) = "P. Unit"
        '.TextMatrix(0, 6) = "Bonif"
        '.TextMatrix(0, 7) = "IVA"
        '.TextMatrix(0, 8) = "Importe"
        '.TextMatrix(0, 9) = "Bultos"
        '.TextMatrix(0, 10) = "Lote"
        '.TextMatrix(0, 11) = "Partida"
        '.TextMatrix(0, 12) = "UnidadVTA"
        '.TextMatrix(0, 13) = "" ' idremito pendiente

        For nDesp = 1 To Me.gridDetalle.Rows - 1
            If Not gridDetalle.TextMatrix(nDesp, 3) = "" Then
                Printer.Font.Size = 11
                Printer.Font.Bold = True
            
                sTemp = gridDetalle.TextMatrix(nDesp, 4)
                Printer.CurrentX = 2
                Printer.Print sTemp;
            
                sTemp = ""
            
                If Not gridDetalle.TextMatrix(nDesp, 12) = "UN" Then
                    sTemp = gridDetalle.TextMatrix(nDesp, 12) & "  ."
                End If
            
                sTemp = sTemp & " " & gridDetalle.TextMatrix(nDesp, 3)
                Printer.CurrentX = 3.8
                Printer.Print sTemp;
            
                sTemp = gridDetalle.TextMatrix(nDesp, 2)
                Printer.CurrentX = 15
                Printer.Print sTemp
            
                'sTemp = gridDetalle.TextMatrix(nDesp, 5) & IIf(CDbl(gridDetalle.TextMatrix(nDesp, 6)) > 0, " -" & gridDetalle.TextMatrix(nDesp, 6), "")
                'Printer.CurrentX = 14.5
                'Printer.Print sTemp;
            
                'sTemp = gridDetalle.TextMatrix(nDesp, 8)
                'Printer.CurrentX = 17.5
                'Printer.Print sTemp
            
           End If
        Next nDesp
        
        sTemp = ""
        
        
        Printer.CurrentY = Printer.CurrentY + 2
        
        With frmTRANSPORTEPORFACTURA
            If Len(Trim$(.lblnombtransporte.Caption)) > 0 Then
                sTemp = "Transporte: " & .lblnombtransporte.Caption
            End If
                
            If Len(Trim$(.lblnombchofer.Caption)) > 0 Then
                sTemp = sTemp & " " & "Chofer: " & .lblnombchofer.Caption
            End If
                
            If Len(Trim$(.txtpatente.Text)) > 0 Then
                sTemp = sTemp & " " & "Patente: " & .txtpatente.Text
            End If
                
            Printer.CurrentX = 2
            Printer.Print sTemp
        
        End With
        
        sTemp = ""
        
        With FormOTROSDATOSFACTREMITO
            
            If Len(Trim$(.TextBultos.Text)) > 0 And .TextBultos <> "0" Then
                sTemp = "Bultos: " & .TextBultos.Text
            End If
                
            If Len(Trim$(.txtkilos.Text)) > 0 And .txtkilos <> "0" Then
                sTemp = sTemp & " " & "Kilos: " & .txtkilos.Text
            End If
                
            If Len(Trim$(.txtvalorseguro.Text)) > 0 And .txtvalorseguro <> "0" Then
                sTemp = sTemp & " " & "Seguro " & .txtvalorseguro.Text
            End If
                
            Printer.CurrentX = 2
            Printer.Print sTemp
            
            sTemp = ""

            
            If Len(Trim$(.txtobservaciones.Text)) > 0 Then
                sTemp = .txtobservaciones.Text
            End If
            Printer.CurrentX = 2
            Printer.Print sTemp
            sTemp = ""
            
            If Len(Trim$(.txtobservaciones2.Text)) > 0 Then
                sTemp = .txtobservaciones2.Text
            End If
            Printer.CurrentX = 2
            Printer.Print sTemp
            sTemp = ""
            
            If Len(Trim$(.txtobservaciones3.Text)) > 0 Then
                sTemp = .txtobservaciones3.Text
            End If
            Printer.CurrentX = 2
            Printer.Print sTemp
            sTemp = ""

        End With
    .EndDoc
End With





End Sub





