VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FormFac 
   BackColor       =   &H00000080&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "F A C T U R A"
   ClientHeight    =   8760
   ClientLeft      =   4560
   ClientTop       =   2475
   ClientWidth     =   11550
   ForeColor       =   &H80000008&
   Icon            =   "Factura.frx":0000
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   8760
   ScaleWidth      =   11550
   Begin VB.CommandButton btnModificacion 
      Caption         =   "Modificar"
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
      Left            =   5610
      Picture         =   "Factura.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   61
      Top             =   7770
      Width           =   1170
   End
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
      Left            =   4440
      Picture         =   "Factura.frx":058C
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   7770
      Width           =   1170
   End
   Begin VB.CommandButton btnanular 
      Caption         =   "Anular"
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
      Left            =   6780
      Picture         =   "Factura.frx":0B16
      Style           =   1  'Graphical
      TabIndex        =   60
      Top             =   7770
      Width           =   1170
   End
   Begin VB.CommandButton btnguardar 
      Caption         =   "Guardar"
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
      Left            =   9000
      Picture         =   "Factura.frx":0F58
      Style           =   1  'Graphical
      TabIndex        =   43
      Top             =   7770
      Width           =   1170
   End
   Begin VB.CommandButton btneliminar 
      Caption         =   "Eliminar"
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
      Left            =   7200
      Picture         =   "Factura.frx":14E2
      Style           =   1  'Graphical
      TabIndex        =   59
      Top             =   10920
      Width           =   1170
   End
   Begin VB.CommandButton btnreimprimir 
      Caption         =   "Reimprimir"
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
      Left            =   7950
      Picture         =   "Factura.frx":162C
      Style           =   1  'Graphical
      TabIndex        =   58
      Top             =   7770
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
      Left            =   10170
      Picture         =   "Factura.frx":1DFA
      Style           =   1  'Graphical
      TabIndex        =   57
      Top             =   7770
      Width           =   1170
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   7455
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   11235
      _ExtentX        =   19817
      _ExtentY        =   13150
      _Version        =   393216
      Style           =   1
      TabHeight       =   520
      TabCaption(0)   =   "Datos de cliente"
      TabPicture(0)   =   "Factura.frx":1F44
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
      TabPicture(1)   =   "Factura.frx":1F60
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "BtnDeudaMostrar"
      Tab(1).Control(1)=   "ComboCondVta"
      Tab(1).Control(2)=   "Combofamilia"
      Tab(1).Control(3)=   "ChckHojacompleta"
      Tab(1).Control(4)=   "btaningtasa"
      Tab(1).Control(5)=   "TextNroTarj"
      Tab(1).Control(6)=   "ComboCuotas"
      Tab(1).Control(7)=   "ComboNomTarj"
      Tab(1).Control(8)=   "Btnotrosdatos"
      Tab(1).Control(9)=   "btnremitospendientes"
      Tab(1).Control(10)=   "Command3"
      Tab(1).Control(11)=   "Command1"
      Tab(1).Control(12)=   "btnquitaritem"
      Tab(1).Control(13)=   "btnquitartodo"
      Tab(1).Control(14)=   "btndescuentoaltotal"
      Tab(1).Control(15)=   "txtbusquedaxcodigo"
      Tab(1).Control(16)=   "gridDetalle"
      Tab(1).Control(17)=   "Label12"
      Tab(1).Control(18)=   "lblcantDeudaendias"
      Tab(1).Control(19)=   "lbldeudacte"
      Tab(1).Control(20)=   "lblNombrefc"
      Tab(1).Control(21)=   "Label29"
      Tab(1).Control(22)=   "lblNoGravado"
      Tab(1).Control(23)=   "Lblvalortasaiibb"
      Tab(1).Control(24)=   "Label18"
      Tab(1).Control(25)=   "Label19"
      Tab(1).Control(26)=   "Label20"
      Tab(1).Control(27)=   "lblPERCP"
      Tab(1).Control(28)=   "Label9"
      Tab(1).Control(29)=   "Label13"
      Tab(1).Control(30)=   "lblDescuento"
      Tab(1).Control(31)=   "Label21"
      Tab(1).Control(32)=   "Label22"
      Tab(1).Control(33)=   "Label24"
      Tab(1).Control(34)=   "Label26"
      Tab(1).Control(35)=   "lblTotal"
      Tab(1).Control(36)=   "lblIva21"
      Tab(1).Control(37)=   "lblIva105"
      Tab(1).Control(38)=   "lblSubTotal1"
      Tab(1).Control(39)=   "lblSubtotal2"
      Tab(1).Control(40)=   "Label17"
      Tab(1).ControlCount=   41
      TabCaption(2)   =   "Busqueda"
      TabPicture(2)   =   "Factura.frx":1F7C
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "Frame3"
      Tab(2).Control(1)=   "grdbusqueda"
      Tab(2).ControlCount=   2
      Begin VB.CommandButton BtnDeudaMostrar 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0FF&
         Caption         =   "Estado de cuenta"
         Height          =   495
         Left            =   -65040
         MaskColor       =   &H00C0E0FF&
         Style           =   1  'Graphical
         TabIndex        =   115
         Top             =   320
         Width           =   1095
      End
      Begin VB.ComboBox ComboCondVta 
         Height          =   315
         Left            =   -74880
         Style           =   2  'Dropdown List
         TabIndex        =   113
         Top             =   5400
         Width           =   2295
      End
      Begin VB.ComboBox Combofamilia 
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
         Left            =   -72600
         Style           =   1  'Simple Combo
         TabIndex        =   108
         Top             =   5040
         Width           =   2175
      End
      Begin VB.CheckBox ChckHojacompleta 
         Caption         =   "En una hoja"
         Height          =   255
         Left            =   -60000
         TabIndex        =   107
         Top             =   4080
         Value           =   1  'Checked
         Width           =   1215
      End
      Begin VB.CommandButton btaningtasa 
         Caption         =   "Tasa IIBB"
         Height          =   315
         Left            =   -69000
         Picture         =   "Factura.frx":1F98
         TabIndex        =   95
         ToolTipText     =   "Quitar item seleccionado"
         Top             =   5040
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.TextBox TextNroTarj 
         Enabled         =   0   'False
         Height          =   315
         Left            =   -60000
         TabIndex        =   91
         Top             =   5760
         Width           =   1575
      End
      Begin VB.ComboBox ComboCuotas 
         Enabled         =   0   'False
         Height          =   315
         Left            =   -60000
         Style           =   2  'Dropdown List
         TabIndex        =   90
         Top             =   6480
         Width           =   735
      End
      Begin VB.ComboBox ComboNomTarj 
         Enabled         =   0   'False
         Height          =   315
         Left            =   -60000
         Style           =   2  'Dropdown List
         TabIndex        =   89
         Top             =   5040
         Width           =   1575
      End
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
         Left            =   9360
         TabIndex        =   88
         Top             =   5280
         Width           =   1335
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
         Left            =   -60120
         Picture         =   "Factura.frx":25F6
         TabIndex        =   87
         ToolTipText     =   "Quitar item seleccionado"
         Top             =   1320
         Width           =   1215
      End
      Begin VB.CommandButton btnremitospendientes 
         Caption         =   "Rtos. Pendientes"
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
         Left            =   -60120
         Picture         =   "Factura.frx":2C54
         TabIndex        =   82
         ToolTipText     =   "Quitar item seleccionado"
         Top             =   2040
         Visible         =   0   'False
         Width           =   1815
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
         Left            =   -60120
         Picture         =   "Factura.frx":32B2
         TabIndex        =   75
         ToolTipText     =   "Quitar item seleccionado"
         Top             =   1680
         Width           =   1335
      End
      Begin VB.CommandButton Command1 
         Caption         =   "Buscar"
         Height          =   315
         Left            =   -73320
         Picture         =   "Factura.frx":3910
         TabIndex        =   42
         ToolTipText     =   "Quitar item seleccionado"
         Top             =   5040
         Width           =   735
      End
      Begin VB.Frame Frame1 
         Height          =   975
         Left            =   12360
         TabIndex        =   63
         Top             =   1200
         Width           =   1815
         Begin VB.TextBox txtprovdeentrega 
            Height          =   315
            Left            =   1440
            TabIndex        =   79
            Top             =   480
            Width           =   3135
         End
         Begin VB.TextBox txtlocdeentrega 
            Height          =   315
            Left            =   6000
            TabIndex        =   66
            Top             =   120
            Width           =   3855
         End
         Begin VB.TextBox TextEntrega 
            Height          =   315
            Left            =   1440
            TabIndex        =   64
            Top             =   120
            Width           =   3135
         End
         Begin VB.Label Label34 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Prov. de Ent."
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
            Left            =   -120
            TabIndex        =   81
            Top             =   480
            Width           =   1500
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Loc."
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Left            =   5400
            TabIndex        =   80
            Top             =   120
            Width           =   450
         End
         Begin VB.Label lblnombrevendedor 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   6840
            TabIndex        =   78
            Top             =   480
            Width           =   3000
         End
         Begin VB.Label Label35 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Vendedor:"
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
            Left            =   4680
            TabIndex        =   77
            Top             =   480
            Width           =   1260
         End
         Begin VB.Label lblcodvendedor 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   6015
            TabIndex        =   76
            Top             =   480
            Width           =   840
         End
         Begin VB.Label Label15 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Lugar"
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
            Left            =   -120
            TabIndex        =   65
            Top             =   120
            Width           =   1500
         End
      End
      Begin VB.CommandButton btnquitaritem 
         Caption         =   "Quitar Item"
         Height          =   315
         Left            =   -66480
         Style           =   1  'Graphical
         TabIndex        =   46
         ToolTipText     =   "Quitar item seleccionado"
         Top             =   5040
         Width           =   975
      End
      Begin VB.CommandButton btnquitartodo 
         Caption         =   "Quita todos los item"
         Height          =   315
         Left            =   -68040
         Style           =   1  'Graphical
         TabIndex        =   45
         ToolTipText     =   "Quita todos los item cargados"
         Top             =   5040
         Width           =   1575
      End
      Begin VB.CommandButton btndescuentoaltotal 
         Caption         =   "Descuento al total"
         Height          =   315
         Left            =   -65520
         Style           =   1  'Graphical
         TabIndex        =   44
         ToolTipText     =   "Descuento al total "
         Top             =   5040
         Width           =   1575
      End
      Begin VB.TextBox txtbusquedaxcodigo 
         Height          =   315
         Left            =   -74880
         TabIndex        =   41
         Top             =   5040
         Width           =   1575
      End
      Begin VB.Frame Frame3 
         Height          =   1455
         Left            =   -74760
         TabIndex        =   29
         Top             =   600
         Width           =   10815
         Begin VB.ComboBox CmbTipoBus 
            Appearance      =   0  'Flat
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
            Left            =   840
            Style           =   2  'Dropdown List
            TabIndex        =   118
            Top             =   240
            Width           =   1455
         End
         Begin VB.TextBox txtbuscofechahasta 
            Height          =   315
            Left            =   3120
            TabIndex        =   116
            Top             =   600
            Width           =   1335
         End
         Begin VB.TextBox txtbusNroSuc 
            Height          =   315
            Left            =   4680
            MaxLength       =   8
            TabIndex        =   106
            Top             =   600
            Width           =   855
         End
         Begin VB.TextBox txtbuscofecha 
            Height          =   315
            Left            =   840
            TabIndex        =   35
            Top             =   600
            Width           =   1455
         End
         Begin VB.CommandButton btnBuscar 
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
            Height          =   825
            Left            =   9480
            Picture         =   "Factura.frx":3F6E
            Style           =   1  'Graphical
            TabIndex        =   34
            Top             =   360
            Width           =   1020
         End
         Begin VB.ComboBox cmbletra 
            Height          =   315
            Left            =   7080
            TabIndex        =   33
            Top             =   600
            Width           =   735
         End
         Begin VB.TextBox txtbusconrofact 
            Height          =   315
            Left            =   5520
            MaxLength       =   8
            TabIndex        =   32
            Top             =   600
            Width           =   1575
         End
         Begin VB.CommandButton btnaddcliente 
            Caption         =   "...."
            Height          =   315
            Left            =   7080
            TabIndex        =   31
            Top             =   960
            Width           =   375
         End
         Begin VB.CommandButton btnquitarnombre 
            Height          =   315
            Left            =   7440
            Picture         =   "Factura.frx":456B
            Style           =   1  'Graphical
            TabIndex        =   30
            Top             =   960
            Width           =   375
         End
         Begin VB.Label Label33 
            Caption         =   "Hasta:"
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
            Left            =   2400
            TabIndex        =   117
            Top             =   600
            Width           =   615
         End
         Begin VB.Label Label27 
            AutoSize        =   -1  'True
            Caption         =   "Cliente"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Left            =   120
            TabIndex        =   38
            Top             =   960
            Width           =   735
         End
         Begin VB.Label Label28 
            Caption         =   "Desde:"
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
            Left            =   120
            TabIndex        =   37
            Top             =   600
            Width           =   735
         End
         Begin VB.Label lblclientebusqueda 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   840
            TabIndex        =   36
            Top             =   960
            Width           =   6255
         End
      End
      Begin VB.Frame Framecliente 
         Height          =   2655
         Left            =   360
         TabIndex        =   9
         Top             =   1800
         Width           =   10455
         Begin VB.ComboBox ComboCondPago 
            Height          =   315
            Left            =   1440
            Style           =   2  'Dropdown List
            TabIndex        =   122
            Top             =   2040
            Width           =   3495
         End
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
            Left            =   2280
            Locked          =   -1  'True
            TabIndex        =   67
            Top             =   240
            Width           =   7095
         End
         Begin VB.CommandButton btnpresupuesto 
            Caption         =   "P"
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
            Left            =   9600
            TabIndex        =   28
            Top             =   240
            Width           =   255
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
            TabIndex        =   17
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
            TabIndex        =   16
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
            TabIndex        =   15
            Top             =   600
            Width           =   8415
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
            TabIndex        =   14
            Top             =   1320
            Width           =   3735
         End
         Begin VB.CommandButton Command2 
            Caption         =   "..."
            Height          =   315
            Left            =   9360
            TabIndex        =   13
            Top             =   240
            Width           =   255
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
            Left            =   7080
            MaxLength       =   13
            TabIndex        =   12
            Top             =   960
            Width           =   2775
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
            Left            =   1440
            TabIndex        =   11
            Top             =   1680
            Width           =   2775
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
            Left            =   7080
            TabIndex        =   10
            Text            =   "ComboIva"
            Top             =   1320
            Width           =   2775
         End
         Begin VB.Label Label14 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Cond. de pago:"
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
            Left            =   80
            TabIndex        =   123
            Top             =   2040
            Width           =   1320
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
            TabIndex        =   68
            Top             =   240
            Width           =   855
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Nombre:"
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
            Left            =   80
            TabIndex        =   25
            Top             =   240
            Width           =   1300
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Domicilio:"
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
            Left            =   80
            TabIndex        =   24
            Top             =   600
            Width           =   1300
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Localidad:"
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
            Left            =   80
            TabIndex        =   23
            Top             =   1350
            Width           =   1300
         End
         Begin VB.Label Label4 
            Caption         =   "C.P.:"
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
            Left            =   3720
            TabIndex        =   22
            Top             =   960
            Width           =   375
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Provincia:"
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
            Left            =   80
            TabIndex        =   21
            Top             =   1000
            Width           =   1300
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "IVA:"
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
            Left            =   6240
            TabIndex        =   20
            Top             =   1400
            Width           =   780
         End
         Begin VB.Label EtiTel 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Telefono:"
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
            Left            =   480
            TabIndex        =   19
            Top             =   1680
            Width           =   900
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "DNI/CUIL/CUIT:"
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
            Left            =   5520
            TabIndex        =   18
            Top             =   1000
            Width           =   1500
         End
      End
      Begin VB.Frame Frameencabezado 
         Height          =   1455
         Left            =   360
         TabIndex        =   2
         Top             =   360
         Width           =   10455
         Begin VB.ComboBox CmbNroSuc 
            Height          =   315
            Left            =   5760
            Style           =   2  'Dropdown List
            TabIndex        =   128
            Top             =   480
            Width           =   1215
         End
         Begin VB.CheckBox Chckproductos 
            Caption         =   "Productos"
            Height          =   255
            Left            =   900
            TabIndex        =   125
            Top             =   180
            Width           =   1335
         End
         Begin VB.CheckBox ChckServicios 
            Caption         =   "Servicios"
            Height          =   255
            Left            =   2300
            TabIndex        =   124
            Top             =   180
            Value           =   1  'Checked
            Width           =   1080
         End
         Begin VB.TextBox txtnrodeliquidacion 
            Alignment       =   1  'Right Justify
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
            Left            =   13320
            TabIndex        =   100
            Top             =   120
            Width           =   1935
         End
         Begin VB.TextBox txtnropedido 
            Alignment       =   1  'Right Justify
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
            Left            =   14160
            TabIndex        =   97
            Top             =   480
            Width           =   1335
         End
         Begin VB.TextBox txtsucuremi 
            Alignment       =   1  'Right Justify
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
            Left            =   13320
            TabIndex        =   84
            Top             =   840
            Visible         =   0   'False
            Width           =   375
         End
         Begin VB.TextBox txtsucufact 
            Alignment       =   1  'Right Justify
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
            Left            =   6960
            TabIndex        =   83
            Top             =   480
            Width           =   975
         End
         Begin VB.TextBox txtordendecompra 
            Alignment       =   1  'Right Justify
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
            Left            =   120
            TabIndex        =   69
            Top             =   1080
            Width           =   2415
         End
         Begin VB.TextBox TextLetra 
            Alignment       =   2  'Center
            Enabled         =   0   'False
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
            Left            =   4560
            TabIndex        =   62
            Text            =   "A"
            Top             =   120
            Width           =   615
         End
         Begin VB.ComboBox CmbTipo 
            Appearance      =   0  'Flat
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
            Left            =   120
            Style           =   2  'Dropdown List
            TabIndex        =   26
            Top             =   480
            Width           =   2415
         End
         Begin VB.TextBox TextFecha 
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
            Left            =   3480
            TabIndex        =   5
            Top             =   480
            Width           =   1695
         End
         Begin VB.TextBox txtnrofact 
            Alignment       =   1  'Right Justify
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
            Left            =   7920
            TabIndex        =   4
            Top             =   480
            Width           =   1935
         End
         Begin VB.TextBox txtnroremito 
            Alignment       =   1  'Right Justify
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
            Left            =   14640
            TabIndex        =   3
            Top             =   960
            Visible         =   0   'False
            Width           =   1575
         End
         Begin MSComCtl2.DTPicker DTPservdesde 
            Height          =   315
            Left            =   2640
            TabIndex        =   119
            Top             =   1080
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            _Version        =   393216
            Format          =   97517569
            CurrentDate     =   42184
         End
         Begin MSComCtl2.DTPicker DTPservHasta 
            Height          =   315
            Left            =   4320
            TabIndex        =   120
            Top             =   1080
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            _Version        =   393216
            Format          =   97517569
            CurrentDate     =   42184
         End
         Begin MSComCtl2.DTPicker DTPVtodepago 
            Height          =   315
            Left            =   6960
            TabIndex        =   126
            Top             =   1080
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            _Version        =   393216
            Format          =   97517569
            CurrentDate     =   42184
         End
         Begin VB.Label Label39 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Fecha de vencimiento"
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
            Left            =   6960
            TabIndex        =   127
            Top             =   840
            Width           =   2295
         End
         Begin VB.Label Label38 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Periodo facturado desde hasta"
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
            Left            =   2640
            TabIndex        =   121
            Top             =   840
            Width           =   3225
         End
         Begin VB.Label Label30 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Liquidación Nº:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Left            =   11280
            TabIndex        =   99
            Top             =   480
            Width           =   1590
         End
         Begin VB.Label Label25 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "N/Pedido:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Left            =   12780
            TabIndex        =   98
            Top             =   480
            Width           =   1200
         End
         Begin VB.Label lbletirp 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Nros. de Remitos"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Left            =   13800
            TabIndex        =   86
            Top             =   720
            Visible         =   0   'False
            Width           =   1815
         End
         Begin VB.Label lblremitospendientes 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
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
            TabIndex        =   85
            Top             =   120
            Visible         =   0   'False
            Width           =   375
         End
         Begin VB.Label Label32 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Orden de compra:"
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
            TabIndex        =   70
            Top             =   840
            Width           =   1890
         End
         Begin VB.Label Label31 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            Caption         =   "Tipo:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   300
            Left            =   120
            TabIndex        =   27
            Top             =   120
            Width           =   600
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
            Left            =   2640
            TabIndex        =   8
            Top             =   480
            Width           =   720
         End
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Factura Nro.:"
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
            Left            =   6960
            TabIndex        =   7
            Top             =   240
            Width           =   1350
         End
         Begin VB.Label Label23 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Remito Nro.:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Left            =   15000
            TabIndex        =   6
            Top             =   120
            Visible         =   0   'False
            Width           =   1305
         End
      End
      Begin MSFlexGridLib.MSFlexGrid grdbusqueda 
         Height          =   5295
         Left            =   -74760
         TabIndex        =   39
         Top             =   2040
         Width           =   10815
         _ExtentX        =   19076
         _ExtentY        =   9340
         _Version        =   393216
         BackColorBkg    =   16777215
      End
      Begin MSFlexGridLib.MSFlexGrid gridDetalle 
         Height          =   4215
         Left            =   -74880
         TabIndex        =   40
         Top             =   840
         Width           =   10935
         _ExtentX        =   19288
         _ExtentY        =   7435
         _Version        =   393216
         Rows            =   37
         Cols            =   25
         FixedCols       =   2
         RowHeightMin    =   315
         BackColorBkg    =   16777215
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
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo de Vta."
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
         Left            =   -60000
         TabIndex        =   114
         Top             =   3120
         Width           =   1065
      End
      Begin VB.Label lblcantDeudaendias 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -66600
         TabIndex        =   111
         Top             =   360
         Width           =   1335
      End
      Begin VB.Label lbldeudacte 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0.00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -68400
         TabIndex        =   110
         Top             =   360
         Width           =   1815
      End
      Begin VB.Label lblNombrefc 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -74880
         TabIndex        =   109
         Top             =   360
         Width           =   6495
      End
      Begin VB.Label Label29 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "No Gravado"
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
         Height          =   225
         Left            =   -67200
         TabIndex        =   102
         Top             =   5950
         Width           =   1200
      End
      Begin VB.Label lblNoGravado 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0.00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -65880
         TabIndex        =   101
         Top             =   5880
         Width           =   1935
      End
      Begin VB.Label Lblvalortasaiibb 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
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
         ForeColor       =   &H80000008&
         Height          =   225
         Left            =   -69600
         TabIndex        =   96
         Top             =   7050
         Width           =   375
      End
      Begin VB.Label Label18 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Nom. tarj. cred.:"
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
         Left            =   -60000
         TabIndex        =   94
         Top             =   4560
         Width           =   1395
      End
      Begin VB.Label Label19 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Nº tarj. cred.:"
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
         Left            =   -60000
         TabIndex        =   93
         Top             =   5400
         Width           =   1170
      End
      Begin VB.Label Label20 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cuotas:"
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
         Left            =   -60000
         TabIndex        =   92
         Top             =   6240
         Width           =   660
      End
      Begin VB.Label lblPERCP 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0.00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -69120
         TabIndex        =   74
         Top             =   6960
         Width           =   1935
      End
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Percepcion IIBB Pcia BS AS alicuota"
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
         Left            =   -72900
         TabIndex        =   73
         Top             =   7050
         Width           =   3165
      End
      Begin VB.Label Label13 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Descuento:"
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
         Left            =   -71200
         TabIndex        =   72
         Top             =   6300
         Width           =   2000
      End
      Begin VB.Label lblDescuento 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0.00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -69120
         TabIndex        =   71
         Top             =   6240
         Width           =   1935
      End
      Begin VB.Label Label21 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "IVA 21.0 %"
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
         Height          =   225
         Left            =   -67200
         TabIndex        =   56
         Top             =   6650
         Width           =   1200
      End
      Begin VB.Label Label22 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "IVA 10.5 %"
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
         Height          =   225
         Left            =   -67200
         TabIndex        =   55
         Top             =   6300
         Width           =   1200
      End
      Begin VB.Label Label24 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Sub Total:"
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
         Height          =   225
         Left            =   -71200
         TabIndex        =   54
         Top             =   5950
         Width           =   2000
      End
      Begin VB.Label Label26 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "TOTAL"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   225
         Left            =   -67200
         TabIndex        =   53
         Top             =   7020
         Width           =   1200
      End
      Begin VB.Label lblTotal 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0.00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -65880
         TabIndex        =   52
         Top             =   6960
         Width           =   1935
      End
      Begin VB.Label lblIva21 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0.00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -65880
         TabIndex        =   51
         Top             =   6600
         Width           =   1935
      End
      Begin VB.Label lblIva105 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0.00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -65880
         TabIndex        =   50
         Top             =   6240
         Width           =   1935
      End
      Begin VB.Label lblSubTotal1 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0.00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -69120
         TabIndex        =   49
         Top             =   5880
         Width           =   1935
      End
      Begin VB.Label lblSubtotal2 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0.00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -69120
         TabIndex        =   48
         Top             =   6600
         Width           =   1935
      End
      Begin VB.Label Label17 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Sub Total con Desc:"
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
         Height          =   225
         Left            =   -71200
         TabIndex        =   47
         Top             =   6650
         Width           =   2000
      End
   End
   Begin VB.Label lblcodigoautorizacion 
      BorderStyle     =   1  'Fixed Single
      Caption         =   "0"
      Height          =   255
      Left            =   2880
      TabIndex        =   112
      Top             =   9360
      Width           =   615
   End
   Begin VB.Label lblidbusctacte 
      Alignment       =   1  'Right Justify
      Caption         =   "0"
      Height          =   195
      Left            =   4680
      TabIndex        =   105
      Top             =   9360
      Width           =   1335
   End
   Begin VB.Label lblOrigen 
      Height          =   315
      Left            =   6480
      TabIndex        =   104
      Top             =   9480
      Width           =   2895
   End
   Begin VB.Label lblflato 
      BackStyle       =   0  'Transparent
      Height          =   495
      Left            =   120
      TabIndex        =   103
      Top             =   7800
      Width           =   975
   End
   Begin VB.Menu ctacte 
      Caption         =   "Acceso Directo Estado de Cuenta corriente"
   End
   Begin VB.Menu aproductos 
      Caption         =   "Acceso Directo Productos"
   End
End
Attribute VB_Name = "FormFac"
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
Dim Idremito As Long
Dim fccliente As Boolean
Dim persibesn As Boolean

Dim conn As New ADODB.Connection
Const fmtNro = "####,##0.00"
'Const fmtNro2 = "####,##0.00"
Dim nremitoss(20) As String
Dim pesodefecto As Double
Dim lFirstActivate As Boolean
Dim FEAutorizado As Boolean
Dim BIVA105 As Boolean
Dim Tot21flato1 As Double
Dim Tot105flato1 As Double
Dim ImpagoMASde3 As Boolean
Dim EsProformaSN As Boolean
Dim nroSucursalIVA As Integer

Private Sub aproductos_Click()
frmABMFICHADEPRODUCTOS.Show vbModal
End Sub

Private Sub btaningtasa_Click()
OPIMPRIMIR = ""
OPIMPRIMIR = "TASAFAC"

frmVALORMANUALPERCIIBB.lblxcliente = idclientefc
frmVALORMANUALPERCIIBB.Show vbModal
OPIMPRIMIR = ""
Call SumarTotales
End Sub

Private Sub btnaddcliente_Click()

OPIMPRIMIR = ""
OPIMPRIMIR = "BUSXFACTCLIENTESBUSQUEDA"
frmBUSCLIENTES.Show vbModal
OPIMPRIMIR = ""




End Sub

Private Sub btnAlta_Click()
Call LimpioPantalla
Call EnableEdit(True)
Call cargocombostodos

modif = False
cmbTipo.Text = "Factura"

Me.txtordendecompra.Text = 0
Me.txtordendecompra.Text = Format(txtordendecompra.Text, "00000000")
Me.txtnrodeliquidacion.Text = 0
Me.txtnrodeliquidacion.Text = Format(txtnrodeliquidacion.Text, "00000000")
Me.txtnropedido.Text = 0
Me.txtnropedido.Text = Format(txtnropedido.Text, "00000000")

'If lblflato.BorderStyle = 1 Then
'    txtsucufact.Text = 1
'    txtsucufact.Text = Format(txtsucufact.Text, "0000")
'Else
'    txtsucufact.Text = 4
'    txtsucufact.Text = Format(txtsucufact.Text, "0000")
'End If


Call CargarNroSUCXUsuarioPuesto

txtsucuremi.Text = 0
txtsucuremi.Text = Format(txtsucuremi.Text, "0000")
txtnroremito.Text = 0
txtnroremito.Text = Format(txtnroremito.Text, "00000000")

ComboCondVta.Text = "Cta.Cte."
ComboCondPago.Text = "CONTADO"

textfecha.Text = Date
ComboIva.Text = "0 - Consumidor Final"


Me.SSTab1.Tab = 0
Command2.SetFocus

End Sub

Private Sub btnanular_Click()

Dim sql As String

If idcomprobante > 0 Then
    If EsProformaSN = False Then
        If FEAutorizado = False And Me.lblflato.BorderStyle = 1 Then
            sql = " UPDATE Ctacte SET Ctacte.Total = 0, Ctacte.Neto = 0, Ctacte.IVA21 = 0, Ctacte.IVA105 = 0, Ctacte.Descuento = 0, Ctacte.NetoNoGrav = 0, Ctacte.TotSinRet = 0, Ctacte.ImpReci = 0, Ctacte.EFECTIVO = 0, Ctacte.CHEQUES = 0, Ctacte.Anulado = 1, Ctacte.Reteniva = 0, Ctacte.Retengan = 0, Ctacte.Retenibr = 0, Ctacte.Retensuss = 0, Ctacte.Neto2desc = 0, Ctacte.valorDesc = 0, Ctacte.TotalCdesCtacte = 0, Ctacte.ValorAsegurado = 0 " & _
                  " WHERE  Ctacte.id =  " & idcomprobante & "  AND Ctacte.Tipo = 1  "
            conn.Execute (sql)
            sql = "delete from stock where idcomprobante=" & idcomprobante
            conn.Execute (sql)
            sql = "delete from artxfact where idcompbte=" & idcomprobante
            conn.Execute (sql)
            sql = "delete from FactXRem where Idfac=" & idcomprobante
            conn.Execute sql
        End If
    Else
        
        sql = " UPDATE proforma  " & _
              " SET proforma.Total = 0, proforma.Neto = 0, proforma.IVA21 = 0, proforma.[IVA10,5] = 0, proforma.[Desc] = 0, " & _
              " proforma.NetoNoGrav = 0, proforma.TotSinRet = 0, proforma.ImpReci = 0, proforma.EFECTIVO = 0, proforma.CHEQUES = 0,  " & _
              " proforma.Anulado = True, proforma.Reteniva = 0, proforma.Retengan = 0, proforma.Retenibr = 0, proforma.Retensuss = 0, " & _
              " proforma.Neto2desc = 0, proforma.valorDesc = 0, proforma.TotalCdesCtacte = 0, proforma.ValorAsegurado = 0 " & _
              " WHERE (((proforma.id)=  " & idcomprobante & "  ) AND ((proforma.Tipo)=1)) "
            
            conn.Execute (sql)
            
            
            
            sql = "delete from ArtXProforma where idcompbte=" & idcomprobante
            conn.Execute (sql)
            
            
        
    
    
    End If
    MsgBox "El comprobante ha sido anulado exitosamente", vbInformation, "Aviso"
    Call LimpioPantalla
    Call EnableEdit(False)
End If



End Sub

Private Sub btnBuscar_Click()
    Call busfactu
End Sub

Private Sub btndescuentoaltotal_Click()
    OPIMPRIMIR = "DESFCTURAALTOTAL"
    Formdescuentototalfac.Show vbModal
End Sub

Private Sub BtnDeudaMostrar_Click()
    Call deudacantidaddedias(idclientefc)
End Sub

Private Sub btnEliminar_Click()
Dim sql As String
If idcomprobante > 0 Then
    If FEAutorizado = False Then
        'sql = " DELETE   * FROM CtaCte WHERE  CtaCte.ID = " & idcomprobante
        'conn.Execute (sql)
        'sql = "delete from stock where idcomprobante=" & idcomprobante
        'conn.Execute (sql)
        'sql = "delete from artxfact where idcompbte=" & idcomprobante
            'conn.Execute (sql)
            
            
            
            MsgBox "El comprobante ha sido eliminado exitosamente", vbInformation, "Aviso"
            Call LimpioPantalla
            Call EnableEdit(False)
        End If
    End If



End Sub

Private Sub btnGuardar_Click()
Dim i As Integer
Dim halt As Boolean
Dim i1 As Integer
Call Valido(halt)
lblcodigoautorizacion.Caption = "0"

If Me.cmbTipo.Text <> "Proforma" Then
    If ImpagoMASde3 Then
    
    MsgBox " A T E N C I O N. " & Chr(13) & _
           "  OPERACION NO PERMITIDA, EL CLIENTE TIENE 3 O MAS COMPROBANTES " & Chr(13) & _
           "  CON SALDOS IMPAGOS "
    With frmLogOn_Inicial
        .lblDestino.Caption = "FC"
        .Show vbModal
    End With
    
    If lblcodigoautorizacion.Caption <> "4007" Then
        Exit Sub
    End If
End If
End If

If halt = False Then
    
    If modif = True Then
        If Me.ComboCondVta.Text = "Cta.Cte." And codigo2 = 0 Then
            MsgBox "Operacion de cuenta corriente invalida ", vbCritical, "Atencion"
            Exit Sub
        End If
    Else
        'If Me.ComboCondVta.Text = "Cta.Cte." And fccliente = False Then
        If fccliente = False Then
            MsgBox "Operacion de cuenta corriente invalida ", vbCritical, "Atencion"
            Exit Sub
        End If
    End If
    
    
    
    If Importecero Then
        Exit Sub
    End If
    
    If modif = True Then
        Call ArchivarDatos_Edit
    Else
        Call ArchivarDatos
    End If
    
    
    If Me.lblflato.BorderStyle = 1 Then
        If MsgBox("¿Imprime........?", vbYesNo + vbInformation, "Atencion") = vbYes Then
            OPIMPRIMIR = ""
            If Me.ChckHojacompleta.Value = 1 Then
                Call IMPFACTPQSC2PRESUENUNAHOJA
                Call IMPFACTPQSC2PRESUENUNAHOJA
            Else
                Call IMPFACTPQSC2PRESU
            End If
        End If
    Else
            
        If Me.cmbTipo.Text = "Proforma" Then
            If MsgBox("¿Imprime........?", vbYesNo + vbInformation, "Atencion") = vbYes Then
                Call generaPDFfactura(idcomprobante, False, True)
            End If
        
        End If
        
        
        
    End If
    
    
    
    Call LimpioPantalla
    Call InitGrid
    fccliente = False
    Call EnableEdit(False)
    
    Me.SSTab1.Tab = 0
    btnAlta.SetFocus
Else
    Exit Sub
End If

End Sub

Private Sub btnModificacion_Click()

If idcomprobante > 0 Then
    If FEAutorizado = False Then
        Call EnableEdit(True)
        'EditarLinea True
        modif = True
    End If
End If

End Sub

Private Sub Btnotrosdatos_Click()


FormOTROSDATOSFACTREMITO.Show vbModal



End Sub

Private Sub btnquit_Click()
If lInEdit Then
    Call LimpioPantalla
    Call InitGrid
    Call EnableEdit(False)
    
    OPIMPRIMIR = ""
    Unload frmBUSPRODUCTOS
    Unload frmTRANSPORTEPORFACTURA
    Unload FormOTROSDATOSFACTREMITO
    Unload Formdescuentototalfac
    
    
    fccliente = False
    SSTab1.Tab = 0
    
    btnAlta.SetFocus


    
Else
    OPIMPRIMIR = ""
    Unload frmBUSPRODUCTOS
    Unload frmTRANSPORTEPORFACTURA
    Unload FormOTROSDATOSFACTREMITO
    Unload Formdescuentototalfac
    Unload Me
End If





End Sub

Private Sub btnquitaritem_Click()

Dim strMsg As String
Dim nDesp As Long
Dim nDesp2 As Long

If gridDetalle.RowSel = 0 Then Exit Sub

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
'modif = True
'EditarLinea True
Call SumarTotales
'txtCodigo.SetFocus
Call numerargrid
Call remitosdefac

End Sub

Private Sub btnquitarnombre_Click()

txtbuscofecha.Text = ""
txtbusconrofact.Text = ""
cmbLetra.Text = ""
lblclientebusqueda.Caption = ""
Call busfactu


End Sub

Private Sub btnquitartodo_Click()




    Dim strMsg As String
    strMsg = "¿Está seguro que desea anular todos lo datos" & Chr(13) & " cargados en el comprobante?"
    If MsgBox(strMsg, vbYesNo + vbQuestion, "Atención") = vbYes Then
        Call ClearGrid
        Call SumarTotales
        Call remitosdefac
    
    End If







End Sub

Private Sub btnreimprimir_Click()

Dim i As Integer
Dim i1 As Integer

If btnAlta.Enabled = True And Len(Trim$(txtnrofact.Text)) > 0 Then
    OPIMPRIMIR = ""
    
    'OPIMPRIMIR = "FACT"
    'frmOpImprecionfact.Show vbModal
    
    If OPIMPRIMIR = "Factura/Remito" Then
        'If lblflato.BorderStyle = 0 Then
        '    For i1 = 1 To CANTIMPRIMIR
        '        Call IMPFACTPQSC1
        '    Next i1
        '    For i1 = 1 To CANTIMPRIMIR
        '        Call IMPREMITOPQSC1
        '    Next i1
        'Else
        '    For i1 = 1 To CANTIMPRIMIR
        '        Call IMPFACTPQSC2PRESU
        '    Next i1
        'End If
    ElseIf OPIMPRIMIR = "Factura" Then
        'If lblflato.BorderStyle = 0 Then
        '    For i1 = 1 To CANTIMPRIMIR
        '        Call IMPFACTPQSC1
        '    Next i1
        'Else
            
        '    For i1 = 1 To CANTIMPRIMIR
        '        Call IMPFACTPQSC2PRESU
        '    Next i1
        'End If
    ElseIf OPIMPRIMIR = "Remito" Then
        'If lblflato.BorderStyle = 0 Then
        '    For i1 = 1 To CANTIMPRIMIR
        '        Call IMPREMITOPQSC1
        '    Next i1
        'Else
        '    For i1 = 1 To CANTIMPRIMIR
        '        Call IMPFACTPQSC2PRESU
        '    Next i1
        'End If
    End If
    
    If lblflato.BorderStyle = 0 Then
        'Call ImprimirFactLPT1caperco
        If EsProformaSN = True Then
            Call generaPDFfactura(idcomprobante, False, True)
        End If
    
    Else
        If Me.ChckHojacompleta.Value = 1 Then
            Call IMPFACTPQSC2PRESUENUNAHOJA
        Else
            Call IMPFACTPQSC2PRESU
        End If
    
    End If

End If

End Sub

Private Sub btnremitospendientes_Click()

'Atencion si el cliente es inscripto
'al unitario te tengo q dividir por el 1.21 ok


'sSql4 = "SELECT Distinct(rubro) , rubronombre FROM Articulos ORDER BY   rubronombre"


FormREMITOSXCLIENTES.Show vbModal



End Sub

Private Sub BtnSiguiente_Click()





Me.SSTab1.Tab = 1
lblNombrefc.Caption = lblcodcliente.Caption & " - " & txtnombredecliente.Text
'Call deudacantidaddedias(idclientefc)

txtbusquedaxcodigo.SetFocus






End Sub


Private Sub CmbNroSuc_Click()
    
    If CmbNroSuc.ListIndex = 0 And idcomprobante = 0 Then
        Me.txtsucufact.Text = ""
        Me.txtnrofact.Text = ""
        Exit Sub
    End If
    
    If CmbNroSuc.ListIndex = 0 Then
        nroSucursalIVA = 0
    Else
        nroSucursalIVA = CInt(CmbNroSuc.Text)
    End If
    Call aplicaNroseguniva(Left$(ComboIva.Text, 1), nroSucursalIVA, lblflato.BorderStyle)
    'Call aplicaNroseguniva(Left$(ComboIva.Text, 1), CInt(CmbNroSuc.Text), lblflato.BorderStyle)

End Sub

Private Sub cmbtipo_Click()

'cmbTipo.AddItem "Ticket"

If lInEdit = True Then
    'CmbTipo.AddItem "Factura"
    If cmbTipo.Text = "Factura/Remito" Then
        Call Nroremitoenfac
        
        Label23.Visible = True
        txtsucuremi.Visible = True
        txtnroremito.Visible = True
        
        Me.lbletirp.Visible = False
        Me.lblremitospendientes.Visible = False
        Me.btnremitospendientes.Visible = False
        fccliente = False
        
        Command2.Enabled = True
    
    ElseIf cmbTipo.Text = "Factura" Or cmbTipo.Text = "Proforma" Then
        
        Label23.Visible = True
        txtnroremito.Visible = True
        txtsucuremi.Visible = True
        
        lbletirp.Visible = False
        lblremitospendientes.Visible = False
        btnremitospendientes.Visible = False
        'Framecondicionvta.Visible = True
        
        fccliente = False
        
        Command2.Enabled = True


    ElseIf cmbTipo.Text = "Ticket" Then
        Label23.Visible = False
        txtnroremito.Visible = False
        txtsucuremi.Visible = False
        Me.lbletirp.Visible = False
        Me.lblremitospendientes.Visible = False
        Me.btnremitospendientes.Visible = False
        lblcodcliente.Caption = "0"
        txtnombredecliente.Text = "Cierre Z"
        txtnombredecliente.Locked = True
        fccliente = True
        
        ComboIva.Text = "0 - Consumidor Final"
        Command2.Enabled = False
                
                
        Lblvalortasaiibb.Caption = 0
        
        TextCuit.Text = ""
        Texttelefono.Text = ""
        txtdomicilio.Text = ""
        TextProvin.Text = ""
        Textlocalidad.Text = ""
        TextCodigoPos.Text = ""
        txtlocdeentrega.Text = ""
        TextEntrega.Text = ""
        idclientefc = 0
        lblnombrevendedor.Caption = ""
        lblcodvendedor.Caption = ""
        txtprovdeentrega.Text = ""
        frmTRANSPORTEPORFACTURA.Lblcodtransporte.Caption = ""
        frmTRANSPORTEPORFACTURA.lblnombtransporte.Caption = ""
        
        'Call aplicaNroseguniva
    
    End If
    
    'Call aplicaNroseguniva

End If

If EsProformaSN = True And cmbTipo.Text = "Factura" Then
    fccliente = True
    modif = False
End If

End Sub


Private Sub Combofamilia_KeyPress(KeyAscii As Integer)

Dim f As String
f = UCase(Chr(KeyAscii))
KeyAscii = Asc(f)

If KeyAscii = 13 Then    'vbKeyReturn Then
    KeyAscii = 0
    With frmBUSPRODUCTOS
        .lblDestino.Caption = "FACTURABUSQ"
        .lblidcliente.Caption = idclientefc
        .lblflato.BorderStyle = lblflato.BorderStyle
        OPIMPRIMIR = "FACTURABUSQ"
        Aux1 = 0
        .LblBusrubro.Caption = Me.Combofamilia.Text
        .Show vbModal

    End With
    OPIMPRIMIR = ""
End If

End Sub

Private Sub ComboIva_Change()
    'Call aplicaNroseguniva
    
    If CmbNroSuc.ListIndex < 1 Then Exit Sub
    Call aplicaNroseguniva(Left$(ComboIva.Text, 1), CInt(CmbNroSuc.Text), lblflato.BorderStyle)
    
    
End Sub

Private Sub ComboIva_Click()
    If CmbNroSuc.ListIndex = 0 Then Exit Sub
    Call aplicaNroseguniva(Left$(ComboIva.Text, 1), CInt(CmbNroSuc.Text), lblflato.BorderStyle)
End Sub

Private Sub ComboIva_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub


Private Sub Command1_Click()


'With frmDETALLEDEITEMFACTCAPERCO
 '       .lblDestino.Caption = "FACTURABUSQ"
 '       .lblflato.BorderStyle = Me.lblflato.BorderStyle
 '       OPIMPRIMIR = "FACTURABUSQ"
 '       Call .mostrardatos(txtbusquedaxcodigo.Text, idclientefc)
 '       .Show vbModal
 '   End With


'With frmBUSPRODUCTOSparafacturar
    
    



With frmBUSPRODUCTOS
    
    .lblDestino.Caption = "FACTURABUSQ"
    .lblidcliente.Caption = idclientefc
    .lblflato.BorderStyle = lblflato.BorderStyle
    OPIMPRIMIR = "FACTURABUSQ"
    Aux1 = 0
    
    If txtbusquedaxcodigo.Text <> "00000000000" Then
        .txtBusCodigo.Text = txtbusquedaxcodigo.Text
    End If
    
    
    .Show vbModal

End With

OPIMPRIMIR = ""

End Sub

Private Sub Command2_Click()
    OPIMPRIMIR = "FACTURABUSQ"
    frmBUSCLIENTES.Show vbModal
    OPIMPRIMIR = ""
    Call InitGrid
    Call SumarTotales
    Me.BtnSiguiente.SetFocus
End Sub
Private Sub Command3_Click()
    frmTRANSPORTEPORFACTURA.Show vbModal
End Sub

Private Sub ctacte_Click()
    FormCTACTECLIENTESProgpeg.Show vbModal
End Sub


Private Sub Form_Activate()
    If lFirstActivate Then
        lFirstActivate = False
        Call LimpioPantalla
        Call EnableEdit(False)

        Call cargocombostodos
        Call CargocombosBusqueda
        Call InitGrid
        Call SeteoGridBusqueda
        fccliente = False

        cmbLetra.AddItem "A"
        cmbLetra.AddItem "B"
        idclientefc = 0
        If lblOrigen.Caption = "cta_cte" Then
            Call VolcarDatosAPantalla(lblidbusctacte.Caption)
            Me.SSTab1.Tab = 1
        Else
            Me.SSTab1.Tab = 0
        End If
    End If

End Sub



Private Sub Form_Load()

Call CenterWin(Me)
If lblflato.BorderStyle = 0 Then
    Me.BackColor = &H8000000F
    conn.ConnectionString = Connect
Else
    Me.BackColor = &H80&
    conn.ConnectionString = ConnectPRUEBA
End If
conn.Open
lFirstActivate = True
Call fccargotipos

    Call PieDeFormulario(Me)
End Sub


Private Sub Form_Unload(Cancel As Integer)
    On Error Resume Next
    conn.Close

End Sub



Private Sub grdbusqueda_DblClick()

If grdbusqueda.Rows > 0 Then
    
    Call LimpioPantalla
    Call cargocombostodos
    EsProformaSN = False
    
    If grdbusqueda.TextMatrix(grdbusqueda.RowSel, 6) = "74" Then
        EsProformaSN = True
    End If
    
    Call VolcarDatosAPantalla(grdbusqueda.TextMatrix(grdbusqueda.RowSel, 0))
    Call EnableEdit(False)

End If


End Sub

Private Sub gridDetalle_DblClick()
    
'If Not gridDetalle.TextMatrix(gridDetalle.RowSel, 1) = "" Then
If lInEdit Then
    
    Aux1 = Me.gridDetalle.RowSel
    'frmDETALLEDEITEMPORCOMPROBANTE.Show vbModal
    With frmDETALLEDEITEMFACTCAPERCO
        OPIMPRIMIR = "FACTURABUSQ"
        .lblDestino.Caption = "FACTURABUSQ"
        .lblflato.BorderStyle = Me.lblflato.BorderStyle
        .Show vbModal
    End With
    OPIMPRIMIR = ""
    'frmcargamanualarticulos.Show vbModal
'End If

End If


End Sub

Private Sub lblflato_Click()
    If lblflato.BorderStyle = 1 Then
        lblflato.BorderStyle = 0
        BackColor = &H8000000F
    Else
        lblflato.BorderStyle = 1
        BackColor = &H80&
    End If
End Sub

Private Sub SSTab1_Click(PreviousTab As Integer)
    If Me.SSTab1.Tab = 1 Then
        lblNombrefc.Caption = lblcodcliente.Caption & " - " & txtnombredecliente.Text
        'Call deudacantidaddedias(idclientefc)
        'txtbusquedaxcodigo.SetFocus
    End If
End Sub

Private Sub TextCuit_LostFocus()

    Dim Número As String

    If TextCuit.Text <> "" Then

'        Número = TextCuit.Text

'        If valNúmero(Número) = False Then
'            Beep
'            MsgBox "Número NO VALIDO"
 '       End If
    End If

End Sub

Private Sub textFecha_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        textfecha.Text = Format(Date, "dd/mm/yyyy")
        textfecha.SelStart = Len(Me.textfecha.Text)
    Else
     KeyAscii = fmtFecha(textfecha, KeyAscii)
    End If
End Sub

Private Sub textFecha_LostFocus()

Dim a, B, c, d, e, f, Aux1, Aux2 As String
Dim fecha As String

    If textfecha.Text <> "" Then
        fecha = textfecha.Text
        textfecha.Text = valFecha(fecha)
    End If

    If Len(textfecha.Text) = 4 Or Len(textfecha.Text) = 5 Then
        Beep
        MsgBox "Debe ingresar la fecha con el formato ddmmaa", 4144, "Error"
        textfecha.SetFocus
        SendKeys "{HOME}" & "+" & "{END}"
    ElseIf Len(textfecha.Text) = 6 Then
        a = Left(textfecha.Text, 2)
        B = Right(Left(textfecha.Text, 4), 2)
        c = Right(textfecha.Text, 2)
        d = Right(a, 1)
        e = Right(B, 1)
        If d = "/" And e = "/" Or d = "-" And e = "-" Then
            textfecha.Text = Format(textfecha.Text, "dd/mm/yy")
        ElseIf d = "/" And e <> "/" Then
            Aux1 = Left(textfecha.Text, 4)
            Aux2 = Right(textfecha.Text, 2)
            textfecha.Text = Format(Aux1 & "/" & Aux2, "dd/mm/yy")
        ElseIf d = "-" And e <> "-" Then
            Aux1 = Left(textfecha.Text, 4)
            Aux2 = Right(textfecha.Text, 2)
            textfecha.Text = Format(Aux1 & "-" & Aux2, "dd/mm/yy")
        ElseIf d <> "/" And e = "/" Or d <> "-" And e = "-" Then
            Beep
            MsgBox "Debe ingresar la fecha correctamente", 4144, "Error"
            textfecha.SetFocus
            SendKeys "{HOME}" & "+" & "{END}"
        Else
            textfecha.Text = a & "/" & B & "/" & c
        End If
    ElseIf Len(textfecha.Text) = 7 Then
        a = Left(textfecha.Text, 2)
        B = Left(textfecha.Text, 3)
        c = Right(textfecha.Text, 3)
        d = Right(a, 1)
        e = Right(B, 1)
        f = Left(c, 1)
        If (d = "/" And f = "/") Or (e = "/" And f = "/") Or (d = "-" And f = "-") Or (e = "-" And f = "-") Then
            textfecha.Text = Format(textfecha.Text, "dd/mm/yy")
        ElseIf (e = "/" And f <> "/") Then
            Aux1 = Left(textfecha.Text, 5)
            Aux2 = Right(textfecha.Text, 2)
            textfecha.Text = Format(Aux1 & "/" & Aux2, "dd/mm/yy")
        ElseIf (e <> "/" And f = "/") Then
            Aux1 = Left(textfecha.Text, 2)
            Aux2 = Right(textfecha.Text, 5)
            textfecha.Text = Format(Aux1 & "/" & Aux2, "dd/mm/yy")
        ElseIf (e = "-" And f <> "-") Then
            Aux1 = Left(textfecha.Text, 5)
            Aux2 = Right(textfecha.Text, 2)
            textfecha.Text = Format(Aux1 & "-" & Aux2, "dd/mm/yy")
        ElseIf (e <> "-" And f = "-") Then
            Aux1 = Left(textfecha.Text, 2)
            Aux2 = Right(textfecha.Text, 5)
            textfecha.Text = Format(Aux1 & "-" & Aux2, "dd/mm/yy")
        End If
    ElseIf Len(textfecha.Text) = 8 Then
        textfecha.Text = Format(textfecha.Text, "dd/mm/yy")
    End If

    If textfecha.Text <> "" And Not IsDate(textfecha.Text) Then
        Beep
        MsgBox "La fecha ingresada es incorrecta", 4144, "Error"
        textfecha.SetFocus
        SendKeys "{HOME}" & "+" & "{END}"
    End If

End Sub

Private Sub TextLetra_Change()
    TextLetra.Text = UCase(TextLetra.Text)
End Sub

Public Function cargadatos(nrocliente As Long)
    
    Dim sql As String
    Dim rs As New ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    'rs.Open sql, Conn, adLockOptimistic
    'rs.Close
    
    sql = " SELECT  *  From Clientes WHERE  Clientes.id = " & nrocliente & "  AND  Clientes.Activo = 1  "
    rs.Open sql, conn, adLockOptimistic
    
    If (rs.BOF And rs.EOF) = False Then
        fccliente = True
    
        TextLetra.Text = ""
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
        Lblvalortasaiibb.Caption = 0
        frmTRANSPORTEPORFACTURA.Lblcodtransporte.Caption = ""
        frmTRANSPORTEPORFACTURA.lblnombtransporte.Caption = ""
        idclientefc = rs.Fields("Id").Value
        lblcodcliente.Caption = rs.Fields("CodCli").Value
        
        If Not ISNULL(rs.Fields("Razonsoc").Value) Then
            Me.txtnombredecliente.Text = rs.Fields("Razonsoc").Value
        End If
        
        'If Not IsNull(rs.Fields("DomCom").Value) Then
        '    Me.txtdomicilio.Text = rs.Fields("DomCom").Value
        'End If
        
        If Not ISNULL(rs.Fields("DomFiscal").Value) Then
            Me.txtdomicilio.Text = rs.Fields("DomFiscal").Value
        End If
        
        If Not ISNULL(rs.Fields("Localidad")) Then
             Textlocalidad.Text = rs.Fields("Localidad")
        End If
        
        If Not ISNULL(rs.Fields("CodigoPos")) Then
            TextCodigoPos.Text = rs.Fields("CodigoPos")
        End If
        
        If Not ISNULL(rs.Fields("prov")) Then
            TextProvin.Text = Provcliente(idclientefc)
        End If
        
        
        If Not ISNULL(rs.Fields("ENT_PROV")) Then
            Me.txtprovdeentrega.Text = ProvclienteDEENTREGA(idclientefc)
        End If

        
        
        
        If Not ISNULL(rs.Fields("CUIT")) Then
            TextCuit.Text = rs.Fields("CUIT")
        End If
        
        'If Not IsNull(rs.Fields("horario")) Then
        '    TextHorario.Text = rs.Fields("Horario")
        'End If
        
        If Not ISNULL(rs.Fields("te")) Then
            Texttelefono.Text = rs.Fields("te").Value
        End If
        
        If Not ISNULL(rs.Fields("LUGARENTREGA")) Then
            TextEntrega.Text = rs.Fields("LUGARENTREGA").Value
        End If
        
        If Not ISNULL(rs.Fields("ENT_LOCA")) Then
            txtlocdeentrega.Text = rs.Fields("ENT_LOCA").Value
        End If

        
        
        If lblflato.BorderStyle = 0 Then
            Dim rs2 As New ADODB.Recordset
            Set rs2 = New ADODB.Recordset
            sql = " SELECT Auxiliar.Tabla, Auxiliar.NroCod From Auxiliar WHERE (((Auxiliar.Tabla)='PercibeIIBB')) "
            
            rs2.Open sql, conn, adLockOptimistic
            If (rs2.BOF And rs2.EOF) = False Then
                If rs2.Fields!NroCod = 1 Then
                    If Not ISNULL(rs.Fields("TASAPERCEPCION")) Then
                        Me.Lblvalortasaiibb.Caption = rs.Fields("TASAPERCEPCION").Value
                        btaningtasa.Visible = True
                        persibesn = True
                    End If
                Else
                    Me.Lblvalortasaiibb.Caption = 0
                    btaningtasa.Visible = False
                    persibesn = False
                End If
            End If
            rs2.Close
        Else
            Me.Lblvalortasaiibb.Caption = 0
            btaningtasa.Visible = False
            persibesn = False
        End If
        
        Call SelectComboPago(Val(GetLeftCode(rs.Fields!CondVenta)))
        
        If Not ISNULL(rs.Fields("IVA")) Then
            ComboIva.Text = rs.Fields("IVA").Value
        Else
            Msg = "Atención!!!" & Chr(13) & Chr(10)
            Msg = Msg & "El cliente que acaba de seleccionar no tiene cargada la condición de I.V.A."
            Msg = Msg & Chr(13) & Chr(10) & "Debe actualizar la base de Clientes "
            Msg = Msg & "o bien ingresarla manualmente cada vez que emita un comprobante del mismo."
            Beep
            MsgBox Msg, 4144, "Error"
        End If
        
        If CmbNroSuc.ListIndex = 0 Then
            nroSucursalIVA = 0
        Else
            nroSucursalIVA = CInt(CmbNroSuc.Text)
        End If
        Call aplicaNroseguniva(Left$(ComboIva.Text, 1), nroSucursalIVA, lblflato.BorderStyle)

        If Not ISNULL(rs.Fields!Vendedor) Then
            Call cargovendedor(rs.Fields!Vendedor)
        End If
        
        Call cargotransporte
    
    End If
    rs.Close
    
    If modif = False Then
        'Call masde3impagas(idclientefc)
    End If
        
        
    'sMsg = sMsg & Chr(13) & rs.Fields!Descripcion & " " & rs.Fields!Codigoart
        
        
    If ImpagoMASde3 Then
        MsgBox "A T E N C I O N. " & Chr(13) & _
        " OPERACION NO PERMITIDA, EL CLIENTE TIENE 3 O MAS COMPROBANTES " & Chr(13) & _
        " CON SALDOS IMPAGOS "
    End If
        


End Function






Private Sub LimpioPantalla()


textfecha.Text = ""
TextLetra.Text = ""
txtnrofact.Text = ""
txtnroremito.Text = ""
txtordendecompra.Text = ""
txtnrodeliquidacion.Text = ""
txtnropedido.Text = ""
txtsucufact.Text = ""
txtsucuremi.Text = ""
lblremitospendientes.Caption = ""

lblNombrefc.Caption = ""
lbldeudacte.Caption = ""
lblcantDeudaendias.Caption = ""

EsProformaSN = False

lblNombrefc.BackColor = &HFFFFFF
lbldeudacte.BackColor = &HFFFFFF
lblcantDeudaendias.BackColor = &HFFFFFF
lblcodcliente.Caption = ""
TextCuit.Text = ""
Texttelefono.Text = ""
txtdomicilio.Text = ""
Lblvalortasaiibb.Caption = 0
TextProvin.Text = ""
Textlocalidad.Text = ""
TextCodigoPos.Text = ""
txtbusquedaxcodigo.Text = "00000000000"
TextEntrega.Text = ""
FormOTROSDATOSFACTREMITO.TextBultos.Text = "0"
FormOTROSDATOSFACTREMITO.txtkilos.Text = "0"
FormOTROSDATOSFACTREMITO.txtvalorseguro.Text = "0"
FormOTROSDATOSFACTREMITO.txtobservaciones.Text = ""
FormOTROSDATOSFACTREMITO.txtobservaciones2.Text = ""
FormOTROSDATOSFACTREMITO.txtobservaciones3.Text = ""

TextNroTarj.Text = ""
lblnombrevendedor.Caption = ""
lblcodvendedor.Caption = ""

frmTRANSPORTEPORFACTURA.Lblcodtransporte.Caption = ""
frmTRANSPORTEPORFACTURA.lblnombtransporte.Caption = ""
txtprovdeentrega.Text = ""
txtlocdeentrega.Text = ""
txtnombredecliente.Text = ""

Formdescuentototalfac.txtcantidad.Text = "0.00"

ComboIva.Clear
ComboCondVta.Clear
ComboNomTarj.Clear
ComboCuotas.Clear
ComboCondPago.Clear
cmbTipo.Clear
Combofamilia.Text = ""

CmbNroSuc.Clear
CmbNroSuc.AddItem "(Otro)"
CmbNroSuc.ItemData(CmbNroSuc.NewIndex) = 0


Label13.Visible = True
lblDescuento.Visible = True
Me.btndescuentoaltotal.Visible = True
Me.lblSubtotal2.Visible = True
Label17.Visible = True

lblSubTotal1.Caption = "0.00"
Me.lblPERCP.Caption = "0.00"
lbliva105.Caption = "0.00"
lbliva21.Caption = "0.00"
lblSubtotal2.Caption = "0.00"
lblDescuento.Caption = "0.00"
lbltotal.Caption = "0.00"

idclientefc = 0
idcomprobante = 0

Dim ultimodia As Integer
ultimodia = Day(DateSerial(Year(Date), Month(Date) + 1, 0))
Me.DTPservdesde.Value = "01/" & Format(Month(Date), "00") & "/" & Year(Date)
Me.DTPservHasta.Value = ultimodia & "/" & Format(Month(Date), "00") & "/" & Year(Date)
Me.DTPVtodepago.Value = ultimodia & "/" & Format(Month(Date), "00") & "/" & Year(Date)

Chckproductos.Value = 0
ChckServicios.Value = 1

ImpagoMASde3 = False

'lblidbusctacte.Caption = 0
'lblOrigen.Caption = ""

Tot21flato1 = 0
Tot105flato1 = 0

Call ClearGrid

Dim mes10 As Date
Dim mes11 As Integer

txtbuscofecha.Text = "01" & "/" & Format(Month(Date), "00") & "/" & Year(Date)
mes11 = Month(Date)
mes11 = mes11 + 1


If mes11 = 13 Then
    txtbuscofechahasta.Text = "31/01/" & Year(Date) + 1
Else
    mes10 = "01" & "/" & Format(mes11, "00") & "/" & Year(Date)
    mes11 = DateDiff("d", Date, mes10) - 1
    txtbuscofechahasta.Text = Date + mes11
End If
End Sub











Private Sub EnableEdit(lEdit As Boolean)
    lInEdit = lEdit
    Frame1.Enabled = lEdit
    Frameencabezado.Enabled = lEdit
    Framecliente.Enabled = lEdit
    txtbusquedaxcodigo.Enabled = lEdit
    TextEntrega.Enabled = lEdit
    BtnSiguiente.Enabled = lEdit
    btndescuentoaltotal.Enabled = lEdit
    Me.btnquitaritem.Enabled = lEdit
    Me.btnquitartodo.Enabled = lEdit
    Me.Btnotrosdatos.Enabled = lEdit
    btaningtasa.Enabled = lEdit
    Command1.Enabled = lEdit
    Command3.Enabled = lEdit
    
    Combofamilia.Enabled = lEdit
    ComboCondVta.Enabled = lEdit
    
    btnremitospendientes.Enabled = lEdit
    If idcomprobante > 0 Then
        btnModificacion.Enabled = Not lEdit
        btnanular.Enabled = Not lEdit
        btnEliminar.Enabled = Not lEdit
        btnreimprimir.Enabled = Not lEdit
        SSTab1.TabEnabled(1) = True
    Else
        SSTab1.TabEnabled(1) = lEdit
        btnModificacion.Enabled = False
        btnanular.Enabled = False
        btnEliminar.Enabled = False
        btnreimprimir.Enabled = False
    End If
    Me.lblflato.Enabled = Not lEdit
    btnAlta.Enabled = Not lEdit
    btnGuardar.Enabled = lEdit
    btnquit.Caption = IIf(lEdit, "Cancelar", "Salir")
    SSTab1.TabVisible(2) = Not lEdit
    If lEdit = True Then
        'ComboCli.SetFocus
    End If
End Sub









Private Function cargocombostodos()


Dim i As Integer



    
    '******************
    'Llenado de combos.
    '******************

    '---------------------
    'Condiciones de I.V.A.
    '---------------------


If lblflato.BorderStyle = 0 Then
    cmbTipo.Clear
    cmbTipo.AddItem "Factura"
    cmbTipo.AddItem "Proforma"
    'CmbTipo.AddItem "Factura/Remito"
    'CmbTipo.AddItem "Ticket"
Else
    cmbTipo.Clear
    cmbTipo.AddItem "Factura"
    'CmbTipo.AddItem "Factura/Remito"


End If
    
    
    ComboIva.Clear
    ComboIva.AddItem "0 - Consumidor Final"
    ComboIva.AddItem "1 - Inscripto"
    ComboIva.AddItem "2 - No Inscripto"
    ComboIva.AddItem "3 - Exento"
    ComboIva.AddItem "4 - Resp. Monotributo"

    '---------------------
    'Condiciones de venta.
    '---------------------

    ComboCondVta.Clear
    ComboCondVta.AddItem "Efectivo"
    ComboCondVta.AddItem "Cta.Cte."
    
    
    
    CombConddepago1
    
    
    
    'ComboCondVta.AddItem "Tarj. de crédito"

    '-------------------
    'Tarjeta de crédito.
    '-------------------

    ComboNomTarj.Clear

    ComboNomTarj.AddItem "VISA"
    ComboNomTarj.AddItem "MASTER CARD"
    ComboNomTarj.AddItem "CARTA FRANCA"
    ComboNomTarj.AddItem "AMERICAN EXPRESS"

    ComboCuotas.Clear

    For i = 3 To 24 Step 3
        ComboCuotas.AddItem Str(i)
    Next i

    
    





End Function




















Private Sub InitGrid()
    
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
        .ColWidth(2) = 1300
        .ColWidth(3) = 4500
        .ColWidth(4) = 0
        .ColWidth(5) = 600
        .ColWidth(6) = 0
        
        .ColWidth(7) = 1000
        .ColWidth(8) = 900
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



Private Function CombConddepago1()

Dim sql As String
Dim a As String
Dim B As String
'Dim rs As dao.Recordset
'Set rs = Db.OpenRecordset("CondPago", dbOpenSnapshot)

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset


ComboCondPago.Enabled = True
ComboCondPago.Clear
ComboCondPago.AddItem "CONTADO"
ComboCondPago.ItemData(ComboCondPago.NewIndex) = 0


sql = " SELECT Codigo, Descripcion FROM CondPago "
rs.Open sql, conn, adLockOptimistic
If (rs.BOF And rs.EOF) = False Then
    rs.MoveFirst
    Do While Not rs.EOF
        ComboCondPago.AddItem IIf(ISNULL(rs!descripcion), "", rs!descripcion)
        ComboCondPago.ItemData(ComboCondPago.NewIndex) = rs!codigo
        rs.MoveNext
    Loop
End If
rs.Close
Set rs = Nothing
If ComboCondPago.ListCount > 0 Then
    ComboCondPago.ListIndex = 0
End If



End Function




Private Sub SelectComboPago(vId As Variant)

Dim i As Long
Dim nId As Long

Call CombConddepago1

If ISNULL(vId) Then
    nId = 0
Else
    nId = vId
End If

With ComboCondPago
    .ListIndex = 0
    For i = 0 To .ListCount - 1
        If .ItemData(i) = nId Then
            .ListIndex = i
            Exit For
        End If
    Next
End With



End Sub








Private Function aplicaNrosegunivaenfactura() As String
Dim sql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

If Me.lblflato.BorderStyle = 1 Then
    sql = " SELECT Nrofact.Tipo, Nrofact.Sucursal, Nrofact.Compbte, Nrofact.NroFact, Nrofact.Flato " & _
          " From Nrofact WHERE Nrofact.Tipo = 1  AND Nrofact.Flato = 1 "
Else
    If cmbTipo.Text = "Proforma" Then
        sql = " SELECT Nrofact.Tipo, Nrofact.Sucursal, Nrofact.Compbte, Nrofact.NroFact, Nrofact.Flato " & _
              " From Nrofact " & _
              " WHERE (((Nrofact.Tipo)=74) AND ((Nrofact.Sucursal)=4) AND ((Nrofact.Flato)=0)) "
    Else
        'sql = " SELECT Tipo, Sucursal, Compbte, NroFact, Flato " & _
              " From Nrofact " & _
              " WHERE Nrofact.Tipo = " & _
              IIf(Me.TextLetra.Text = "A", 1, 6) & " AND Sucursal = " & CInt(Me.txtsucufact.Text) & "  AND  Nrofact.Flato = 0 "
    
                
    sql = " select  n.Sucursal , n.NroFact " & _
          " from Pass as u " & _
          " Inner join PuestosVentaXComprobantes as p on p.IdPuesto = u.IdPuesto " & _
          " Inner join Nrofact as n ON n.Sucursal = p.sucursal  AND p.Tipo = n.Tipo " & _
          " Where u.idUser = " & nIdGLOBAL_ActualUser & _
          " AND p.sucursal = " & CInt(Me.txtsucufact.Text) & _
          " AND p.Tipo = " & IIf(Me.TextLetra.Text = "A", 1, 6) & _
          " AND p.flato = 0 "
                
    End If
End If
    
    

    
    
    
    
If sql <> "" Then
    rs.Open sql, conn, adLockOptimistic
    If (rs.EOF And rs.BOF) = False Then
        aplicaNrosegunivaenfactura = Format(rs.Fields("NroFact").Value, "00000000")
    End If
    rs.Close
End If

End Function






Private Sub txtbuscofecha_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
    txtbuscofecha.Text = Format(Date, "dd/mm/yyyy")
    
Else
    KeyAscii = fmtFecha(txtbuscofecha, KeyAscii)
End If


End Sub

Private Sub txtbuscofechahasta_KeyPress(KeyAscii As Integer)


    
KeyAscii = fmtFecha(txtbuscofechahasta, KeyAscii)



End Sub

Private Sub txtbusconrofact_LostFocus()
    txtbusconrofact.Text = Format(txtbusconrofact.Text, "00000000")
End Sub




Private Sub txtbusNroSuc_KeyPress(KeyAscii As Integer)


If InStr("0123456789" & Chr(8), Chr(KeyAscii)) = 0 Then KeyAscii = 0




End Sub

Private Sub txtbusNroSuc_LostFocus()



Me.txtbusNroSuc.Text = Format(txtbusNroSuc.Text, "0000")


End Sub

Private Sub txtbusquedaxcodigo_GotFocus()
    txtbusquedaxcodigo.SelStart = 0
    txtbusquedaxcodigo.SelLength = Len(txtbusquedaxcodigo.Text)
End Sub



Public Function Nrofilalibre() As Integer
Dim i0 As Integer
    For i0 = 1 To Me.gridDetalle.Rows - 1
        If Len(Trim$(gridDetalle.TextMatrix(i0, 2))) = 0 Then
            Nrofilalibre = i0
            Exit For
        End If
        Nrofilalibre = CInt(gridDetalle.Rows) - 1
    Next i0
End Function















Public Sub SumarTotales()


Dim nDesp As Long
Dim nMax As Long

Dim curTot As Double
Dim Tot21 As Double
Dim Tot105 As Double
Dim Tot0 As Double



Dim Desc21 As Double
Dim Desc105 As Double
Dim Desc0 As Double

Dim DesXB As Double


Dim Impcaperco As Double
Dim pesocaperco As Double
Dim persiibb As Double
Dim T As Integer

Dim desbsn As Boolean


'Dim curTotSD As Currency
'Dim curDescuento  As Currency
'Dim curDescuento2  As Currency
'Dim curTempTotal As Currency
'Dim curDescuentoPorc As Currency


MousePointer = vbHourglass
nMax = gridDetalle.Rows - 1

curTot = 0
Tot21 = 0
Tot105 = 0
Tot0 = 0

curTot = 0
Tot21 = 0
Tot105 = 0
Tot0 = 0

Impcaperco = 0
pesocaperco = 0
persiibb = 0
pesodefecto = 0


Tot21flato1 = 0

Tot105flato1 = 0

BIVA105 = False

    
    
    For nDesp = 1 To nMax
        
        If gridDetalle.TextMatrix(nDesp, 10) <> "" Then
            curTot = curTot + CDbl(gridDetalle.TextMatrix(nDesp, 10))
        End If
        
        If Trim$(gridDetalle.TextMatrix(nDesp, 9)) = "21" Then
            Tot21 = Tot21 + CDbl(gridDetalle.TextMatrix(nDesp, 10))
        End If
        
        If Trim$(gridDetalle.TextMatrix(nDesp, 9)) = "10.5" Then
            Tot105 = Tot105 + CDbl(gridDetalle.TextMatrix(nDesp, 10))
        End If
        
        If Trim$(gridDetalle.TextMatrix(nDesp, 9)) = "0" Then
            Tot0 = Tot0 + CDbl(gridDetalle.TextMatrix(nDesp, 10))
        End If
    
        
        If IsNumeric(gridDetalle.TextMatrix(nDesp, 16)) = True Then
            Impcaperco = Impcaperco + (CDbl(gridDetalle.TextMatrix(nDesp, 16)) * CDbl(gridDetalle.TextMatrix(nDesp, 5)))
        End If
        
        
        
        'If IsNumeric(gridDetalle.TextMatrix(nDesp, 17)) = True Then
        '    pesocaperco = pesocaperco + (CDbl(gridDetalle.TextMatrix(nDesp, 17)) * CDbl(gridDetalle.TextMatrix(nDesp, 5)))
        'End If

        
        
        If IsNumeric(gridDetalle.TextMatrix(nDesp, 5)) = True Then
            pesodefecto = pesodefecto + CDbl(gridDetalle.TextMatrix(nDesp, 5))
        End If

    Next nDesp
    
    
    
    'Dim Desc21 As Double
    'Dim Desc105 As Double
    'Dim Desc0 As Double
    
    
    Desc21 = 0
    Desc105 = 0
    Desc0 = 0
    
    
    T = 0
    
    
    If Tot21 > 0 Then
        T = T + 1
          If Me.TextLetra.Text = "A" Then       '   ComboIva.Text = "1 - Inscripto" Then
            Desc21 = (Tot21 * CDbl(Formdescuentototalfac.txtcantidad.Text)) / 100
            Tot21 = Tot21 - Desc21
        Else
            'DesXB = Tot21 / 1.21
            DesXB = Tot21
            Desc21 = (DesXB * CDbl(Formdescuentototalfac.txtcantidad.Text)) / 100
            Tot21 = DesXB - Desc21
            desbsn = True
        End If
    End If
    
    
    If Tot105 > 0 Then
        T = T + 1
        If Me.TextLetra.Text = "A" Then            '  Me.ComboIva.Text = "1 - Inscripto" Then
            Desc105 = (Tot105 * CDbl(Formdescuentototalfac.txtcantidad.Text)) / 100
            Tot105 = Tot105 - Desc105
        Else
            'DesXB = Tot105 / 1.105
            DesXB = Tot105
            Desc105 = (DesXB * CDbl(Formdescuentototalfac.txtcantidad.Text)) / 100
            Tot105 = DesXB - Desc105
            BIVA105 = True
        End If
    End If
    
    
    If Tot0 > 0 Then
        T = T + 1
        Desc0 = (Tot0 * CDbl(Formdescuentototalfac.txtcantidad.Text)) / 100
        Tot0 = Tot0 - Desc0
    End If
        
    
    
    
    
    If T > 1 Then
        'Label13.Visible = False
        'lblDescuento.Caption = 0
        'lblDescuento.Visible = False
        'Me.btndescuentoaltotal.Visible = False
        'Me.lblSubtotal2.Visible = False
        'Label17.Visible = False
    Else
        
        Me.lblSubtotal2.Visible = True
        Label17.Visible = True
        Label13.Visible = True
        'lblDescuento.Caption = 0
        lblDescuento.Visible = True
        Me.btndescuentoaltotal.Visible = True
    End If
    
    
    lblDescuento.Caption = Desc21 + Desc105 + Desc0
    lblDescuento.Caption = Format(lblDescuento.Caption, fmtNro)
    
    
    'lblSubTotal1.Caption = curTot - Tot0
    
    
    'lblSubTotal1.Caption = Tot21 + Tot105                '   curTot - Tot0
    
    
    
    lblSubTotal1.Caption = curTot
    
    lblSubTotal1.Caption = Format(lblSubTotal1.Caption, fmtNro)
    
    'If desbsn = True Then
        
     '   lblSubtotal2.Caption = ((lblSubTotal1.Caption / 1.21) - lblDescuento.Caption)
     '   Me.lblSubtotal2.Caption = (Me.lblSubtotal2.Caption * 1.21)
     '   lblSubtotal2.Caption = Format(lblSubtotal2.Caption, fmtNro)
    
    'Else
        lblSubtotal2.Caption = Tot21 + Tot105             '    (lblSubTotal1.Caption - lblDescuento.Caption)
        lblSubtotal2.Caption = Format(lblSubtotal2.Caption, fmtNro)
    'End If
    
    
    
    If lblflato.BorderStyle = 1 Then
        Impcaperco = 0
    End If
    
    
    lblNOGravado.Caption = Tot0 + Impcaperco
    lblNOGravado.Caption = Format(lblNOGravado.Caption, fmtIMPORTE2)
    
    
    
    
    'FormOTROSDATOSFACTREMITO.txtkilos.Text = Format(pesocaperco, fmtNro)
    
    
    
    If Me.TextLetra.Text = "A" Then    ' ComboIva.Text = "1 - Inscripto" Then
        persiibb = (Lblvalortasaiibb.Caption / 100)
        lblPERCP.Caption = Me.lblSubtotal2.Caption * persiibb
        lblPERCP.Caption = Format(lblPERCP.Caption, fmtNro)
    Else
        Dim xpp  As Double
        persiibb = (Lblvalortasaiibb.Caption / 100)
        xpp = Me.lblSubtotal2.Caption / 1.21
        lblPERCP.Caption = xpp * persiibb
        lblPERCP.Caption = Format(lblPERCP.Caption, fmtNro)
    End If
    
    
    
    
    If lblflato.BorderStyle = 0 Then
        
        If Me.TextLetra.Text = "A" Then             '  ComboIva.Text = "1 - Inscripto" Then
            lbliva21.Caption = (Tot21 * 1.21) - Tot21
            lbliva105.Caption = (Tot105 * 1.105) - Tot105
            lbliva105.Caption = Format(lbliva105.Caption, fmtNro)
            lbliva21.Caption = Format(lbliva21.Caption, fmtNro)
        Else
            lbliva105.Caption = 0
            lbliva105.Caption = Format(lbliva105.Caption, fmtNro)
            lbliva21.Caption = 0
            lbliva21.Caption = Format(lbliva21.Caption, fmtNro)
        End If
    
    Else
        
        
        Tot21flato1 = Tot21 - (Tot21 / 1.21)
        lblSubtotal2.Caption = lblSubtotal2.Caption - Tot21flato1
        lbliva21.Caption = Tot21flato1
        lbliva21.Caption = Format(lbliva21.Caption, fmtNro)
        
        
        Tot105flato1 = Tot105 - (Tot105 / 1.105)
        lblSubtotal2.Caption = lblSubtotal2.Caption - Tot105flato1
        lbliva105.Caption = Tot105flato1
        lbliva105.Caption = Format(lbliva105.Caption, fmtNro)
        
        
        
        
        
        lblSubtotal2.Caption = Format(lblSubtotal2.Caption, fmtIMPORTE2)
        
        
    End If
    
    
    
    
    
    
    
    
    
    lbltotal.Caption = (CDbl(lblSubtotal2.Caption) + CDbl(lbliva21.Caption) + CDbl(lbliva105.Caption) + CDbl(lblPERCP.Caption) + CDbl(Me.lblNOGravado.Caption))
    lbltotal.Caption = Format(lbltotal.Caption, fmtNro)
    
    Call numerargrid
    
    
    
    
    FormOTROSDATOSFACTREMITO.txtkilos.Text = pesodefecto
    
    
    
    
    
    
    
    
    
    
    
    
    
    
    
    MousePointer = vbNormal
End Sub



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










Private Function numerargrid()
Dim i0 As Integer
    For i0 = 1 To Me.gridDetalle.Rows - 1
        If Len(Trim$(gridDetalle.TextMatrix(i0, 2))) > 0 Then
            gridDetalle.TextMatrix(i0, 1) = i0
        End If
    Next i0
End Function









Private Sub txtbusquedaxcodigo_KeyPress(KeyAscii As Integer)



Dim f As String


If KeyAscii = 13 Then    'vbKeyReturn Then
    
    KeyAscii = 0
    Aux1 = 0
    With frmDETALLEDEITEMFACTCAPERCO
        .lblDestino.Caption = "FACTURABUSQ"
        .lblflato.BorderStyle = Me.lblflato.BorderStyle
        OPIMPRIMIR = "FACTURABUSQ"
        Call .mostrardatos(txtbusquedaxcodigo.Text, idclientefc)
        If OPIMPRIMIR <> "NOencontrado" Then
            .Show vbModal
        End If
    End With
    OPIMPRIMIR = ""

End If



f = UCase(Chr(KeyAscii))
KeyAscii = Asc(f)



End Sub








Private Sub Valido(halt As Boolean)

If textfecha.Text = "" Then
    MsgBox "Introduzca la fecha del comprobante", vbInformation, "Aviso"
    SSTab1.Tab = 0
    textfecha.SetFocus
    halt = True
    Exit Sub


End If



If Len(Trim$(txtsucufact.Text)) = 0 Then
    MsgBox "Introduzca Nro de Sucursal", vbInformation, "Aviso"
    SSTab1.Tab = 0
    txtsucufact.SetFocus
    halt = True
    Exit Sub
End If



If Me.txtnombredecliente.Text = "" Then
    'MsgBox "Introduzca el cliente del comprobante", vbInformation, "Aviso"
    'SSTab1.Tab = 0
    'cmbcliente.SetFocus
    'halt = True
    'Exit Sub
     Me.txtnombredecliente.Text = "SN"
End If

If lbltotal.Caption = "" Then
    MsgBox "Introduzca un monto para el comprobante", vbInformation, "Aviso"
    SSTab1.Tab = 1
    halt = True
    Exit Sub
End If


If lbltotal.Caption = 0 Then
    MsgBox "Introduzca un monto para el comprobante", vbInformation, "Aviso"
    SSTab1.Tab = 1
    halt = True
    Exit Sub
End If


If Me.ComboIva.Text = "" Then
    MsgBox "Introduzca la condicion de IVA del comprobante", vbInformation, "Aviso"
    SSTab1.Tab = 0
    ComboIva.SetFocus
    halt = True
    Exit Sub
End If


If Me.TextLetra = "A" And Me.TextCuit.Text = "" Then
    MsgBox "Ingrese un Numero de Cuit valido", vbInformation, "Aviso"
    SSTab1.Tab = 0
    TextCuit.SetFocus
    halt = True
    Exit Sub
End If



If lblflato.BorderStyle = 0 Then
    If Left$(Me.ComboIva.Text, 1) <> 0 Then
        'TextCuit.Text = Format(TextCuit.Text, "##-########-#")
        If ValidarCUIT(TextCuit.Text) = False Then
            MsgBox "Error de Nro de CUIT", vbInformation, "Aviso"
            SSTab1.Tab = 0
            TextCuit.SetFocus
            halt = True
            Exit Sub
        End If
    Else
        If Me.txtsucufact.Text = "0004" And Len(Trim$(Me.TextCuit.Text)) < 7 Then
            If Me.lbltotal.Caption >= 1000 Then
                MsgBox "Error se requiere Nro de Documento valido ", vbInformation, "Aviso"
                SSTab1.Tab = 0
                TextCuit.SetFocus
                halt = True
                Exit Sub
            Else
                TextCuit.Text = "11111111"
            End If
        End If
    End If
End If



If modif = False Then
    If Not Me.txtsucufact.Text = "0004" Then
    
    '    If validNrofact = True Then
    '        MsgBox "Nro de comprobante Duplicado", vbCritical, "Atencion"
    '        halt = True
    '        Exit Sub
    '    End If
    
    End If
End If



If lblflato.BorderStyle = 0 Then
    If Lblvalortasaiibb.Caption > 0 And Me.lbltotal.Caption > 0 Then
        If Me.lblPERCP.Caption = 0 Then
            MsgBox "Error de dato en calculo de Percepción ", vbInformation, "Aviso"
            halt = True
            Exit Sub
        End If
    End If
End If

If Not ValidarTipo() Then
    MsgBox "Debe seleccionar Productos o Servicios.", vbExclamation, "Aviso"
    halt = True
    Exit Sub
End If



End Sub






Private Sub ArchivarDatos_Edit()
Dim sql As String
Dim i As Integer
Dim SaldoC As Double
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset
MousePointer = vbHourglass
If cmbTipo.Text = "Proforma" Then
    sql = "select * from Proforma where id= " & idcomprobante
    rs.Open sql, conn, adOpenDynamic, adLockOptimistic
Else
    sql = "select * from ctacte where id= " & idcomprobante
    rs.Open sql, conn, adOpenDynamic, adLockOptimistic
End If

With rs
    If fccliente = False Then
        'se cargaro ndatos de nuevo cliente
        !idcliente = 0
        !codigo = codigo2
        !Nombre = IIf(Me.txtnombredecliente.Text <> "", Me.txtnombredecliente.Text, "SN")
    Else
        !idcliente = idclientefc
        !codigo = Me.lblcodcliente.Caption
        !Nombre = Me.txtnombredecliente.Text
    End If
    
    .Fields("Domicilio").Value = IIf(txtdomicilio.Text = "", "", txtdomicilio.Text)
    .Fields("Localidad").Value = IIf(Textlocalidad.Text = "", "", Textlocalidad.Text)
    .Fields("CodigoPos").Value = Me.TextCodigoPos.Text
    .Fields("Provincia").Value = IIf(Me.TextProvin.Text = "", "", TextProvin.Text)
    .Fields("NroCuit").Value = IIf(TextCuit.Text = "", "0", TextCuit.Text)
    .Fields("CondIva").Value = IIf(ComboIva.Text = "", "", ComboIva.Text)
    .Fields("Fecha").Value = IIf(textfecha.Text = "", "", textfecha.Text)
    .Fields("Teleffact").Value = IIf(Texttelefono.Text = "", "", Texttelefono.Text)
    .Fields("NroSuc").Value = txtsucufact.Text
    .Fields("NroCompbte").Value = IIf(Me.txtnrofact.Text = "", "0", Me.txtnrofact.Text)
    .Fields("CondVta").Value = IIf(ComboCondVta.Text = "", "Cta.Cte", ComboCondVta.Text)
    If cmbTipo.Text = "Factura/Remito" Then
        .Fields("NroRemit").Value = IIf(txtnroremito.Text = "", "0", txtnroremito.Text)
        .Fields("Idfact").Value = 0
    Else
        .Fields("NroRemit").Value = IIf(Me.lblremitospendientes.Caption = "", "00000000", lblremitospendientes.Caption)
        .Fields("Idfact").Value = 1
    End If
    .Fields("Letra").Value = IIf(TextLetra.Text = "", "", TextLetra.Text)
    .Fields("NomTarj").Value = IIf(ComboNomTarj.Text = "", ".", ComboNomTarj.Text)
    .Fields("NroTarj").Value = IIf(TextNroTarj.Text = "", ".", TextNroTarj.Text)
    .Fields("Cuotas").Value = IIf(ComboCuotas.Text = "", "0", ComboCuotas.Text)
    .Fields("CondPago").Value = IIf(ComboCondPago.Text = "", ".", ComboCondPago.Text)
    .Fields("LugEnt").Value = IIf(TextEntrega.Text = "", ".", TextEntrega.Text)
    .Fields("total").Value = CDbl(Me.lbltotal.Caption)
    .Fields("Neto2desc").Value = CDbl(lblSubTotal1.Caption)
    .Fields("neto").Value = CDbl(lblSubtotal2.Caption)
    .Fields("iva21").Value = CDbl(lbliva21.Caption)
    .Fields("IVA105").Value = CDbl(Me.lbliva105.Caption)
    .Fields("Descuento").Value = CDbl(Me.lblDescuento.Caption)
    .Fields("Retenibr").Value = CDbl(lblPERCP.Caption)
    .Fields!NetoNoGrav = CDbl(Me.lblNOGravado.Caption)
    If IsNumeric(Formdescuentototalfac.txtcantidad.Text) = True Then
        .Fields!valorDesc = Formdescuentototalfac.txtcantidad.Text
    End If
    If Me.lblflato.BorderStyle = 1 Then
        .Fields("iva21").Value = Tot21flato1
        .Fields("IVA105").Value = Tot105flato1
    End If
    If Me.TextLetra.Text = "B" Then       '    ComboIva.Text <> "1 - Inscripto" Then
        If BIVA105 Then
            .Fields("IVA105").Value = CDbl(lbltotal.Caption) - ((CDbl(lbltotal.Caption) - CDbl(lblNOGravado.Caption)) / 1.105)
        End If
    End If
    .Fields("TasaIB").Value = CDbl(Lblvalortasaiibb.Caption)
    .Fields("ImpReci").Value = 0
    .Fields("Bultos").Value = IIf(FormOTROSDATOSFACTREMITO.TextBultos.Text = "", "0", FormOTROSDATOSFACTREMITO.TextBultos.Text)
    .Fields("Observ").Value = IIf(FormOTROSDATOSFACTREMITO.txtobservaciones.Text = "", "", FormOTROSDATOSFACTREMITO.txtobservaciones.Text)
    .Fields("ob2").Value = IIf(FormOTROSDATOSFACTREMITO.txtobservaciones2.Text = "", "", FormOTROSDATOSFACTREMITO.txtobservaciones2.Text)
    .Fields("ob3").Value = IIf(FormOTROSDATOSFACTREMITO.txtobservaciones3.Text = "", "", FormOTROSDATOSFACTREMITO.txtobservaciones3.Text)
    .Fields("ValorAsegurado").Value = IIf(IsNumeric(FormOTROSDATOSFACTREMITO.txtvalorseguro.Text) = False, "0", FormOTROSDATOSFACTREMITO.TextBultos.Text)
    .Fields("Kilos").Value = IIf(IsNumeric(FormOTROSDATOSFACTREMITO.txtkilos.Text) = False, "0", FormOTROSDATOSFACTREMITO.txtkilos.Text)
    .Fields("Tipo").Value = 1
    .Fields("VendFact").Value = IIf(IsNumeric(Me.lblcodvendedor) = True, Me.lblcodvendedor, 0)
    .Fields("TranspFact").Value = IIf(IsNumeric(frmTRANSPORTEPORFACTURA.Lblcodtransporte.Caption) = True, frmTRANSPORTEPORFACTURA.Lblcodtransporte.Caption, 0)
    .Fields("chofer").Value = IIf(IsNumeric(frmTRANSPORTEPORFACTURA.lblcodchofer.Caption) = True, frmTRANSPORTEPORFACTURA.lblcodchofer.Caption, 0)
    .Fields("patente").Value = frmTRANSPORTEPORFACTURA.txtpatente.Text
    .Fields("ProvEnt").Value = Me.txtprovdeentrega.Text
    .Fields("LocEnt").Value = Me.txtlocdeentrega.Text
    .Fields("Orddecompra").Value = Me.txtordendecompra.Text
    .Fields("Nroliquidacion").Value = Me.txtnrodeliquidacion.Text
    .Fields!Nropedido = Me.txtnropedido.Text
    .Fields("flato").Value = IIf(lblflato.BorderStyle = 1, 1, 0)
    .Fields("Anulado").Value = 0
    '.Fields("EMPRESA").Value = "1 - Propeg"
    If cmbTipo.Text = "Proforma" Then
        .Fields!Doctipo = "74"
    End If
    .Update
End With

Call ArtXFact(idcomprobante)

If lblflato.BorderStyle = 0 Then
    
    If cmbTipo.Text = "Factura/Remito" Then
        'Call cargoremito(idcomprobante)
        'Call stock(Idremito)
        'Call Proximoremito
    ElseIf cmbTipo.Text = "Factura" Then
        'Call detalleRemiXfact(idcomprobante)
        Call stock(idcomprobante)
    
    End If
Else
    Call stock(idcomprobante)

End If
MousePointer = vbNormal

End Sub




Private Sub ArtXFact(Id As Long)

Dim nDesp As Long
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim sql As String

    'ssql = " DELETE  * From Clientes WHERE  Clientes.id  = " & Id
    'Conn.Execute ssql


If cmbTipo.Text = "Proforma" Then

    sql = "delete from ArtXProforma where idcompbte=" & Id
    conn.Execute sql

    sql = "select * from ArtXProforma"


Else
    sql = "delete from artxfact where idcompbte=" & Id
    conn.Execute sql

    sql = "select * from artxfact"

End If


rs.Open sql, conn, adOpenDynamic, adLockOptimistic
For nDesp = 1 To Me.gridDetalle.Rows - 1
    If Len(Trim(gridDetalle.TextMatrix(nDesp, 2))) > 0 Then
        With rs
            .AddNew
                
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

                
                
                !Idcompbte = Id
                !fecha = Me.textfecha.Text
                !NroCompbte = Me.txtnrofact.Text
                !Tipo = 1
                !letra = UCase(Me.TextLetra.Text)
                !Idart = IIf(gridDetalle.TextMatrix(nDesp, 0) <> "", CLng(gridDetalle.TextMatrix(nDesp, 0)), 0)
                !Codigoart = IIf(gridDetalle.TextMatrix(nDesp, 2) <> "", gridDetalle.TextMatrix(nDesp, 2), " ")
                !descripcion = gridDetalle.TextMatrix(nDesp, 3)
                !Unidfact = IIf(gridDetalle.TextMatrix(nDesp, 4) = "", "", gridDetalle.TextMatrix(nDesp, 4))
                !Cantidad = IIf(gridDetalle.TextMatrix(nDesp, 5) = "", 0, CDbl(gridDetalle.TextMatrix(nDesp, 5)))
                !Impcaperco = IIf(IsNumeric(gridDetalle.TextMatrix(nDesp, 6)) = False, 0, gridDetalle.TextMatrix(nDesp, 6))
                !PU = CDbl(gridDetalle.TextMatrix(nDesp, 7))
                
                If Len(Trim$(gridDetalle.TextMatrix(nDesp, 8))) = 0 Then
                    gridDetalle.TextMatrix(nDesp, 8) = 0
                End If
                !bonif = CDbl(gridDetalle.TextMatrix(nDesp, 8))
                
                !IVA = IIf(gridDetalle.TextMatrix(nDesp, 9) = "", 0, gridDetalle.TextMatrix(nDesp, 9))
                !Importe = CDbl(gridDetalle.TextMatrix(nDesp, 10))
                !Bultos = IIf(gridDetalle.TextMatrix(nDesp, 11) = "", 0, gridDetalle.TextMatrix(nDesp, 11))
                !Lote = IIf(gridDetalle.TextMatrix(nDesp, 12) = "", "", gridDetalle.TextMatrix(nDesp, 12))
                !Partida = IIf(gridDetalle.TextMatrix(nDesp, 13) = "", "", gridDetalle.TextMatrix(nDesp, 13))
                !UnidadVta = IIf(gridDetalle.TextMatrix(nDesp, 14) = "", "", gridDetalle.TextMatrix(nDesp, 14))
                
                If IsNumeric(gridDetalle.TextMatrix(nDesp, 15)) = True Then
                    !idr = CDbl(gridDetalle.TextMatrix(nDesp, 15))
                End If
                
                !Impcaperco2 = IIf(gridDetalle.TextMatrix(nDesp, 16) = "", 0, gridDetalle.TextMatrix(nDesp, 16))
                !Pesoaxf = IIf(gridDetalle.TextMatrix(nDesp, 17) = "", 0, gridDetalle.TextMatrix(nDesp, 17))
                
                !Anulado = 0
                !Eliminado = "N"
                'MsgBox gridDetalle.TextMatrix(nDesp, 13)
                '!EMPRESA = "1 - TODOMOTOR"
                !flato = IIf(lblflato.BorderStyle = 1, 1, 0)
                
                .Update
        End With
    End If
Next
rs.Close

End Sub











Private Sub stock(Id As Long)




Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim rsCons As New ADODB.Recordset
Set rsCons = New ADODB.Recordset

Dim sql As String
Dim nDesp As Integer

sql = "delete from stock where idcomprobante=" & Id
conn.Execute sql

sql = "Select * from stock"
rs.Open sql, conn, adOpenDynamic, adLockOptimistic



    For nDesp = 1 To gridDetalle.Rows - 1
        If Len(Trim(gridDetalle.TextMatrix(nDesp, 2))) > 0 Then
            With rs
                .AddNew
                    !idcomprobante = Id
                    !fecha = Me.textfecha.Text
                    !Tipo = 1
                    !NroCpbte = Me.txtnrofact.Text
                    !idarticulo = IIf(gridDetalle.TextMatrix(nDesp, 0) <> "", CLng(gridDetalle.TextMatrix(nDesp, 0)), 0)
                    
                    If fccliente = False Then
                        !ClienteID = 0
                        !CodCli = codigo2
                        !Cliente = IIf(Me.txtnombredecliente.Text <> "", Me.txtnombredecliente.Text, "SN")     ' GetLeftCode(cmbcliente.text)
                    Else
                        !ClienteID = idclientefc
                        !CodCli = Me.lblcodcliente.Caption
                        !Cliente = Me.txtnombredecliente.Text
                    End If
                    
                    !Lote = IIf(gridDetalle.TextMatrix(nDesp, 12) = "", "", gridDetalle.TextMatrix(nDesp, 12))
                    !Partida = IIf(gridDetalle.TextMatrix(nDesp, 13) = "", "", gridDetalle.TextMatrix(nDesp, 13))
                    !UnidadVta = IIf(gridDetalle.TextMatrix(nDesp, 14) = "", "", gridDetalle.TextMatrix(nDesp, 14))
                    !Anulado = False
                    
                    !CodArt = gridDetalle.TextMatrix(nDesp, 2)
                    !descripcion = gridDetalle.TextMatrix(nDesp, 3)
                    !Cantidad = IIf(gridDetalle.TextMatrix(nDesp, 4) = "", 0, gridDetalle.TextMatrix(nDesp, 4))
                    !EOS = "S"
                    '!EMPRESA = "1 - TODOMOTOR"
                    !flato = IIf(lblflato.BorderStyle = 1, 1, 0)
                .Update
            End With
        End If
    Next nDesp
rs.Close

End Sub


















Private Function validNrofact() As Boolean

Dim sql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

'sql = " SELECT NroCompbte From Ctacte WHERE  Tipo = 1 and  NroCompbte = '" & Me.txtnrofact.Text & "'"




sql = " SELECT Ctacte.NroCompbte, Ctacte.Tipo, Ctacte.Letra, Ctacte.flato " & _
      " From Ctacte " & _
      " WHERE  Ctacte.NroCompbte = '" & Me.txtnrofact.Text & "'  and  Ctacte.Tipo=1  AND  Ctacte.Letra= '" & Trim$(Me.TextLetra.Text) & "' AND  Ctacte.flato = " & Me.lblflato.BorderStyle


rs.Open sql, conn, adLockOptimistic

If (rs.BOF And rs.EOF) = False Then
    validNrofact = True
Else
    validNrofact = False
End If

rs.Close





End Function


Private Sub ProximoNroCompbte()

Dim sql As String

If modif = False Then
    If Me.lblflato.BorderStyle = 1 Then
        sql = " UPDATE Nrofact SET Nrofact.NroFact = [Nrofact].[Nrofact]+1 " & _
              " WHERE (((Nrofact.Flato)=1) AND ((Nrofact.Tipo)=1)) "
        
        conn.Execute sql
    Else
        
        If cmbTipo.Text = "Proforma" Then
            sql = " UPDATE Nrofact SET Nrofact.NroFact = [Nrofact].[Nrofact]+1 " & _
                  " WHERE (((Nrofact.Flato)= 0 ) AND (( Nrofact.Tipo)= 74 )) "
            conn.Execute sql
            
        Else

            If TextLetra.Text = "A" Then        '   Left$(Me.ComboIva.Text, 1) = "1" Then
                sql = " UPDATE Nrofact SET Nrofact.NroFact = [Nrofact].[Nrofact]+1 " & _
                      " WHERE (((Nrofact.Flato)= 0 ) AND (( Nrofact.Tipo)= 1 )) "
                conn.Execute sql
            Else
                sql = " UPDATE Nrofact SET Nrofact.NroFact = [Nrofact].[Nrofact]+1 " & _
                      " WHERE (((Nrofact.Flato)= 0 ) AND (( Nrofact.Tipo)= 6 )) "
                conn.Execute sql
            End If
    
        End If
        
    
    
    End If
End If


End Sub



Private Sub SeteoGridBusqueda()
    
    Dim s As Integer
    
    With grdbusqueda
        .Cols = 7
        .Rows = 1
        
        .TextMatrix(0, 0) = ""
        .TextMatrix(0, 1) = "Fecha"
        .TextMatrix(0, 2) = "Cliente"
        .TextMatrix(0, 3) = "Número"
        .TextMatrix(0, 4) = "Cond. Vta."
        .TextMatrix(0, 5) = "Importe"
        .TextMatrix(0, 6) = ""
        
        
        .ColWidth(0) = 100
        .ColWidth(1) = 1100
        .ColWidth(2) = 4000
        .ColWidth(3) = 2000
        .ColWidth(4) = 1000
        .ColWidth(5) = 1800
        .ColWidth(6) = 0
        
        .ColAlignment(1) = 1
        .ColAlignment(2) = 1
        .ColAlignment(3) = 1
        .ColAlignment(4) = 1
        .ColAlignment(5) = 7
        
        
        For s = 0 To 6
            .Row = 0
            .Col = s
            .CellFontBold = True
            .CellBackColor = vbCyan
        Next s


        
        
        
    End With
End Sub






Private Sub VolcarDatosAPantalla(idopx As Long)

Dim sql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset
FEAutorizado = False

If grdbusqueda.Rows > 1 Or CLng(lblidbusctacte.Caption) > 1 Then
    sql = "select * from  " & IIf(EsProformaSN = False, "ctacte", "Proforma") & "  where id= " & idopx                    'grdbusqueda.TextMatrix(grdbusqueda.Row, 0)
    rs.Open sql, conn, adLockOptimistic
    
    If (rs.BOF And rs.EOF) = False Then
        Me.txtnombredecliente.Text = IIf(ISNULL(rs!Nombre), "", rs!Nombre)
        codigo2 = 0
        idclientefc = rs!idcliente
        codigo2 = rs!codigo
        
        If idclientefc > 0 Then
            fccliente = True
        End If
        
        Me.lblcodcliente.Caption = rs!codigo
        txtdomicilio.Text = IIf(ISNULL(rs!Domicilio), "", rs!Domicilio)
        Textlocalidad.Text = IIf(ISNULL(rs!Localidad), "", rs!Localidad)
        TextCodigoPos.Text = IIf(ISNULL(rs!CodigoPos), "", rs!CodigoPos)
        TextProvin.Text = IIf(ISNULL(rs!Provincia), "", rs!Provincia)
        TextCuit.Text = rs!NroCuit
        ComboIva.Text = IIf(ISNULL(rs!CondIVA), "", rs!CondIVA)
        textfecha.Text = IIf(ISNULL(rs!fecha), "", rs!fecha)
        txtnrofact.Text = IIf(ISNULL(rs!NroCompbte), "", rs!NroCompbte)
        TextLetra.Text = IIf(ISNULL(rs!letra), "", rs!letra)
        Texttelefono.Text = IIf(ISNULL(rs!Teleffact), "", rs!Teleffact)
        ComboCondVta.Text = IIf(ISNULL(rs!CondVta), "", rs!CondVta)
        ComboCondPago.Text = IIf(ISNULL(rs!CondPago), "", rs!CondPago)
        
        If rs!cuotas >= 1 Then
            ComboCuotas.Text = IIf(ISNULL(rs!cuotas), "", rs!cuotas)
        End If
        
        
        If ISNULL(rs!nomtarj) = False Then
            If Len(Trim$(rs!nomtarj)) > 4 Then
                ComboNomTarj.Text = IIf(ISNULL(rs!nomtarj), "", rs!nomtarj)
            End If
        End If
        
        TextNroTarj.Text = IIf(ISNULL(rs!nrotarj), "", rs!nrotarj)
        TextEntrega.Text = IIf(ISNULL(rs!lugent), "", rs!lugent)
        FormOTROSDATOSFACTREMITO.TextBultos.Text = IIf(ISNULL(rs!Bultos), "0", rs!Bultos)
        FormOTROSDATOSFACTREMITO.txtkilos.Text = IIf(ISNULL(rs!Kilos), "0", rs!Kilos)
        FormOTROSDATOSFACTREMITO.txtvalorseguro.Text = IIf(ISNULL(rs!ValorAsegurado), "0", rs!ValorAsegurado)
        FormOTROSDATOSFACTREMITO.txtobservaciones.Text = IIf(ISNULL(rs!Observ), "", rs!Observ)
        FormOTROSDATOSFACTREMITO.txtobservaciones2.Text = IIf(ISNULL(rs!ob2), "", rs!ob2)
        FormOTROSDATOSFACTREMITO.txtobservaciones3.Text = IIf(ISNULL(rs!ob3), "", rs!ob3)
        
        lbltotal.Caption = IIf(ISNULL(rs!total), 0, rs!total)
        lbltotal.Caption = Format(lbltotal.Caption, fmtNro)
        lblSubTotal1.Caption = IIf(ISNULL(rs.Fields("Neto2desc")), 0, rs.Fields("Neto2desc"))
        lblSubTotal1.Caption = Format(lblSubTotal1.Caption, fmtNro)
        lblSubtotal2.Caption = IIf(ISNULL(rs.Fields("Neto")), 0, rs.Fields("Neto"))
        lblSubtotal2.Caption = Format(lblSubtotal2.Caption, fmtNro)
        lbliva21.Caption = rs.Fields("iva21").Value
        lbliva21.Caption = Format(lbliva21.Caption, fmtNro)
        
        lbliva105.Caption = rs.Fields("IVA105").Value
        lbliva105.Caption = Format(lbliva105.Caption, fmtNro)
        
        lblDescuento.Caption = rs.Fields("Descuento").Value
        lblDescuento.Caption = Format(lblDescuento.Caption, fmtNro)
        
        lblPERCP.Caption = rs.Fields("Retenibr").Value
        lblPERCP.Caption = Format(lblPERCP.Caption, fmtNro)
        
        Lblvalortasaiibb.Caption = rs.Fields("TasaIB").Value
        lblNOGravado.Caption = rs.Fields("NetoNoGrav").Value
        
        Formdescuentototalfac.txtcantidad.Text = rs.Fields!valorDesc
        
        Me.Chckproductos.Value = 0
        Me.ChckServicios.Value = 0
        
        If ISNULL(rs.Fields!TipofactPS) = False Then
            If rs.Fields!TipofactPS = 3 Then
                Me.Chckproductos.Value = 1
                Me.ChckServicios.Value = 1
            ElseIf rs.Fields!TipofactPS = 2 Then
                Me.Chckproductos.Value = 0
                Me.ChckServicios.Value = 1
            ElseIf rs.Fields!TipofactPS = 1 Then
                Me.Chckproductos.Value = 1
                Me.ChckServicios.Value = 0
            End If
        End If
        
        
        If ISNULL(rs.Fields!FServDesde) = False Then
            Me.DTPservdesde.Value = rs.Fields!FServDesde
        End If
        
        If ISNULL(rs.Fields!FSerHasta) = False Then
            Me.DTPservHasta.Value = rs.Fields!FSerHasta
        End If
        
        If ISNULL(rs.Fields!FVtodepago) = False Then
            Me.DTPVtodepago.Value = rs.Fields!FVtodepago
        End If
        
        If ISNULL(rs.Fields!cae) = False Then
            FEAutorizado = True
        End If

        
        If rs!Idfact = 0 Then
            cmbTipo.Text = "Factura/Remito"
            Label23.Visible = True
            txtsucuremi.Visible = True
            txtnroremito.Visible = True
            Me.lbletirp.Visible = False
            Me.lblremitospendientes.Visible = False
            Me.btnremitospendientes.Visible = False
            txtnroremito.Text = IIf(ISNULL(rs!NroRemit), "00000000", rs!NroRemit)
        
        Else
            
            If EsProformaSN = False Then
                cmbTipo.Text = "Factura"
            Else
                cmbTipo.Text = "Proforma"
            End If
            Label23.Visible = False
            txtnroremito.Visible = False
            txtsucuremi.Visible = False
            Me.lbletirp.Visible = True
            Me.lblremitospendientes.Visible = True
            Me.btnremitospendientes.Visible = True
            Me.lblremitospendientes.Caption = IIf(ISNULL(rs!NroRemit), "00000000", rs!NroRemit)
        
        End If
        
        
        
        
        
        Me.txtsucufact.Text = IIf(ISNULL(rs!Nrosuc), "0000", rs!Nrosuc)
        Me.txtsucuremi.Text = IIf(ISNULL(rs!Nrosuc), "0000", rs!Nrosuc)
        
        
        
        
        
        Call muestravend(rs.Fields("VendFact").Value)
        Call muestraTransporte(rs.Fields("TranspFact").Value)
        Call muestrachofer(rs.Fields("chofer").Value)
        
        txtprovdeentrega.Text = IIf(ISNULL(rs!ProvEnt), "", rs!ProvEnt)
        txtlocdeentrega.Text = IIf(ISNULL(rs!LocEnt), "", rs!LocEnt)
        frmTRANSPORTEPORFACTURA.txtpatente.Text = IIf(ISNULL(rs!patente), "", rs!patente)
        txtordendecompra.Text = IIf(ISNULL(rs!Orddecompra), "", rs!Orddecompra)
        txtnrodeliquidacion.Text = IIf(ISNULL(rs!Nroliquidacion), "", rs!Nroliquidacion)
        Me.txtnropedido.Text = IIf(ISNULL(rs!Nropedido), "", rs!Nropedido)
        
        
        If Me.lblidbusctacte.Caption > 1 Then
            idcomprobante = lblidbusctacte.Caption
            Call CargoArticulos(idcomprobante)
            Call EnableEdit(False)

        Else
            idcomprobante = grdbusqueda.TextMatrix(grdbusqueda.Row, 0)
            Call CargoArticulos(grdbusqueda.TextMatrix(grdbusqueda.Row, 0))
        End If
        
        
        Call CrgoCmbNroSuc(rs!letra, rs!Nrosuc, Me.lblflato.BorderStyle)
        
        
        'Call flotosn
        
        SSTab1.Tab = 0
    End If
    rs.Close
End If


End Sub






Private Sub CargoArticulos(Id As Long)


Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset
Dim sql As String
Dim i As Integer





sql = " Select * from " & IIf(EsProformaSN = False, "artXFact", "ArtXProforma") & " where idcompbte= " & Id & " order by id "

If lblflato.BorderStyle = 0 Then
    rs.Open sql, conn, adLockOptimistic
Else
    rs.Open sql, conn, adLockOptimistic
End If

If (rs.BOF And rs.EOF) = False Then
    rs.MoveFirst
    Do While Not rs.EOF
        i = i + 1
        
        gridDetalle.TextMatrix(i, 0) = IIf(ISNULL(rs!Idart) = False, rs!Idart, 0)
        gridDetalle.TextMatrix(i, 1) = i
        gridDetalle.TextMatrix(i, 2) = rs!Codigoart
        gridDetalle.TextMatrix(i, 3) = rs!descripcion
        
        gridDetalle.TextMatrix(i, 4) = IIf(rs!Unidfact = 0, "", rs!Unidfact)
        gridDetalle.TextMatrix(i, 5) = rs!Cantidad
        gridDetalle.TextMatrix(i, 6) = IIf(rs!Impcaperco = 0, "", rs!Impcaperco)
        
        gridDetalle.TextMatrix(i, 7) = rs!PU
        gridDetalle.TextMatrix(i, 7) = Format(gridDetalle.TextMatrix(i, 7), fmtNro)
        
        
        
        gridDetalle.TextMatrix(i, 8) = rs!bonif
        gridDetalle.TextMatrix(i, 8) = Format(gridDetalle.TextMatrix(i, 8), fmtNro)
        
        
        
        gridDetalle.TextMatrix(i, 9) = rs!IVA
        gridDetalle.TextMatrix(i, 10) = rs!Importe
        gridDetalle.TextMatrix(i, 10) = Format(gridDetalle.TextMatrix(i, 10), fmtNro)
        
        
        
        gridDetalle.TextMatrix(i, 11) = IIf(ISNULL(rs.Fields("Bultos").Value) = False, rs.Fields("Bultos").Value, "")
        
        gridDetalle.TextMatrix(i, 12) = IIf(ISNULL(rs.Fields("Lote").Value) = False, rs.Fields("Lote").Value, "")
        gridDetalle.TextMatrix(i, 13) = IIf(ISNULL(rs.Fields("Partida").Value) = False, rs.Fields("Partida").Value, "")
        gridDetalle.TextMatrix(i, 14) = IIf(ISNULL(rs.Fields("UnidadVta").Value) = False, rs.Fields("UnidadVta").Value, "")
        gridDetalle.TextMatrix(i, 15) = IIf(ISNULL(rs.Fields("idr").Value) = False, rs.Fields("idr").Value, 0)
        
        
        gridDetalle.TextMatrix(i, 16) = rs!Impcaperco2
        gridDetalle.TextMatrix(i, 17) = rs!Pesoaxf
        
        
        
        
        
        rs.MoveNext
    Loop
End If
SSTab1.TabEnabled(1) = True


End Sub





Private Sub txtnrodeliquidacion_GotFocus()
    txtnrodeliquidacion.SelStart = 0
    txtnrodeliquidacion.SelLength = Len(txtnrodeliquidacion.Text)
End Sub

Private Sub txtnrodeliquidacion_KeyPress(KeyAscii As Integer)

If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then
Else
    KeyAscii = 0
End If


End Sub

Private Sub txtnrodeliquidacion_LostFocus()

Me.txtnrodeliquidacion.Text = Format(Me.txtnrodeliquidacion.Text, "00000000")

End Sub

Private Sub txtnrofact_KeyPress(KeyAscii As Integer)

If CmbNroSuc.ListIndex > 0 And idcomprobante = 0 And modif = False Then
    KeyAscii = 0
Else
    If InStr("0123456789" & Chr(8), Chr(KeyAscii)) = 0 Then KeyAscii = 0
End If

End Sub

Private Sub txtnrofact_LostFocus()
    Me.txtnrofact.Text = Format(Me.txtnrofact.Text, "00000000")
End Sub





Private Function Nroremitoenfac()

Dim sql As String

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

'rs.Open " SELECT * FROM insumosxproveedor ", Conn, adOpenDynamic, adLockOptimistic




    'CmbTipo.AddItem "Factura"
    'CmbTipo.AddItem "Factura/Remito"



If Me.cmbTipo.Text = "Factura/Remito" Then
    
    sql = " SELECT Nrofact.Tipo, Nrofact.Sucursal, Nrofact.Compbte, Nrofact.NroFact, Nrofact.Flato " & _
          " From Nrofact WHERE  Nrofact.Tipo=4  AND  Nrofact.Flato = 0  "
    
    
    If lblflato.BorderStyle = 1 Then
        sql = " SELECT Nrofact.Tipo, Nrofact.Sucursal, Nrofact.Compbte, Nrofact.NroFact, Nrofact.Flato " & _
              " From Nrofact WHERE  Nrofact.Tipo=27  AND  Nrofact.Flato = 1  "
    End If
    
    rs.Open sql, conn, adLockOptimistic
    If (rs.EOF And rs.BOF) = False Then
        Me.txtnroremito.Text = Format(rs.Fields("NroFact").Value, "00000000")
    End If
    rs.Close
    
    Me.txtnroremito.Enabled = True
Else
    Me.txtnroremito.Text = 0
    Me.txtnroremito.Text = Format(txtnroremito.Text, "00000000")
    Me.txtnroremito.Enabled = False
End If


End Function




Private Function aplicaNroseguniva(condicIncrip As String, NSuc As Integer, nflato As Integer)

Dim sql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset
 
    sql = " SELECT tipo, sucursal, compbte, nroFact, flato " & _
          " From Nrofact " & _
          " WHERE tipo = " & IIf(nflato = 1, 1, IIf(condicIncrip = "1" Or condicIncrip = "4", 1, 6)) & _
          " AND sucursal = " & NSuc & _
          " AND flato = " & nflato
          

If sql <> "" Then
    rs.Open sql, conn, adLockOptimistic
    If (rs.EOF And rs.BOF) = False Then
        txtnrofact.Text = Format(rs.Fields("NroFact").Value, "00000000")
        txtsucufact.Text = Format(rs.Fields("Sucursal").Value, "0000")
    End If
    rs.Close
End If
          

If nflato = 1 Then
    TextLetra.Text = "X"
Else
    If condicIncrip = "1" Or condicIncrip = "4" Then
        TextLetra.Text = "A"
    Else
        TextLetra.Text = "B"
    End If
End If


End Function



Private Sub Proximoremito()

Dim sql As String

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

If modif = False Then
    If Me.txtnroremito.Enabled = True Then
        sql = "select * from nrofact where tipo=4"
        rs.Open sql, conn, adOpenDynamic, adLockOptimistic
        If (rs.BOF And rs.EOF) = False Then
            rs.Fields("Nrofact").Value = rs!Nrofact + 1
            rs.Update
        End If
        rs.Close
    End If
End If

End Sub


Private Sub txtnropedido_GotFocus()
    
    txtnropedido.SelStart = 0
    txtnropedido.SelLength = Len(txtnropedido.Text)

End Sub



Private Sub txtnropedido_KeyPress(KeyAscii As Integer)


If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then

Else
    KeyAscii = 0
End If



End Sub

Private Sub txtnropedido_LostFocus()
    txtnropedido.Text = Format(Me.txtnropedido.Text, "00000000")
End Sub

Private Sub txtnroremito_LostFocus()
    Me.txtnroremito.Text = Format(Me.txtnroremito.Text, "00000000")
End Sub

Private Sub txtordendecompra_GotFocus()

    txtordendecompra.SelStart = 0
    txtordendecompra.SelLength = Len(txtordendecompra.Text)



End Sub

Private Sub txtordendecompra_KeyPress(KeyAscii As Integer)

If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then
    Else
    KeyAscii = 0
End If


End Sub

Private Sub txtordendecompra_LostFocus()
    txtordendecompra.Text = Format(Me.txtordendecompra.Text, "00000000")
End Sub







Private Function cargovendedor(codx As Long)


Dim sql As String

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset


'sql = " SELECT Vendedor.Codigo, Vendedor.Nombre, Clientes.id, Clientes.CodCli, Clientes.Activo, Vendedor.PorcInic, Vendedor.comisionvta " & _
      " FROM Clientes INNER JOIN Vendedor ON Clientes.Vendedor = Vendedor.Codigo " & _
      " WHERE  Clientes.id = " & idclientefc & "  AND  Clientes.Activo=True "

sql = " SELECT  *  From Vendedor WHERE  Codigo = " & codx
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
      " WHERE  Clientes.id  = " & idclientefc & "   AND  Clientes.Activo= 1 "

rs.Open sql, conn, adLockOptimistic

If (rs.EOF And rs.BOF) = False Then
    frmTRANSPORTEPORFACTURA.Lblcodtransporte.Caption = rs.Fields("Codigo").Value
    frmTRANSPORTEPORFACTURA.lblnombtransporte.Caption = rs.Fields("RazonSocial").Value
End If

rs.Close


End Function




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





Private Function muestravend(nro As Long)

Dim sql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset
sql = "SELECT Vendedor.Codigo, Vendedor.Nombre From Vendedor WHERE  Vendedor.Codigo = " & nro
rs.Open sql, conn, adLockOptimistic
If (rs.BOF And rs.EOF) = False Then
    Me.lblnombrevendedor.Caption = rs.Fields("Nombre").Value
    Me.lblcodvendedor.Caption = rs.Fields("Codigo").Value
End If

rs.Close

End Function




Private Function muestraTransporte(nro As Long)

Dim sql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

sql = " SELECT Transporte.Codigo, Transporte.RazonSocial From Transporte WHERE  Transporte.Codigo = " & nro

rs.Open sql, conn, adLockOptimistic
If (rs.BOF And rs.EOF) = False Then
    
    frmTRANSPORTEPORFACTURA.Lblcodtransporte.Caption = rs.Fields("Codigo").Value
    frmTRANSPORTEPORFACTURA.lblnombtransporte.Caption = rs.Fields("RazonSocial").Value

End If

rs.Close

End Function


Private Function muestrachofer(nro As Long)

Dim sql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

sql = " SELECT Choferes.Codigo, Choferes.RazonSocial From Choferes WHERE  Choferes.Codigo = " & nro

rs.Open sql, conn, adLockOptimistic
If (rs.BOF And rs.EOF) = False Then
    frmTRANSPORTEPORFACTURA.lblcodchofer.Caption = rs.Fields("Codigo").Value
    frmTRANSPORTEPORFACTURA.lblnombchofer.Caption = rs.Fields("RazonSocial").Value
End If
rs.Close
End Function







Private Sub detalleRemiXfact(Id As Long)

Dim nDesp As Long
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim sql As String

sql = "delete from FactXRem where Idfac=" & Id
conn.Execute sql

sql = "select * from FactXRem"

rs.Open sql, conn, adOpenDynamic, adLockOptimistic

For nDesp = 1 To Me.gridDetalle.Rows - 1
    If Len(Trim(gridDetalle.TextMatrix(nDesp, 15))) > 0 Then
        If IsNumeric(gridDetalle.TextMatrix(nDesp, 15)) = True Then
            With rs
                .AddNew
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
                
                    !idfac = Id
                    !Idrem = CDbl(gridDetalle.TextMatrix(nDesp, 15))
                    !Idcli = idclientefc
                    !Idart = IIf(gridDetalle.TextMatrix(nDesp, 0) <> "", CLng(gridDetalle.TextMatrix(nDesp, 0)), 0)
                    !CantS = IIf(gridDetalle.TextMatrix(nDesp, 5) = "", 0, CInt(gridDetalle.TextMatrix(nDesp, 5)))
                    !CantS = !CantS * -1
                .Update
            End With
        End If
    End If
Next
rs.Close

End Sub






Public Function remitosdefac()

Dim nDesp As Long

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim sql As String

Dim i0 As Integer
Dim i1 As Integer

Dim esta As Boolean

Me.lblremitospendientes.Caption = ""

For i1 = 0 To 20
    nremitoss(i1) = ""
Next i1




    
    For i0 = 1 To Me.gridDetalle.Rows - 1
        If Len(Trim$(gridDetalle.TextMatrix(i0, 15))) > 0 Then
            If CDbl(gridDetalle.TextMatrix(i0, 15)) > 0 Then
                sql = " SELECT Ctacte.NroCompbte, Ctacte.Anulado, Ctacte.id From Ctacte WHERE ((Ctacte.Anulado)=False) AND  Ctacte.id = " & CLng(gridDetalle.TextMatrix(i0, 15))
                rs.Open sql, conn, adOpenDynamic, adLockOptimistic
                If (rs.BOF And rs.EOF) = False Then
                
                    esta = False
                    For i1 = 0 To i0
                        If nremitoss(i1) = rs.Fields!NroCompbte Then
                            esta = True
                        End If
                    Next i1
                
                    If esta = False Then
                        For i1 = 0 To 20
                            If nremitoss(i1) = "" Then
                                nremitoss(i1) = rs.Fields!NroCompbte
                                Exit For
                            End If
                        Next i1
                    End If
            
                End If
                rs.Close
            End If
        End If
    Next i0
        
        
        
    For i1 = 0 To 20
        If Not nremitoss(i1) = "" Then
            Me.lblremitospendientes.Caption = Me.lblremitospendientes.Caption & nremitoss(i1) & "-"
        End If
    Next i1
    
        
        
        
        



End Function
















Private Function cargoremito(Id As Long)

Dim sql As String

Dim i As Integer
Dim SaldoC As Double


Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

MousePointer = vbHourglass


If modif = True Then
    sql = " SELECT * From Ctacte WHERE   Ctacte.Idfact  = " & Id
    rs.Open sql, conn, adOpenDynamic, adLockOptimistic
Else
    sql = "select * from ctacte"
    rs.Open sql, conn, adOpenDynamic, adLockOptimistic
    rs.AddNew
End If


With rs
    
    Idremito = rs.Fields!Id
    
    If fccliente = False Then
        'se cargaro ndatos de nuevo cliente
        !idcliente = 0
        !codigo = codigo2
        !Nombre = IIf(Me.txtnombredecliente.Text <> "", Me.txtnombredecliente.Text, "SN")
    Else
        !idcliente = idclientefc
        !codigo = Me.lblcodcliente.Caption
        !Nombre = Me.txtnombredecliente.Text
    End If
    
    
    .Fields("Domicilio").Value = IIf(txtdomicilio.Text = "", "", txtdomicilio.Text)
    .Fields("Localidad").Value = IIf(Textlocalidad.Text = "", "", Textlocalidad.Text)
    If IsNumeric(TextCodigoPos.Text) = True Then
        .Fields("CodigoPos").Value = Me.TextCodigoPos.Text
    End If
    .Fields("Provincia").Value = IIf(Me.TextProvin.Text = "", "", TextProvin.Text)
    .Fields("NroCuit").Value = IIf(TextCuit.Text = "", "0", TextCuit.Text)
    .Fields("CondIva").Value = IIf(ComboIva.Text = "", "", ComboIva.Text)
    .Fields("Fecha").Value = IIf(textfecha.Text = "", "", textfecha.Text)
    .Fields("Teleffact").Value = IIf(Texttelefono.Text = "", "", Texttelefono.Text)
    .Fields("NroSuc").Value = "0001"
    
    If modif = False Then
        .Fields("NroCompbte").Value = aplicaremitos
    Else
        .Fields("NroCompbte").Value = IIf(Me.txtnroremito.Text = "", "0", Me.txtnroremito.Text)
    End If
    
    .Fields("NroRemit").Value = IIf(txtnroremito.Text = "", "0", txtnroremito.Text)
    .Fields("LugEnt").Value = IIf(TextEntrega.Text = "", ".", TextEntrega.Text)
    
    .Fields("Bultos").Value = IIf(FormOTROSDATOSFACTREMITO.TextBultos.Text = "", "0", FormOTROSDATOSFACTREMITO.TextBultos.Text)
    
    .Fields("Observ").Value = IIf(FormOTROSDATOSFACTREMITO.txtobservaciones.Text = "", "", FormOTROSDATOSFACTREMITO.txtobservaciones.Text)
    .Fields("ob2").Value = IIf(FormOTROSDATOSFACTREMITO.txtobservaciones2.Text = "", "", FormOTROSDATOSFACTREMITO.txtobservaciones2.Text)
    .Fields("ob3").Value = IIf(FormOTROSDATOSFACTREMITO.txtobservaciones3.Text = "", "", FormOTROSDATOSFACTREMITO.txtobservaciones3.Text)
    
    
    
    .Fields("ValorAsegurado").Value = IIf(IsNumeric(FormOTROSDATOSFACTREMITO.txtvalorseguro.Text) = False, "0", FormOTROSDATOSFACTREMITO.TextBultos.Text)
    .Fields("Kilos").Value = IIf(IsNumeric(FormOTROSDATOSFACTREMITO.txtkilos.Text) = False, "0", FormOTROSDATOSFACTREMITO.txtkilos.Text)

    .Fields("Tipo").Value = 5
    .Fields("VendFact").Value = IIf(IsNumeric(Me.lblcodvendedor) = True, Me.lblcodvendedor, 0)
    .Fields("TranspFact").Value = IIf(IsNumeric(frmTRANSPORTEPORFACTURA.Lblcodtransporte.Caption) = True, frmTRANSPORTEPORFACTURA.Lblcodtransporte.Caption, 0)
    .Fields("chofer").Value = IIf(IsNumeric(frmTRANSPORTEPORFACTURA.lblcodchofer.Caption) = True, frmTRANSPORTEPORFACTURA.lblcodchofer.Caption, 0)
    .Fields("patente").Value = frmTRANSPORTEPORFACTURA.txtpatente.Text
    .Fields("ProvEnt").Value = Me.txtprovdeentrega.Text
    .Fields("LocEnt").Value = Me.txtlocdeentrega.Text
    .Fields("Orddecompra").Value = Me.txtordendecompra.Text
    .Fields("Nroliquidacion").Value = Me.txtnrodeliquidacion.Text
    .Fields!Nropedido = Me.txtnropedido.Text
    .Fields("flato").Value = IIf(lblflato.BorderStyle = 1, 1, 0)
    .Fields("Anulado").Value = False
    
    .Fields("Idfact").Value = Id
    
    
    .Update
End With

End Function




Private Sub txtsucufact_LostFocus()
    Me.txtsucufact.Text = Format(Me.txtsucufact.Text, "0000")
    
    
End Sub

Private Sub txtsucuremi_LostFocus()
    Me.txtsucuremi.Text = Format(Me.txtsucuremi.Text, "0000")


End Sub








Private Function aplicaremitos() As String

Dim sql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset


sql = " SELECT Nrofact.Tipo, Nrofact.Sucursal, Nrofact.Compbte, Nrofact.NroFact, Nrofact.Flato " & _
      " From Nrofact WHERE (((Nrofact.Tipo)=4)  AND ((Nrofact.Flato)=0))"



If lblflato.BorderStyle = 1 Then
    sql = " SELECT Nrofact.Tipo, Nrofact.Sucursal, Nrofact.Compbte, Nrofact.NroFact, Nrofact.Flato " & _
          " From Nrofact WHERE (((Nrofact.Tipo)=27)  AND ((Nrofact.Flato)=1))"

End If


If lblflato.BorderStyle = 1 Then
    sql = " SELECT Nrofact.Tipo, Nrofact.Sucursal, Nrofact.Compbte, Nrofact.NroFact, Nrofact.Flato " & _
          " From Nrofact WHERE (((Nrofact.Tipo)=27)  AND ((Nrofact.Flato)=1))"

End If





rs.Open sql, conn, adLockOptimistic

If (rs.EOF And rs.BOF) = False Then
    aplicaremitos = Format(rs.Fields("NroFact").Value, "00000000")
End If

rs.Close


End Function










Private Sub IMPFACTPQSC1pruebadehoja()

Dim nDesp As Long
Dim sTemp As String

Printer.PaperSize = vbPRPSA4
Printer.ScaleMode = vbCentimeters
Printer.Orientation = 1
'Printer.Font.Underline = False
'Printer.Font.Bold = False

Printer.DrawWidth = 1
Printer.Line (0, 0)-(19.5, 0)
Printer.Line (0, 0)-(0, 30)

Printer.EndDoc

End Sub






















Public Function CLIENTEPARABUSQ(nrocliente As Long)
    Dim sql As String
    Dim rs As New ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    'rs.Open sql, Conn, adLockOptimistic
    'rs.Close
    
    sql = " SELECT  *  From Clientes WHERE  Clientes.id = " & nrocliente
    rs.Open sql, conn, adLockOptimistic
    
    If (rs.BOF And rs.EOF) = False Then
        If Not ISNULL(rs.Fields("RazonSoc").Value) Then
            lblclientebusqueda.Caption = rs.Fields("RazonSoc").Value & "-" & rs.Fields("CodCli").Value
        End If
    End If
    rs.Close
End Function











Private Function busfactu()

Dim sql As String

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset


Dim fecha As Date
sql = ""
grdbusqueda.Rows = 1


If IsDate(Me.txtbuscofecha.Text) And IsDate(Me.txtbuscofechahasta.Text) Then
    If CDate(Me.txtbuscofechahasta.Text) >= CDate(Me.txtbuscofecha) Then
        sql = sql & " AND fecha Between  '" & Format(txtbuscofecha.Text, "yyyymmdd") & "' AND '" & Format(txtbuscofechahasta.Text, "yyyymmdd") & "' "
    End If

Else
    
    MsgBox " Ingresar Rango de fechas ", vbInformation, "Atención"
    MousePointer = vbNormal
    Exit Function
End If


If cmbLetra.Text <> "" Then
    sql = sql & " and letra='" & cmbLetra.Text & "'"
End If


If txtbusconrofact.Text <> "" Then
    sql = sql & " and nrocompbte='" & txtbusconrofact.Text & "'"
End If


If Me.txtbusNroSuc.Text <> "" Then
    sql = sql & " and Nrosuc='" & txtbusNroSuc.Text & "'"
End If



If Not Me.lblclientebusqueda.Caption = "" Then
    sql = sql & " and nombre='" & GetLeftCode(Me.lblclientebusqueda.Caption) & "'"
End If


If lblflato.BorderStyle = 0 Then
    sql = " Select Id, Fecha , Nrosuc , NroCompbte ,  letra ,   CondVta , Nombre , Anulado , total , Doctipo from  " & IIf(Me.CmbTipoBus.Text = "Factura", "ctacte", "Proforma") & _
          " where  tipo=1  AND flato = 0   " & IIf(sql <> "", sql, "") & "  order by  Fecha , NroCompbte "
Else
    sql = " Select  Id, Fecha , Nrosuc , NroCompbte ,   letra ,   CondVta , Nombre , Anulado , total , Doctipo from    " & IIf(Me.CmbTipoBus.Text = "Factura", "ctacte", "Proforma") & _
          " ctacte where  tipo=1   AND flato = 1    " & IIf(sql <> "", sql, "") & "  order by  Fecha , NroCompbte "
End If

    
    
rs.Open sql, conn, adLockOptimistic





If (rs.BOF And rs.EOF) = False Then
    Do While Not rs.EOF
        With grdbusqueda
            .Rows = .Rows + 1
            .TextMatrix(.Rows - 1, 0) = rs!Id
            .TextMatrix(.Rows - 1, 1) = IIf(ISNULL(rs!fecha), "", rs!fecha)
            .TextMatrix(.Rows - 1, 3) = IIf(ISNULL(rs!NroCompbte), "", IIf(Me.lblflato.BorderStyle = 0, rs!letra, "PRE") & " " & rs!Nrosuc & " - " & rs!NroCompbte)
            .TextMatrix(.Rows - 1, 4) = IIf(ISNULL(rs!CondVta), "", rs!CondVta)
            
            
            If rs!Anulado = True Then
                .TextMatrix(.Rows - 1, 2) = IIf(ISNULL(rs!Nombre), "Anulado", rs!Nombre & " - Anulado")
            Else
                .TextMatrix(.Rows - 1, 2) = IIf(ISNULL(rs!Nombre), "", rs!Nombre)
            End If
            
            
            
            If rs!Anulado = False Then
                .TextMatrix(.Rows - 1, 5) = IIf(ISNULL(rs!total), 0, rs!total)
                .TextMatrix(.Rows - 1, 5) = Format(.TextMatrix(.Rows - 1, 5), fmtNro)
            Else
                .TextMatrix(.Rows - 1, 5) = "0.00"
            End If
            
            
            
            
            If ISNULL(rs.Fields!Doctipo) Then
                .TextMatrix(.Rows - 1, 6) = "1"
            Else
                .TextMatrix(.Rows - 1, 6) = rs.Fields!Doctipo
            End If
            
            
            
            
            
            rs.MoveNext
        End With
    Loop
End If





End Function










Private Sub IMPFACTPQSC2PRESU()

Dim nDesp As Long
Dim sTemp As String


Dim Cont As Integer

Dim aux As String


Printer.PaperSize = vbPRPSA4
Printer.ScaleMode = vbCentimeters
Printer.Orientation = 1
Printer.Font.Underline = False
'Printer.Font.Bold = False

Printer.FontName = "Times New Roman"
Printer.FontSize = 10
Printer.FontBold = False

With Printer
    
    
    .CurrentY = .CurrentY + 1
    
    
    
    
    
    .CurrentX = 2.5
    sTemp = "Cliente Nro " & lblcodcliente.Caption
    Printer.Print sTemp;
    
    .CurrentX = 15
    sTemp = "Presupuesto Nro " & Me.txtnrofact.Text
    Printer.Print sTemp
    
    
    .CurrentX = 2.5
    sTemp = txtnombredecliente.Text & "  " & fechaaltaclientePre(idclientefc)
    Printer.Print sTemp;
    
    
    
    .CurrentX = 15
    sTemp = "Fecha " & Me.textfecha.Text
    Printer.Print sTemp
    
    .CurrentX = 2.5
    sTemp = "Domicilio: " & txtdomicilio.Text & " Localidad " & Textlocalidad.Text
    Printer.Print sTemp;
    
    
    .CurrentX = 15
    sTemp = "Vendedor: " & lblcodvendedor.Caption & " " & Me.lblnombrevendedor.Caption
    Printer.Print sTemp
    
    
    
    
    
    
    .CurrentY = .CurrentY + 0.8
    
    .CurrentX = 0.5
    sTemp = "CODIGO"
    Printer.Print sTemp;
    
    .CurrentX = 4.2
    sTemp = "DESCRIPCION"
    Printer.Print sTemp;
    
    .CurrentX = 11.5
    sTemp = "CANTIDAD"
    Printer.Print sTemp;
    
    .CurrentX = 13.7
    sTemp = "PRECIO UN"
    Printer.Print sTemp;
    
    .CurrentX = 16
    sTemp = "Bonif(%)"
    Printer.Print sTemp;
    
    .CurrentX = 18
    sTemp = "IMPORTE"
    Printer.Print sTemp
    
    .CurrentY = .CurrentY + 0.3
    Printer.FontSize = 9
    
    For nDesp = 1 To Me.gridDetalle.Rows - 1
        If Not gridDetalle.TextMatrix(nDesp, 3) = "" Then
            sTemp = Left$(gridDetalle.TextMatrix(nDesp, 2), 20)
            Printer.CurrentX = 0.5
            Printer.Print sTemp;
            
            sTemp = Left$(gridDetalle.TextMatrix(nDesp, 3), 40)
            Printer.CurrentX = 4.2
            Printer.Print sTemp;
            
            aux = Right("000", Len(Format(gridDetalle.TextMatrix(nDesp, 5), "##0")))
            Printer.CurrentX = 12.5 + Printer.TextWidth("000") - Printer.TextWidth(aux)
            Printer.Print Format(gridDetalle.TextMatrix(nDesp, 5), "##0");
            
            aux = Right("00,000.00", Len(Format(gridDetalle.TextMatrix(nDesp, 7), "#,##0.00")))
            Printer.CurrentX = 14 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
            Printer.Print Format(gridDetalle.TextMatrix(nDesp, 7), "#,##0.00");
            
            If CDbl(gridDetalle.TextMatrix(nDesp, 8)) > 0 Then
                sTemp = " -" & Format(gridDetalle.TextMatrix(nDesp, 8), "##0") & "%"
                Printer.CurrentX = 16
                Printer.Print sTemp;
            End If
            
            aux = Right("00,000.00", Len(Format(gridDetalle.TextMatrix(nDesp, 10), "#,##0.00")))
            Printer.CurrentX = 18 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
            Printer.Print Format(gridDetalle.TextMatrix(nDesp, 10), "#,##0.00")
            
            .CurrentY = .CurrentY + 0.15
        End If
    Next nDesp
    
    Printer.FontSize = 10
    .CurrentY = .CurrentY + 0.5
    
    aux = Right("00,000.00", Len(Format(Formdescuentototalfac.txtcantidad.Text, "#,##0.00")))
    Printer.CurrentX = 15.5 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
    Printer.Print Format(Formdescuentototalfac.txtcantidad.Text, "#,##0.00");
    
    aux = Right("00,000.00", Len(Format(Me.lbltotal.Caption, "#,##0.00")))
    Printer.CurrentX = 18 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
    Printer.Print Format(Me.lbltotal.Caption, "#,##0.00")
    
    .CurrentY = .CurrentY + 0.3
    Dim LN As Double
    LN = .CurrentY
    
    Printer.Line (0.5, .CurrentY)-(4, .CurrentY)
    Printer.Line (4.5, .CurrentY)-(8, .CurrentY)
    Printer.Line (8.5, .CurrentY)-(12, .CurrentY)
    
    .CurrentY = .CurrentY + 0.2
    
    .CurrentX = 0.6
    sTemp = "Facturó"
    Printer.Print sTemp;
    
    .CurrentX = 4.6
    sTemp = "Preparó"
    Printer.Print sTemp;
    
    
    .CurrentX = 8.6
    sTemp = "Controló"
    Printer.Print sTemp
    
    .CurrentY = .CurrentY + 0.2
    
    Printer.Line (0.5, .CurrentY)-(4, .CurrentY)
    Printer.Line (4.5, .CurrentY)-(8, .CurrentY)
    Printer.Line (8.5, .CurrentY)-(12, .CurrentY)
    
    
    Printer.Line (0.5, LN)-(0.5, .CurrentY)
    Printer.Line (4, LN)-(4, .CurrentY)
    Printer.Line (4.5, LN)-(4.5, .CurrentY)
    Printer.Line (8, LN)-(8, .CurrentY)
    Printer.Line (8.5, LN)-(8.5, .CurrentY)
    Printer.Line (12, LN)-(12, .CurrentY)
    
    
    .CurrentY = 16
    
      
    
    .CurrentX = 2.5
    sTemp = "Cliente Nro " & lblcodcliente.Caption
    Printer.Print sTemp;
    
    .CurrentX = 15
    sTemp = "Presupuesto Nro " & Me.txtnrofact.Text
    Printer.Print sTemp
    
    .CurrentX = 2.5
    sTemp = txtnombredecliente.Text & "  " & fechaaltaclientePre(idclientefc)
    Printer.Print sTemp;
    
    
    
    .CurrentX = 15
    sTemp = "Fecha " & Me.textfecha.Text
    Printer.Print sTemp
    
    .CurrentX = 2.5
    sTemp = "Domicilio: " & txtdomicilio.Text & " Localidad " & Textlocalidad.Text
    Printer.Print sTemp;
    
    
    .CurrentX = 15
    sTemp = "Vendedor: " & lblcodvendedor.Caption & " " & Me.lblnombrevendedor.Caption
    Printer.Print sTemp
    
    
    
    
    
    .CurrentY = .CurrentY + 0.8
    
    .CurrentX = 0.5
    sTemp = "CODIGO"
    Printer.Print sTemp;
    
    .CurrentX = 4.2
    sTemp = "DESCRIPCION"
    Printer.Print sTemp;
    
    .CurrentX = 11.5
    sTemp = "CANTIDAD"
    Printer.Print sTemp;
    
    .CurrentX = 13.7
    sTemp = "PRECIO UN"
    Printer.Print sTemp;
    
    .CurrentX = 16
    sTemp = "Bonif(%)"
    Printer.Print sTemp;
    
    .CurrentX = 18
    sTemp = "IMPORTE"
    Printer.Print sTemp
    
    .CurrentY = .CurrentY + 0.3
    
    Printer.FontSize = 9
    
    For nDesp = 1 To Me.gridDetalle.Rows - 1
        If Not gridDetalle.TextMatrix(nDesp, 3) = "" Then
            sTemp = Left$(gridDetalle.TextMatrix(nDesp, 2), 20)
            Printer.CurrentX = 0.5
            Printer.Print sTemp;
            
            sTemp = Left$(gridDetalle.TextMatrix(nDesp, 3), 40)
            Printer.CurrentX = 4.2
            Printer.Print sTemp;
            
            aux = Right("000", Len(Format(gridDetalle.TextMatrix(nDesp, 5), "##0")))
            Printer.CurrentX = 12.5 + Printer.TextWidth("000") - Printer.TextWidth(aux)
            Printer.Print Format(gridDetalle.TextMatrix(nDesp, 5), "##0");
            
            aux = Right("00,000.00", Len(Format(gridDetalle.TextMatrix(nDesp, 7), "#,##0.00")))
            Printer.CurrentX = 14 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
            Printer.Print Format(gridDetalle.TextMatrix(nDesp, 7), "#,##0.00");
            
            If CDbl(gridDetalle.TextMatrix(nDesp, 8)) > 0 Then
                sTemp = " -" & Format(gridDetalle.TextMatrix(nDesp, 8), "##0") & "%"
                Printer.CurrentX = 16
                Printer.Print sTemp;
            End If
            
            aux = Right("00,000.00", Len(Format(gridDetalle.TextMatrix(nDesp, 10), "#,##0.00")))
            Printer.CurrentX = 18 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
            Printer.Print Format(gridDetalle.TextMatrix(nDesp, 10), "#,##0.00")
            
            .CurrentY = .CurrentY + 0.15
        End If
    Next nDesp
    
    Printer.FontSize = 10
    .CurrentY = .CurrentY + 0.5
                
                
                
            
            
            
        
        aux = Right("00,000.00", Len(Format(Formdescuentototalfac.txtcantidad.Text, "#,##0.00")))
        Printer.CurrentX = 15.5 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
        Printer.Print Format(Formdescuentototalfac.txtcantidad.Text, "#,##0.00");
        
        
        
        
        aux = Right("00,000.00", Len(Format(Me.lbltotal.Caption, "#,##0.00")))
        Printer.CurrentX = 18 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
        Printer.Print Format(Me.lbltotal.Caption, "#,##0.00")
        
                
                
                
                
                    
                    
                    
                
                
    .CurrentY = .CurrentY + 0.3
    
    
    
    
    LN = .CurrentY
    
    Printer.Line (0.5, .CurrentY)-(4, .CurrentY)
    Printer.Line (4.5, .CurrentY)-(8, .CurrentY)
    Printer.Line (8.5, .CurrentY)-(12, .CurrentY)
    
    .CurrentY = .CurrentY + 0.2
    
    .CurrentX = 0.6
    sTemp = "Facturó"
    Printer.Print sTemp;
    
    .CurrentX = 4.6
    sTemp = "Preparó"
    Printer.Print sTemp;
    
    
    .CurrentX = 8.6
    sTemp = "Controló"
    Printer.Print sTemp
    
    
    .CurrentY = .CurrentY + 0.2
    
    
    
    Printer.Line (0.5, .CurrentY)-(4, .CurrentY)
    Printer.Line (4.5, .CurrentY)-(8, .CurrentY)
    Printer.Line (8.5, .CurrentY)-(12, .CurrentY)
    
    
    Printer.Line (0.5, LN)-(0.5, .CurrentY)
    Printer.Line (4, LN)-(4, .CurrentY)
    Printer.Line (4.5, LN)-(4.5, .CurrentY)
    Printer.Line (8, LN)-(8, .CurrentY)
    Printer.Line (8.5, LN)-(8.5, .CurrentY)
    Printer.Line (12, LN)-(12, .CurrentY)
    
    
                
                    
                
                
                
                
                
        
    .EndDoc
End With

End Sub

































Private Sub ImprimirFactLPT1prueba()
    
'Dim RetVal As Integer

Dim BL As String
Dim nMaxfila As Integer
Dim nMax As Integer
Dim nDesp As Integer
'RetVal = Shell("NET USE LPT1: \\PC1\HPDeskJe840", vbMinimizedFocus)
BL$ = "                                                                                                            "
    
Open "LPT1:" For Output As #1
    
    
    'Open "C:\Capitan.txt" For Output As #1
    
    'Print #1, String(1, " ");
    'Print #1, String(120, "_")
    'Print #1, Spc(100); "FACTURA Nro " & "0001-" & FormFac.EtiNroFact.Caption
    'Left((FormFac.TextLocal.Text & "  " & FormFac.TextCodigoPos.Text + BL$), 74);
    'Print #1, Spc(4); Left((FormFac.TextDomic.Text + BL$), 74);
    
    ' Si se especifica 1 como el segundo argumento, la aplicación se
' ejecuta normalmente y recibe el enfoque.

'RetVal = Shell("C:\WINDOWS\CALC.EXE", 1)   ' Ejecuta Calculadora.



'RetVal = Shell("NET USE LPT1: \\pca\MagicPDF")



'Print #1, "1234567891011121314151617181920212223242526272829303132333435363738394041424344"

'Print #1, ""
'Print #1, ""
'Print #1, ""
'Print #1, ""
'Print #1, ""
'Print #1, ""
'Print #1, ""
'Print #1, ""
'Print #1, ""
'Print #1, ""
'Print #1, ""

'Print #1, "1234567891011121314151617181920212223242526272829303132333435363738394041424344"




For nMax = 1 To 65
    
    Print #1, Spc(20); nMax

Next nMax
  

Close #1
    

End Sub







'Const fmtNro = "####,##0.00"








































Private Sub lblflato_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)
lblflato.Caption = "*"
End Sub




Private Sub Form_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)
lblflato.Caption = ""
End Sub

Private Sub IMPFACTPQSC2PRESUENUNAHOJA()

Dim nDesp As Long
Dim sTemp As String
Dim Cont As Integer
Dim aux As String
Printer.PaperSize = vbPRPSA4
Printer.ScaleMode = vbCentimeters
Printer.Orientation = 1
Printer.Font.Underline = False
'Printer.Font.Bold = False

Printer.FontName = "Times New Roman"
Printer.FontSize = 11
Printer.FontBold = False

With Printer

    
    
    .CurrentY = .CurrentY + 1
    
    
    
    
    
    .CurrentX = 2.5
    sTemp = "Cliente Nro " & lblcodcliente.Caption
    Printer.Print sTemp;
    
    .CurrentX = 15
    sTemp = "Presupuesto Nro " & Me.txtnrofact.Text
    Printer.Print sTemp
    
    
    .CurrentX = 2.5
    sTemp = txtnombredecliente.Text & "  " & fechaaltaclientePre(idclientefc)
    Printer.Print sTemp;
    
    
    
    .CurrentX = 15
    sTemp = "Fecha " & Me.textfecha.Text
    Printer.Print sTemp
    
    .CurrentX = 2.5
    sTemp = "Domicilio: " & txtdomicilio.Text & " Localidad " & Textlocalidad.Text
    Printer.Print sTemp;
    
    
    .CurrentX = 15
    sTemp = "Vendedor: " & lblcodvendedor.Caption & " " & Me.lblnombrevendedor.Caption
    Printer.Print sTemp
    
    
    
    
    
    
    .CurrentY = .CurrentY + 0.8
    
    .CurrentX = 0.5
    sTemp = "CODIGO"
    Printer.Print sTemp;
    
    .CurrentX = 4.2
    sTemp = "DESCRIPCION"
    Printer.Print sTemp;
    
    .CurrentX = 11.5
    sTemp = "CANTIDAD"
    Printer.Print sTemp;
    
    .CurrentX = 13.7
    sTemp = "PRECIO UN"
    Printer.Print sTemp;
    
    .CurrentX = 16
    sTemp = "Bonif(%)"
    Printer.Print sTemp;
    
    .CurrentX = 18
    sTemp = "IMPORTE"
    Printer.Print sTemp
    
    .CurrentY = .CurrentY + 0.3
    Printer.FontSize = 9
    
    For nDesp = 1 To Me.gridDetalle.Rows - 1
        If Not gridDetalle.TextMatrix(nDesp, 3) = "" Then
            sTemp = Left$(gridDetalle.TextMatrix(nDesp, 2), 20)
            Printer.CurrentX = 0.5
            Printer.Print sTemp;
            
            sTemp = Left$(gridDetalle.TextMatrix(nDesp, 3), 40)
            Printer.CurrentX = 4.2
            Printer.Print sTemp;
            
            aux = Right("000", Len(Format(gridDetalle.TextMatrix(nDesp, 5), "##0")))
            Printer.CurrentX = 12.5 + Printer.TextWidth("000") - Printer.TextWidth(aux)
            Printer.Print Format(gridDetalle.TextMatrix(nDesp, 5), "##0");
            
            aux = Right("00,000.00", Len(Format(gridDetalle.TextMatrix(nDesp, 7), "#,##0.00")))
            Printer.CurrentX = 14 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
            Printer.Print Format(gridDetalle.TextMatrix(nDesp, 7), "#,##0.00");
            
            If CDbl(gridDetalle.TextMatrix(nDesp, 8)) > 0 Then
                sTemp = " -" & Format(gridDetalle.TextMatrix(nDesp, 8), "##0") & "%"
                Printer.CurrentX = 16
                Printer.Print sTemp;
            End If
            
            aux = Right("00,000.00", Len(Format(gridDetalle.TextMatrix(nDesp, 10), "#,##0.00")))
            Printer.CurrentX = 18 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
            Printer.Print Format(gridDetalle.TextMatrix(nDesp, 10), "#,##0.00")
            
            .CurrentY = .CurrentY + 0.15
        End If
    Next nDesp
    
    Printer.FontSize = 10
    .CurrentY = .CurrentY + 0.5
    
    aux = Right("00,000.00", Len(Format(Formdescuentototalfac.txtcantidad.Text, "#,##0.00")))
    Printer.CurrentX = 15.5 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
    Printer.Print Format(Formdescuentototalfac.txtcantidad.Text, "#,##0.00");
    
    aux = Right("00,000.00", Len(Format(Me.lbltotal.Caption, "#,##0.00")))
    Printer.CurrentX = 18 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
    Printer.Print Format(Me.lbltotal.Caption, "#,##0.00")
    
    .CurrentY = .CurrentY + 0.3
    Dim LN As Double
    LN = .CurrentY
    
    Printer.Line (0.5, .CurrentY)-(4, .CurrentY)
    Printer.Line (4.5, .CurrentY)-(8, .CurrentY)
    Printer.Line (8.5, .CurrentY)-(12, .CurrentY)
    
    .CurrentY = .CurrentY + 0.2
    
    .CurrentX = 0.6
    sTemp = "Facturó"
    Printer.Print sTemp;
    
    .CurrentX = 4.6
    sTemp = "Preparó"
    Printer.Print sTemp;
    
    
    .CurrentX = 8.6
    sTemp = "Controló"
    Printer.Print sTemp
    
    .CurrentY = .CurrentY + 0.2
    
    Printer.Line (0.5, .CurrentY)-(4, .CurrentY)
    Printer.Line (4.5, .CurrentY)-(8, .CurrentY)
    Printer.Line (8.5, .CurrentY)-(12, .CurrentY)
    
    
    Printer.Line (0.5, LN)-(0.5, .CurrentY)
    Printer.Line (4, LN)-(4, .CurrentY)
    Printer.Line (4.5, LN)-(4.5, .CurrentY)
    Printer.Line (8, LN)-(8, .CurrentY)
    Printer.Line (8.5, LN)-(8.5, .CurrentY)
    Printer.Line (12, LN)-(12, .CurrentY)



    .EndDoc
End With

End Sub

























Private Function fccargotipos()

Dim sql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset
sql = " SELECT Codigo, Descripcion From Tipodeproductos ORDER BY  Descripcion "
rs.Open sql, conn, adLockOptimistic
If (rs.BOF And rs.EOF) = False Then
    rs.MoveFirst
    
    With Me.Combofamilia
        .Clear
        Do While Not rs.EOF
            .AddItem rs.Fields!descripcion
            .ItemData(.ListCount - 1) = rs.Fields!codigo
            rs.MoveNext
        Loop
    End With
End If
rs.Close

End Function

Private Function fechaaltaclientePre(n As Long) As String

Dim sql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

sql = " SELECT  *  From Clientes WHERE  id = " & n
rs.Open sql, conn, adOpenStatic, adLockOptimistic
If (rs.BOF And rs.EOF) = False Then
    fechaaltaclientePre = "(" & Format(rs.Fields!FIngreso, "MM/YYYY") & ")"
End If
rs.Close

End Function


Private Function deudacantidaddedias(n As Long)

Dim sql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset
    
    
lblcantDeudaendias.Caption = ""
    
    
sql = " SELECT Ctacte.IDcliente, Ctacte.Tipo, Sum(Factxreci.Pagado) AS SumaDePagado, Ctacte.Fecha, Ctacte.Total, Ctacte.Nrosuc, Ctacte.NroCompbte, Ctacte.Anulado, Ctacte.flato, Ctacte.Autorizado " & _
      " FROM Ctacte LEFT JOIN Factxreci ON Ctacte.id = Factxreci.Idcompbte " & _
      " GROUP BY Ctacte.IDcliente, Ctacte.Tipo, Ctacte.Fecha, Ctacte.Total, Ctacte.Nrosuc, Ctacte.NroCompbte, Ctacte.Anulado, Ctacte.flato, Ctacte.Autorizado " & _
      " Having (((Ctacte.idcliente) = " & n & " ) And ((Ctacte.Tipo) = 1 Or (Ctacte.Tipo) = 2) And ((Sum(FactXReci.pagado)) Is Null Or (Sum(FactXReci.pagado)) < [Ctacte].[total]) And ((Ctacte.Anulado) = 0 ) And ((Ctacte.flato) = 0) And ((Ctacte.Autorizado) =  1)) Or (((Ctacte.idcliente) =   " & n & "  ) And ((Ctacte.Tipo) = 1 Or (Ctacte.Tipo) = 2) And ((Sum(FactXReci.pagado)) Is Null Or (Sum(FactXReci.pagado)) < [Ctacte].[total]) And ((Ctacte.Anulado) =  0 ) And ((Ctacte.flato) = 1))  " & _
      " ORDER BY Ctacte.Fecha "


rs.Open sql, conn, adOpenStatic, adLockOptimistic

If (rs.BOF And rs.EOF) = False Then
    rs.MoveFirst
    lblcantDeudaendias.Caption = DateDiff("d", Format(rs.Fields!fecha, "DD/MM/YYYY"), Format(Date, "DD/MM/YYYY")) & " Dias "

End If

rs.Close



lbldeudacte.Caption = Format(0, fmtIMPORTE2)


sql = " SELECT Ctacte.IDcliente, Sum(IIf([ctacte].[tipo]=3 Or [ctacte].[tipo]=7,[ctacte].[total]*-1,[ctacte].[total])) AS TT " & _
      " From Ctacte " & _
      " Where (((Ctacte.Tipo) = 1 Or (Ctacte.Tipo) = 2 Or (Ctacte.Tipo) = 3) And ((Ctacte.Anulado) = 0 ) And ((Ctacte.flato) = 0) And ((Ctacte.Autorizado) = 1 )) Or (((Ctacte.Tipo) = 1 Or (Ctacte.Tipo) = 2 Or (Ctacte.Tipo) = 3 Or (Ctacte.Tipo) = 7) And ((Ctacte.Anulado) =  0  ) And ((Ctacte.flato) = 1)) Or (((Ctacte.Tipo) = 7) And ((Ctacte.Anulado) = 0 ) And ((Ctacte.flato) = 0)) " & _
      " GROUP BY Ctacte.IDcliente " & _
      " HAVING (((Ctacte.IDcliente)=   " & n & "   )) OR (((Ctacte.IDcliente)=  " & n & "    )) OR (((Ctacte.IDcliente)=  " & n & " )) "

rs.Open sql, conn, adOpenStatic, adLockOptimistic
If (rs.BOF And rs.EOF) = False Then
    lbldeudacte.Caption = Format(rs.Fields!tt, fmtIMPORTE2)
End If
rs.Close

If Me.lbldeudacte.Caption > 0 Then
    lbldeudacte.BackColor = &H8080FF
Else
    lbldeudacte.BackColor = &H80FF80
End If

End Function


Private Function Importecero() As Boolean

Dim i As Integer
Dim sMsg As String

sMsg = ""
Importecero = False

For i = 1 To Me.gridDetalle.Rows - 1
    If IsNumeric(gridDetalle.TextMatrix(i, 0)) And IsNumeric(gridDetalle.TextMatrix(i, 10)) Then
        If CDbl(gridDetalle.TextMatrix(i, 0)) > 0 Then
            If CDbl(gridDetalle.TextMatrix(i, 10)) = 0 Then
                sMsg = sMsg & Chr(13) & gridDetalle.TextMatrix(i, 2) & " " & gridDetalle.TextMatrix(i, 3)
            End If
        End If
    End If
Next i


If sMsg <> "" Then
    If MsgBox("Los siguiente articulos tiene importe 0, Continua...?? " & Chr(13) & sMsg, vbYesNo + vbQuestion, "Atención") = vbYes Then
        Importecero = False
    Else
        Importecero = True
    End If
End If

End Function


Private Function masde3impagas(n As Long)
    
Dim sql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset
    
ImpagoMASde3 = False

sql = " SELECT Ctacte.IDcliente, Ctacte.Tipo, Ctacte.Total, Sum(Factxreci.Pagado) AS Pagado, Ctacte.flato, Ctacte.Nrosuc, Ctacte.NroCompbte, Ctacte.Autorizado " & _
      " FROM Ctacte LEFT JOIN Factxreci ON Ctacte.id = Factxreci.Idcompbte " & _
      " GROUP BY Ctacte.IDcliente, Ctacte.Tipo, Ctacte.Total, Ctacte.flato, Ctacte.Nrosuc, Ctacte.NroCompbte, Ctacte.Autorizado " & _
      " HAVING (((Ctacte.IDcliente)= " & n & ") AND ((Ctacte.Tipo)=1 Or (Ctacte.Tipo)=2) AND ((Sum(Factxreci.Pagado)) Is Null Or (Sum(Factxreci.Pagado))<[ctacte].[total]-0.009) AND ((Ctacte.flato)=0) AND ((Ctacte.Autorizado)= 1  )) OR (((Ctacte.IDcliente)=2817) AND ((Ctacte.Tipo)=1 Or (Ctacte.Tipo)=2) AND ((Sum(Factxreci.Pagado)) Is Null Or (Sum(Factxreci.Pagado))<[ctacte].[total]-0.009) AND ((Ctacte.flato)=1)) "


rs.Open sql, conn, adOpenStatic, adLockOptimistic

If (rs.BOF And rs.EOF) = False Then
    rs.MoveFirst
    rs.MoveLast
    
    If rs.RecordCount >= 3 Then
        ImpagoMASde3 = True
        
        'BtnSiguiente.Enabled = False
        'SSTab1.TabEnabled(1) = False
        'btnguardar.Enabled = False
    Else
        ImpagoMASde3 = False
        
        'BtnSiguiente.Enabled = True
        'SSTab1.TabEnabled(1) = True
        'btnguardar.Enabled = True
    End If
End If



rs.Close

End Function



Private Function CargocombosBusqueda()
    With CmbTipoBus
        .AddItem "Factura"
        .AddItem "Proforma"
        .ListIndex = 0
    End With
End Function



Private Sub ArchivarDatos()

MousePointer = vbHourglass

Dim cmd As New ADODB.Command

' =====================================================
' Calculos previos (el IIf de VB6 evalua los DOS lados,
' por eso no se puede usar CDbl dentro de un IIf)
' =====================================================
Dim dblTotal As Double
Dim dblNoGrav As Double
Dim dblIVA21 As Double
Dim dblIVA105 As Double

dblTotal = CDbl(lbltotal.Caption)
dblNoGrav = CDbl(lblNOGravado.Caption)
dblIVA21 = CDbl(lbliva21.Caption)
dblIVA105 = CDbl(lbliva105.Caption)

If Me.lblflato.BorderStyle = 1 Then
    dblIVA21 = Tot21flato1
    dblIVA105 = Tot105flato1
End If

If Me.TextLetra.Text = "B" Then
    If BIVA105 Then
        dblIVA105 = dblTotal - ((dblTotal - dblNoGrav) / 1.105)
    End If
End If

If CmbNroSuc.ListIndex > 0 Then
    txtnrofact.Text = aplicaNrosegunivaenfactura
End If

With cmd

    Set .ActiveConnection = conn

    .CommandType = adCmdStoredProc
    .CommandText = "sp_Factura_CrearCabecera"

    ' ===== El orden de estos parametros DEBE ser el mismo que el del SP =====
    .Parameters.Append .CreateParameter("@Fecha", adDate, adParamInput, , CDate(textfecha.Text))
    .Parameters.Append .CreateParameter("@Letra", adVarChar, adParamInput, 1, TextLetra.Text)
    .Parameters.Append .CreateParameter("@Flato", adInteger, adParamInput, , lblflato.BorderStyle)
    .Parameters.Append .CreateParameter("@NroSuc", adVarChar, adParamInput, 50, txtsucufact.Text)
    .Parameters.Append .CreateParameter("@NroCompte", adVarChar, adParamInput, 50, txtnrofact.Text)
    
    
    .Parameters.Append .CreateParameter("@IDCliente", adInteger, adParamInput, , idclientefc)
    .Parameters.Append .CreateParameter("@Codigo", adInteger, adParamInput, , Val(lblcodcliente.Caption))
    .Parameters.Append .CreateParameter("@Nombre", adVarChar, adParamInput, 100, txtnombredecliente.Text)

    .Parameters.Append .CreateParameter("@Domicilio", adVarChar, adParamInput, 50, IIf(txtdomicilio.Text = "", "", txtdomicilio.Text))
    .Parameters.Append .CreateParameter("@Localidad", adVarChar, adParamInput, 30, IIf(Textlocalidad.Text = "", "", Textlocalidad.Text))
    .Parameters.Append .CreateParameter("@CodigoPos", adInteger, adParamInput, , NumSeguro(Me.TextCodigoPos.Text))
    .Parameters.Append .CreateParameter("@Provincia", adVarChar, adParamInput, 50, IIf(Me.TextProvin.Text = "", "", TextProvin.Text))
    .Parameters.Append .CreateParameter("@NroCuit", adVarChar, adParamInput, 50, IIf(TextCuit.Text = "", "0", TextCuit.Text))
    .Parameters.Append .CreateParameter("@CondIva", adVarChar, adParamInput, 50, IIf(ComboIva.Text = "", "", ComboIva.Text))
    .Parameters.Append .CreateParameter("@Teleffact", adVarChar, adParamInput, 50, IIf(Texttelefono.Text = "", "", Texttelefono.Text))
    .Parameters.Append .CreateParameter("@CondVta", adVarChar, adParamInput, 50, ComboCondVta.Text)
    .Parameters.Append .CreateParameter("@NomTarj", adVarChar, adParamInput, 50, ComboNomTarj.Text)
    .Parameters.Append .CreateParameter("@NroTarj", adVarChar, adParamInput, 50, TextNroTarj.Text)
    .Parameters.Append .CreateParameter("@Cuotas", adInteger, adParamInput, , NumSeguro(ComboCuotas.Text))
    .Parameters.Append .CreateParameter("@CondPago", adVarChar, adParamInput, 50, ComboCondPago.Text)
    .Parameters.Append .CreateParameter("@LugEnt", adVarChar, adParamInput, 50, TextEntrega.Text)

    .Parameters.Append .CreateParameter("@total", adDouble, adParamInput, , dblTotal)
    .Parameters.Append .CreateParameter("@Neto2desc", adDouble, adParamInput, , CDbl(lblSubTotal1.Caption))
    .Parameters.Append .CreateParameter("@neto", adDouble, adParamInput, , CDbl(lblSubtotal2.Caption))
    .Parameters.Append .CreateParameter("@IVA21", adDouble, adParamInput, , dblIVA21)
    .Parameters.Append .CreateParameter("@IVA105", adDouble, adParamInput, , dblIVA105)
    .Parameters.Append .CreateParameter("@Descuento", adDouble, adParamInput, , CDbl(lblDescuento.Caption))
    .Parameters.Append .CreateParameter("@RetenIBR", adDouble, adParamInput, , CDbl(lblPERCP.Caption))
    .Parameters.Append .CreateParameter("@NetoNoGrav", adDouble, adParamInput, , dblNoGrav)
    .Parameters.Append .CreateParameter("@valorDesc", adDouble, adParamInput, , NumSeguro(Formdescuentototalfac.txtcantidad.Text))
    .Parameters.Append .CreateParameter("@TasaIB", adDouble, adParamInput, , CDbl(Lblvalortasaiibb.Caption))
    .Parameters.Append .CreateParameter("@ImpReci", adDouble, adParamInput, , 0)

    .Parameters.Append .CreateParameter("@Bultos", adInteger, adParamInput, , NumSeguro(FormOTROSDATOSFACTREMITO.TextBultos.Text))
    .Parameters.Append .CreateParameter("@Observ", adVarChar, adParamInput, 200, IIf(FormOTROSDATOSFACTREMITO.txtobservaciones.Text = "", "", FormOTROSDATOSFACTREMITO.txtobservaciones.Text))
    .Parameters.Append .CreateParameter("@ob2", adVarChar, adParamInput, 200, IIf(FormOTROSDATOSFACTREMITO.txtobservaciones2.Text = "", "", FormOTROSDATOSFACTREMITO.txtobservaciones2.Text))
    .Parameters.Append .CreateParameter("@ob3", adVarChar, adParamInput, 200, IIf(FormOTROSDATOSFACTREMITO.txtobservaciones3.Text = "", "", FormOTROSDATOSFACTREMITO.txtobservaciones3.Text))
    .Parameters.Append .CreateParameter("@ValorAsegurado", adDouble, adParamInput, , NumSeguro(FormOTROSDATOSFACTREMITO.txtvalorseguro.Text))
    .Parameters.Append .CreateParameter("@Kilos", adDouble, adParamInput, , NumSeguro(FormOTROSDATOSFACTREMITO.txtkilos.Text))
    .Parameters.Append .CreateParameter("@Tipo", adInteger, adParamInput, , 1)
    .Parameters.Append .CreateParameter("@VendFact", adInteger, adParamInput, , IIf(IsNumeric(Me.lblcodvendedor.Caption) = True, Me.lblcodvendedor.Caption, 0))
    .Parameters.Append .CreateParameter("@TranspFact", adInteger, adParamInput, , IIf(IsNumeric(frmTRANSPORTEPORFACTURA.Lblcodtransporte.Caption) = True, frmTRANSPORTEPORFACTURA.Lblcodtransporte.Caption, 0))
    .Parameters.Append .CreateParameter("@chofer", adInteger, adParamInput, , IIf(IsNumeric(frmTRANSPORTEPORFACTURA.lblcodchofer.Caption) = True, frmTRANSPORTEPORFACTURA.lblcodchofer.Caption, 0))
    .Parameters.Append .CreateParameter("@patente", adVarChar, adParamInput, 50, frmTRANSPORTEPORFACTURA.txtpatente.Text)
    .Parameters.Append .CreateParameter("@ProvEnt", adVarChar, adParamInput, 50, Me.txtprovdeentrega.Text)
    .Parameters.Append .CreateParameter("@LocEnt", adVarChar, adParamInput, 50, Me.txtlocdeentrega.Text)
    .Parameters.Append .CreateParameter("@Orddecompra", adVarChar, adParamInput, 20, Me.txtordendecompra.Text)
    .Parameters.Append .CreateParameter("@Nroliquidacion", adVarChar, adParamInput, 20, Me.txtnrodeliquidacion.Text)
    .Parameters.Append .CreateParameter("@Nropedido", adVarChar, adParamInput, 20, Me.txtnropedido.Text)
    .Parameters.Append .CreateParameter("@Anulado", adInteger, adParamInput, , 0)
    
    Dim tfc As Integer
    If Me.Chckproductos.Value = 1 And Me.ChckServicios.Value = 1 Then
        tfc = 3
    ElseIf Me.Chckproductos.Value = 1 And Me.ChckServicios.Value = 0 Then
        tfc = 1
    ElseIf Me.Chckproductos.Value = 0 And Me.ChckServicios.Value = 1 Then
        tfc = 2
    End If
    .Parameters.Append .CreateParameter("@TipofactPS", adInteger, adParamInput, , tfc)
    .Parameters.Append .CreateParameter("@FServDesde", adDate, adParamInput, , CDate(DTPservdesde.Value))
    .Parameters.Append .CreateParameter("@FSerHasta", adDate, adParamInput, , CDate(DTPservHasta.Value))
    .Parameters.Append .CreateParameter("@FVtodepago", adDate, adParamInput, , CDate(DTPVtodepago.Value))
    
    .Parameters.Append .CreateParameter("@Efectivo", adDouble, adParamInput, , IIf(ComboCondVta.Text = "Efectivo", dblTotal, 0))
    .Parameters.Append .CreateParameter("@AsocTipo", adVarChar, adParamInput, 5, Null)
    .Parameters.Append .CreateParameter("@AsocNroSuc", adVarChar, adParamInput, 8, Null)
    .Parameters.Append .CreateParameter("@AsocNrocpte", adVarChar, adParamInput, 50, Null)
    .Parameters.Append .CreateParameter("@ModifId", adInteger, adParamInput, , IIf(modif = True, idcomprobante, 0))
    
    .Parameters.Append .CreateParameter("@IdComprobante", adInteger, adParamOutput)
    .Parameters.Append .CreateParameter("@NroComprobante", adVarChar, adParamOutput, 20)

    .Execute , , adExecuteNoRecords

    idcomprobante = .Parameters("@IdComprobante").Value
    txtnrofact.Text = .Parameters("@NroComprobante").Value

End With


Call ArtXFact(idcomprobante)

If lblflato.BorderStyle = 0 Then
    If cmbTipo.Text = "Factura/Remito" Then
        'Call cargoremito(idcomprobante)
        'Call stock(Idremito)
        'Call Proximoremito
    ElseIf cmbTipo.Text = "Factura" Then
        'Call detalleRemiXfact(idcomprobante)
        Call stock(idcomprobante)
    End If
Else
    Call stock(idcomprobante)
End If
MousePointer = vbNormal

End Sub

' =====================================================
' Helper: convierte un texto numerico en Double seguro
' (IIf evalua ambos lados; CDbl("") tira error 13)
' Devuelve 0 si el texto esta vacio o no es numerico
' =====================================================
Private Function NumSeguro(ByVal v As Variant) As Double
    NumSeguro = 0
    If IsNumeric(v) Then NumSeguro = CDbl(v)
End Function



Private Function ValidarTipo() As Boolean

    ValidarTipo = (Chckproductos.Value = 1 Or _
                   ChckServicios.Value = 1)

End Function


Private Sub Chckproductos_Click()

    If Chckproductos.Value = 1 Then
        ChckServicios.Value = 0
    Else
        'Evita que queden ambos desmarcados
        If ChckServicios.Value = 0 Then
            Chckproductos.Value = 1
        End If
    End If

End Sub

Private Sub ChckServicios_Click()

    If ChckServicios.Value = 1 Then
        Chckproductos.Value = 0
    Else
        'Evita que queden ambos desmarcados
        If Chckproductos.Value = 0 Then
            ChckServicios.Value = 1
        End If
    End If

End Sub




Private Sub CargarNroSUCXUsuarioPuesto()
Dim rs As New ADODB.Recordset
Dim conn As ADODB.Connection
Dim sql As String
Dim i As Integer

   Set conn = New ADODB.Connection
   conn.ConnectionString = Connect
   conn.Open
   
   
   CmbNroSuc.Clear
   CmbNroSuc.AddItem "(Otro)"
   CmbNroSuc.ItemData(CmbNroSuc.NewIndex) = 0

   sql = " Select  n.sucursal , n.Id  " & _
        "  From pass as u " & _
        "  Inner join PuestosVentaXComprobantes as  p  ON p.IdPuesto = u.IdPuesto " & _
        "  Inner Join Nrofact as n ON n.Tipo = p.Tipo and n.Flato = p.Flato " & _
        "  Where u.IdUser  = " & nIdGLOBAL_ActualUser & _
        "  AND p.Tipo = 1 AND p.Flato = " & Me.lblflato.BorderStyle
    
    
    'Set RsDest = Db.OpenRecordset("SELECT IdDestino, Descripcion FROM TDestinosGraTorta ORDER BY Descripcion", dbOpenSnapshot)
    
    rs.Open sql, conn, adOpenStatic, adLockOptimistic
    Do While Not rs.EOF
        CmbNroSuc.AddItem IIf(ISNULL(rs!sucursal), "", rs!sucursal)
        CmbNroSuc.ItemData(CmbNroSuc.NewIndex) = rs!Id
        i = i + 1
        rs.MoveNext
    Loop
    rs.Close
    conn.Close

If i = 1 Then
    CmbNroSuc.ListIndex = 1
    txtsucufact.Text = CmbNroSuc.Text
 ElseIf i > 1 Then
    txtnrofact.Text = ""
    txtsucufact.Text = ""
ElseIf i < 1 Then
    CmbNroSuc.ListIndex = 0
    txtnrofact.Text = ""
    txtsucufact.Text = ""
End If


End Sub





Private Sub CrgoCmbNroSuc(letra As String, suc As Integer, f As Integer)

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim sql As String
Dim i As Integer

sql = " Select * from NroFact where tipo = " & IIf(letra = "A", 1, 6) & " AND sucursal = " & suc & " AND flato = " & Me.lblflato.BorderStyle

rs.Open sql, conn, adLockOptimistic

If (rs.BOF And rs.EOF) Then
    Me.CmbNroSuc.ListIndex = 0  '(Otro)
End If

End Sub




