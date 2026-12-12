VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FormNOTASDEDEBITO 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "N O T A  D E  D E B I T O "
   ClientHeight    =   8475
   ClientLeft      =   6300
   ClientTop       =   2820
   ClientWidth     =   11685
   Icon            =   "FormNOTASDEDEBITO.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8475
   ScaleWidth      =   11685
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
      Left            =   4320
      Picture         =   "FormNOTASDEDEBITO.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   7560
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
      Left            =   3120
      Picture         =   "FormNOTASDEDEBITO.frx":058C
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   7560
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
      Left            =   5520
      Picture         =   "FormNOTASDEDEBITO.frx":0B16
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   7560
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
      Picture         =   "FormNOTASDEDEBITO.frx":0F58
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   7560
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
      Left            =   6720
      Picture         =   "FormNOTASDEDEBITO.frx":14E2
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   7560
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
      Left            =   7920
      Picture         =   "FormNOTASDEDEBITO.frx":162C
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   7560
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
      Left            =   10180
      Picture         =   "FormNOTASDEDEBITO.frx":1DFA
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   7560
      Width           =   1170
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   7335
      Left            =   120
      TabIndex        =   7
      Top             =   120
      Width           =   11235
      _ExtentX        =   19817
      _ExtentY        =   12938
      _Version        =   393216
      Style           =   1
      TabHeight       =   520
      TabCaption(0)   =   "Datos de cliente"
      TabPicture(0)   =   "FormNOTASDEDEBITO.frx":1F44
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Label29"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Label33"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Frameencabezado"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Framecliente"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Frame1"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "txttasaiibb"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "BtnSiguiente"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "fracompteasoc"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).ControlCount=   8
      TabCaption(1)   =   "Detalle"
      TabPicture(1)   =   "FormNOTASDEDEBITO.frx":1F60
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "ComboCondVta"
      Tab(1).Control(1)=   "btncarteracheques"
      Tab(1).Control(2)=   "btaningtasa"
      Tab(1).Control(3)=   "TextNroTarj"
      Tab(1).Control(4)=   "ComboCuotas"
      Tab(1).Control(5)=   "ComboNomTarj"
      Tab(1).Control(6)=   "Command1"
      Tab(1).Control(7)=   "btnquitaritem"
      Tab(1).Control(8)=   "btnquitartodo"
      Tab(1).Control(9)=   "btndescuentoaltotal"
      Tab(1).Control(10)=   "txtbusquedaxcodigo"
      Tab(1).Control(11)=   "gridDetalle"
      Tab(1).Control(12)=   "Label25"
      Tab(1).Control(13)=   "Lblvalortasaiibb"
      Tab(1).Control(14)=   "Label18"
      Tab(1).Control(15)=   "Label19"
      Tab(1).Control(16)=   "Label20"
      Tab(1).Control(17)=   "lblNetoNoGravado"
      Tab(1).Control(18)=   "lblPERCP"
      Tab(1).Control(19)=   "Label9"
      Tab(1).Control(20)=   "Label13"
      Tab(1).Control(21)=   "lblDescuento"
      Tab(1).Control(22)=   "Label21"
      Tab(1).Control(23)=   "Label22"
      Tab(1).Control(24)=   "Label24"
      Tab(1).Control(25)=   "Label26"
      Tab(1).Control(26)=   "lblTotal"
      Tab(1).Control(27)=   "lblIva21"
      Tab(1).Control(28)=   "lblIva105"
      Tab(1).Control(29)=   "lblSubTotal1"
      Tab(1).Control(30)=   "lblSubtotal2"
      Tab(1).Control(31)=   "Label17"
      Tab(1).ControlCount=   32
      TabCaption(2)   =   "Busqueda"
      TabPicture(2)   =   "FormNOTASDEDEBITO.frx":1F7C
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "grdbusqueda"
      Tab(2).Control(1)=   "Frame3"
      Tab(2).ControlCount=   2
      Begin VB.ComboBox ComboCondVta 
         Height          =   315
         Left            =   -74880
         TabIndex        =   110
         Top             =   4800
         Width           =   2415
      End
      Begin VB.Frame fracompteasoc 
         Caption         =   "Comprobante Asociado a la Nota de Debito"
         Height          =   735
         Left            =   360
         TabIndex        =   95
         Top             =   4320
         Width           =   3975
         Begin VB.ComboBox cmbDATipoDoc 
            Height          =   315
            Left            =   120
            Style           =   2  'Dropdown List
            TabIndex        =   98
            Top             =   360
            Width           =   855
         End
         Begin VB.TextBox txtDAPvta 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   1560
            TabIndex        =   97
            Top             =   360
            Width           =   615
         End
         Begin VB.TextBox txtDANroComprobante 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   2160
            TabIndex        =   96
            Top             =   360
            Width           =   975
         End
      End
      Begin VB.CommandButton btncarteracheques 
         Caption         =   "Cartera de cheques"
         Height          =   315
         Left            =   -69840
         Picture         =   "FormNOTASDEDEBITO.frx":1F98
         TabIndex        =   92
         ToolTipText     =   "Quitar item seleccionado"
         Top             =   4440
         Width           =   1935
      End
      Begin VB.CommandButton btaningtasa 
         Caption         =   "Tasa IIBB"
         Height          =   315
         Left            =   -70800
         Picture         =   "FormNOTASDEDEBITO.frx":25F6
         TabIndex        =   89
         ToolTipText     =   "Quitar item seleccionado"
         Top             =   4440
         Width           =   975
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
         Left            =   9480
         TabIndex        =   88
         Top             =   4440
         Width           =   1335
      End
      Begin VB.TextBox TextNroTarj 
         Enabled         =   0   'False
         Height          =   315
         Left            =   -72720
         TabIndex        =   84
         Top             =   8880
         Width           =   1575
      End
      Begin VB.ComboBox ComboCuotas 
         Enabled         =   0   'False
         Height          =   315
         Left            =   -71160
         Style           =   2  'Dropdown List
         TabIndex        =   83
         Top             =   8880
         Width           =   735
      End
      Begin VB.ComboBox ComboNomTarj 
         Enabled         =   0   'False
         Height          =   315
         Left            =   -74280
         Style           =   2  'Dropdown List
         TabIndex        =   82
         Top             =   8880
         Width           =   1575
      End
      Begin VB.TextBox txttasaiibb 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   1530
         TabIndex        =   62
         Text            =   "0.00"
         Top             =   5760
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.CommandButton Command1 
         Caption         =   "Buscar"
         Height          =   315
         Left            =   -73320
         Picture         =   "FormNOTASDEDEBITO.frx":2C54
         TabIndex        =   61
         ToolTipText     =   "Quitar item seleccionado"
         Top             =   4440
         Width           =   855
      End
      Begin VB.Frame Frame1 
         Height          =   855
         Left            =   13680
         TabIndex        =   51
         Top             =   2280
         Width           =   975
         Begin VB.TextBox txtprovdeentrega 
            Height          =   315
            Left            =   1440
            TabIndex        =   54
            Top             =   480
            Width           =   2775
         End
         Begin VB.TextBox txtlocdeentrega 
            Height          =   315
            Left            =   6000
            TabIndex        =   53
            Top             =   120
            Width           =   3135
         End
         Begin VB.TextBox TextEntrega 
            Height          =   315
            Left            =   1440
            TabIndex        =   52
            Top             =   120
            Width           =   2775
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
            Left            =   -50
            TabIndex        =   60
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
            TabIndex        =   59
            Top             =   120
            Width           =   450
         End
         Begin VB.Label lblnombrevendedor 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   6720
            TabIndex        =   58
            Top             =   480
            Width           =   2400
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
            TabIndex        =   57
            Top             =   480
            Width           =   1260
         End
         Begin VB.Label lblcodvendedor 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   6015
            TabIndex        =   56
            Top             =   480
            Width           =   720
         End
         Begin VB.Label Label15 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Lug.de Ent.:"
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
            Left            =   0
            TabIndex        =   55
            Top             =   120
            Width           =   1500
         End
      End
      Begin VB.CommandButton btnquitaritem 
         Caption         =   "Quitar item seleccionado"
         Height          =   315
         Left            =   -67920
         Style           =   1  'Graphical
         TabIndex        =   50
         ToolTipText     =   "Quitar item seleccionado"
         Top             =   4440
         Width           =   2055
      End
      Begin VB.CommandButton btnquitartodo 
         Caption         =   "Quitar todos los items"
         Height          =   315
         Left            =   -65880
         Style           =   1  'Graphical
         TabIndex        =   49
         ToolTipText     =   "Quita todos los item cargados"
         Top             =   4440
         Width           =   1815
      End
      Begin VB.CommandButton btndescuentoaltotal 
         Height          =   315
         Left            =   -62040
         Picture         =   "FormNOTASDEDEBITO.frx":32B2
         Style           =   1  'Graphical
         TabIndex        =   48
         ToolTipText     =   "Descuento al total "
         Top             =   2880
         Width           =   375
      End
      Begin VB.TextBox txtbusquedaxcodigo 
         Height          =   315
         Left            =   -74880
         TabIndex        =   47
         Top             =   4440
         Width           =   1575
      End
      Begin VB.Frame Frame3 
         Height          =   1455
         Left            =   -74880
         TabIndex        =   36
         Top             =   480
         Width           =   10815
         Begin VB.TextBox txtbuscofechahasta 
            Height          =   315
            Left            =   2880
            TabIndex        =   99
            Top             =   360
            Width           =   1335
         End
         Begin VB.TextBox txtbusNroSuc 
            Height          =   315
            Left            =   4800
            MaxLength       =   8
            TabIndex        =   93
            Top             =   360
            Width           =   735
         End
         Begin VB.TextBox txtbuscofecha 
            Height          =   285
            Left            =   840
            TabIndex        =   42
            Top             =   360
            Width           =   1215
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
            Picture         =   "FormNOTASDEDEBITO.frx":3598
            Style           =   1  'Graphical
            TabIndex        =   41
            Top             =   360
            Width           =   1020
         End
         Begin VB.ComboBox cmbletra 
            Height          =   315
            Left            =   6960
            TabIndex        =   40
            Top             =   360
            Width           =   735
         End
         Begin VB.TextBox txtbusconrofact 
            Height          =   315
            Left            =   5520
            MaxLength       =   8
            TabIndex        =   39
            Top             =   360
            Width           =   1455
         End
         Begin VB.CommandButton btnaddcliente 
            Caption         =   "...."
            Height          =   315
            Left            =   6960
            TabIndex        =   38
            Top             =   840
            Width           =   375
         End
         Begin VB.CommandButton btnquitarnombre 
            Height          =   315
            Left            =   7320
            Picture         =   "FormNOTASDEDEBITO.frx":3B95
            Style           =   1  'Graphical
            TabIndex        =   37
            Top             =   840
            Width           =   375
         End
         Begin VB.Label Label23 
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
            Left            =   2280
            TabIndex        =   100
            Top             =   360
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
            Height          =   195
            Left            =   120
            TabIndex        =   46
            Top             =   840
            Width           =   600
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
            TabIndex        =   45
            Top             =   360
            Width           =   615
         End
         Begin VB.Label label100 
            Caption         =   "Nro:"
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
            Left            =   4320
            TabIndex        =   44
            Top             =   360
            Width           =   495
         End
         Begin VB.Label lblclientebusqueda 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   840
            TabIndex        =   43
            Top             =   840
            Width           =   6135
         End
      End
      Begin VB.Frame Framecliente 
         Height          =   2535
         Left            =   360
         TabIndex        =   17
         Top             =   1800
         Width           =   10455
         Begin VB.ComboBox ComboCondPago 
            Height          =   315
            Left            =   1440
            TabIndex        =   108
            Top             =   2040
            Width           =   2895
         End
         Begin VB.TextBox txtnombredecliente 
            Height          =   315
            Left            =   2160
            TabIndex        =   26
            Top             =   240
            Width           =   6495
         End
         Begin VB.TextBox TextProvin 
            Height          =   315
            Left            =   1440
            TabIndex        =   25
            Top             =   960
            Width           =   2775
         End
         Begin VB.TextBox TextCodigoPos 
            Height          =   315
            Left            =   4800
            TabIndex        =   24
            Top             =   960
            Width           =   1095
         End
         Begin VB.TextBox txtdomicilio 
            Height          =   315
            Left            =   1440
            TabIndex        =   23
            Top             =   600
            Width           =   7215
         End
         Begin VB.TextBox Textlocalidad 
            Height          =   315
            Left            =   1440
            TabIndex        =   22
            Top             =   1320
            Width           =   4935
         End
         Begin VB.CommandButton Command2 
            Caption         =   "..."
            Height          =   315
            Left            =   8640
            TabIndex        =   21
            Top             =   240
            Width           =   375
         End
         Begin VB.TextBox TextCuit 
            Height          =   315
            Left            =   7680
            TabIndex        =   20
            Top             =   960
            Width           =   2175
         End
         Begin VB.TextBox Texttelefono 
            Height          =   315
            Left            =   1440
            TabIndex        =   19
            Top             =   1680
            Width           =   2175
         End
         Begin VB.ComboBox ComboIva 
            Height          =   315
            Left            =   7680
            TabIndex        =   18
            Text            =   "ComboIva"
            Top             =   1320
            Width           =   2175
         End
         Begin VB.Label Label14 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Forma de pago:"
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
            Left            =   100
            TabIndex        =   109
            Top             =   2040
            Width           =   1335
         End
         Begin VB.Label lblcodcliente 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   1440
            TabIndex        =   35
            Top             =   240
            Width           =   735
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
            Left            =   465
            TabIndex        =   34
            Top             =   240
            Width           =   900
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
            Left            =   105
            TabIndex        =   33
            Top             =   600
            Width           =   1260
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
            Left            =   510
            TabIndex        =   32
            Top             =   1320
            Width           =   900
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
            Left            =   4320
            TabIndex        =   31
            Top             =   1000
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
            Left            =   120
            TabIndex        =   30
            Top             =   960
            Width           =   1260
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
            Left            =   6600
            TabIndex        =   29
            Top             =   1320
            Width           =   1020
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
            TabIndex        =   28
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
            Height          =   195
            Left            =   6000
            TabIndex        =   27
            Top             =   1000
            Width           =   1620
         End
      End
      Begin VB.Frame Frameencabezado 
         Height          =   1455
         Left            =   360
         TabIndex        =   8
         Top             =   360
         Width           =   10455
         Begin VB.ComboBox CmbNroSuc 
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
            Left            =   5760
            Style           =   2  'Dropdown List
            TabIndex        =   111
            Top             =   430
            Width           =   1215
         End
         Begin VB.CheckBox ChckServicios 
            Caption         =   "Servicios"
            Height          =   255
            Left            =   2040
            TabIndex        =   102
            Top             =   180
            Width           =   1095
         End
         Begin VB.CheckBox Chckproductos 
            Caption         =   "Productos"
            Height          =   255
            Left            =   840
            TabIndex        =   101
            Top             =   180
            Value           =   1  'Checked
            Width           =   1095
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
            Height          =   360
            Left            =   6960
            TabIndex        =   13
            Top             =   430
            Width           =   1335
         End
         Begin VB.TextBox TextLetra 
            Alignment       =   2  'Center
            Enabled         =   0   'False
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Left            =   3240
            TabIndex        =   12
            Text            =   "A"
            Top             =   360
            Width           =   615
         End
         Begin VB.ComboBox CmbTipo 
            Appearance      =   0  'Flat
            Height          =   360
            Left            =   120
            Style           =   2  'Dropdown List
            TabIndex        =   11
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
            Height          =   360
            Left            =   3960
            TabIndex        =   10
            Top             =   430
            Width           =   1455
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
            Height          =   360
            Left            =   8280
            TabIndex        =   9
            Top             =   430
            Width           =   1935
         End
         Begin MSComCtl2.DTPicker DTPservdesde 
            Height          =   315
            Left            =   3240
            TabIndex        =   103
            Top             =   1080
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            _Version        =   393216
            Format          =   95289345
            CurrentDate     =   42184
         End
         Begin MSComCtl2.DTPicker DTPservHasta 
            Height          =   315
            Left            =   4920
            TabIndex        =   104
            Top             =   1080
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            _Version        =   393216
            Format          =   95289345
            CurrentDate     =   42184
         End
         Begin MSComCtl2.DTPicker DTPVtodepago 
            Height          =   315
            Left            =   6960
            TabIndex        =   105
            Top             =   1080
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            _Version        =   393216
            Format          =   95289345
            CurrentDate     =   42184
         End
         Begin VB.Label Label38 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Periodo facturado desde hasta"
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
            Left            =   3240
            TabIndex        =   107
            Top             =   840
            Width           =   3225
         End
         Begin VB.Label Label39 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Fecha de vencimiento"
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
            Left            =   6960
            TabIndex        =   106
            Top             =   840
            Width           =   2295
         End
         Begin VB.Label Label31 
            Alignment       =   1  'Right Justify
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
            TabIndex        =   16
            Top             =   120
            Width           =   600
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Fecha:"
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
            Left            =   3960
            TabIndex        =   15
            Top             =   195
            Width           =   720
         End
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Comprobante Nro.:"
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
            Left            =   6960
            TabIndex        =   14
            Top             =   200
            Width           =   1965
         End
      End
      Begin MSFlexGridLib.MSFlexGrid grdbusqueda 
         Height          =   4695
         Left            =   -74880
         TabIndex        =   63
         Top             =   2040
         Width           =   10815
         _ExtentX        =   19076
         _ExtentY        =   8281
         _Version        =   393216
         BackColorBkg    =   -2147483633
      End
      Begin MSFlexGridLib.MSFlexGrid gridDetalle 
         Height          =   3975
         Left            =   -74880
         TabIndex        =   64
         Top             =   480
         Width           =   10815
         _ExtentX        =   19076
         _ExtentY        =   7011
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
      Begin VB.Label Label25 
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
         Left            =   -67155
         TabIndex        =   91
         Top             =   5280
         Width           =   1200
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
         Left            =   -69720
         TabIndex        =   90
         Top             =   6330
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
         Left            =   -74280
         TabIndex        =   87
         Top             =   8640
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
         Left            =   -72720
         TabIndex        =   86
         Top             =   8640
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
         Left            =   -71160
         TabIndex        =   85
         Top             =   8640
         Width           =   660
      End
      Begin VB.Label lblNetoNoGravado 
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
         TabIndex        =   81
         Top             =   5160
         Width           =   1995
      End
      Begin VB.Label Label33 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Tasa IIBB"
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
         Left            =   600
         TabIndex        =   80
         Top             =   5760
         Visible         =   0   'False
         Width           =   855
      End
      Begin VB.Label Label29 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "%"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   2610
         TabIndex        =   79
         Top             =   5760
         Visible         =   0   'False
         Width           =   255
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
         Left            =   -69240
         TabIndex        =   78
         Top             =   6240
         Width           =   1995
      End
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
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
         Height          =   225
         Left            =   -73575
         TabIndex        =   77
         Top             =   6330
         Width           =   3720
      End
      Begin VB.Label Label13 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Desc.:"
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
         Left            =   -62040
         TabIndex        =   76
         Top             =   1440
         Width           =   570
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
         Left            =   -62040
         TabIndex        =   75
         Top             =   1920
         Width           =   975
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
         Left            =   -67155
         TabIndex        =   74
         Top             =   6000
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
         Left            =   -67155
         TabIndex        =   73
         Top             =   5640
         Width           =   1200
      End
      Begin VB.Label Label24 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Neto"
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
         Left            =   -70560
         TabIndex        =   72
         Top             =   5280
         Width           =   1200
      End
      Begin VB.Label Label26 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Total"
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
         Left            =   -67155
         TabIndex        =   71
         Top             =   6360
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
         TabIndex        =   70
         Top             =   6240
         Width           =   1995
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
         TabIndex        =   69
         Top             =   5880
         Width           =   1995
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
         TabIndex        =   68
         Top             =   5520
         Width           =   1995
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
         Left            =   -69240
         TabIndex        =   67
         Top             =   5160
         Width           =   1995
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
         Left            =   -62040
         TabIndex        =   66
         Top             =   2400
         Width           =   1455
      End
      Begin VB.Label Label17 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Sub Total2"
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
         Left            =   -62040
         TabIndex        =   65
         Top             =   1680
         Width           =   1095
      End
   End
   Begin VB.Label lblflato 
      BackStyle       =   0  'Transparent
      Height          =   495
      Left            =   120
      TabIndex        =   94
      Top             =   7560
      Width           =   855
   End
End
Attribute VB_Name = "FormNOTASDEDEBITO"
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

Dim conn As New ADODB.Connection
Const fmtNro = "######0.00"
Dim persibesn As Boolean
Dim nremitoss(20) As String

Dim FEAutorizado As Boolean
Dim TCAsoc As String
Dim nroSucursalIVA As Integer










Private Sub btaningtasa_Click()


OPIMPRIMIR = ""
OPIMPRIMIR = "TASAND"

frmVALORMANUALPERCIIBB.lblxcliente = idclientefc
frmVALORMANUALPERCIIBB.Show vbModal
OPIMPRIMIR = ""
Call SumarTotales




End Sub

Private Sub btnaddcliente_Click()


OPIMPRIMIR = "BUSQNDEBITOXCLIENTES"
frmBUSCLIENTES.Show vbModal
OPIMPRIMIR = ""




End Sub


Private Sub btnAlta_Click()


Call LimpioPantalla
modif = False
EnableEdit True
Call cargocombostodos
CmbTipo.Text = "Nota de Débito"
Call CargarNroSUCXUsuarioPuesto
ComboCondVta.Text = "Cta.Cte."
ComboCondPago.Text = "CONTADO"
TextFecha.Text = Date
ComboIva.Text = "0 - Consumidor Final"
Me.SSTab1.Tab = 0
Command2.SetFocus



End Sub

Private Sub btnanular_Click()

'Dim sql As String
'
'If idcomprobante > 0 Then
'    If Me.lblflato.BorderStyle = 1 Then
'        If FEAutorizado = False Then
'
'            sql = " UPDATE Ctacte SET Ctacte.Total = 0, Ctacte.Neto = 0, Ctacte.IVA21 = 0, Ctacte.[IVA10,5] = 0, Ctacte.[Desc] = 0, Ctacte.NetoNoGrav = 0, Ctacte.TotSinRet = 0, Ctacte.ImpReci = 0, Ctacte.EFECTIVO = 0, Ctacte.CHEQUES = 0, Ctacte.Anulado = True, Ctacte.Reteniva = 0, Ctacte.Retengan = 0, Ctacte.Retenibr = 0, Ctacte.Retensuss = 0, Ctacte.Neto2desc = 0, Ctacte.valorDesc = 0, Ctacte.TotalCdesCtacte = 0, Ctacte.ValorAsegurado = 0 " & _
'                  " WHERE (((Ctacte.id)=  " & idcomprobante & "  ) AND ((Ctacte.Tipo)=2))"
'            conn.Execute (sql)
'
'            sql = "delete from stock where idcomprobante=" & idcomprobante
'            conn.Execute (sql)
'
'            sql = "delete from artxfact where idcompbte=" & idcomprobante
'            conn.Execute (sql)
'
'            MsgBox "El comprobante ha sido anulado exitosamente", vbInformation, "Aviso"
'
'            Call LimpioPantalla
'            Call EnableEdit(False)
'
'        End If
'    End If
'End If




End Sub

Private Sub btnBuscar_Click()



Dim sql As String

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim fecha As Date
sql = ""
grdbusqueda.Rows = 1


If IsDate(Me.txtbuscofecha.Text) And IsDate(Me.txtbuscofechahasta.Text) Then
    If CDate(Me.txtbuscofechahasta.Text) >= CDate(Me.txtbuscofecha) Then
        sql = sql & " AND  fecha  Between  '" & Format(txtbuscofecha.Text, "yyyymmdd") & "'  AND '" & Format(txtbuscofechahasta.Text, "yyyymmdd") & "' "
    End If

Else
    
    MsgBox " Ingresar Rango de fechas ", vbInformation, "Atención"
    MousePointer = vbNormal
    Exit Sub
End If


If cmbletra.Text <> "" Then
    sql = sql & " and letra='" & cmbletra.Text & "'"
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

sql = "select * from ctacte where  tipo=2 " & IIf(sql <> "", sql, "") & "  order by  Fecha , NroCompbte "
rs.Open sql, conn, adLockOptimistic

If (rs.BOF And rs.EOF) = False Then
    Do While Not rs.EOF
        With grdbusqueda
            .Rows = .Rows + 1
            .TextMatrix(.Rows - 1, 0) = rs!Id
            .TextMatrix(.Rows - 1, 1) = IIf(IsNull(rs!fecha), "", rs!fecha)
            '.TextMatrix(.Rows - 1, 3) = IIf(IsNull(rs!NroCompbte), "", rs!NroCompbte)
            .TextMatrix(.Rows - 1, 3) = IIf(IsNull(rs!nrocompbte), "", rs!letra & " " & rs!NroSuc & " - " & rs!nrocompbte)
            .TextMatrix(.Rows - 1, 4) = IIf(IsNull(rs!CondVta), "", rs!CondVta)
            If rs!Anulado = 1 Then
                .TextMatrix(.Rows - 1, 2) = IIf(IsNull(rs!Nombre), "Anulado", rs!Nombre & " - Anulado")
            Else
                .TextMatrix(.Rows - 1, 2) = IIf(IsNull(rs!Nombre), "", rs!Nombre)
            End If
            If rs!Anulado = 0 Then
                .TextMatrix(.Rows - 1, 5) = IIf(IsNull(rs!total), 0, Format(rs!total, fmtIMPORTE2))
            Else
                .TextMatrix(.Rows - 1, 5) = "0.00"
            End If
            
            rs.MoveNext
        End With
    Loop
End If




End Sub




Private Sub btncarteracheques_Click()


FormIngNroCheque.lbldestinofrom.Caption = "ND"
FormIngNroCheque.Show vbModal



End Sub

Private Sub btndescuentoaltotal_Click()
    
    OPIMPRIMIR = "NOTADECREDITOBUSQ"
    Formdescuentototalfac.Show vbModal
End Sub

Private Sub btnEliminar_Click()
Dim sql As String


If idcomprobante > 0 Then
    
If Me.lblflato.BorderStyle = 0 Then
    
    
    If FEAutorizado = False Then
        
        'sql = " DELETE   * FROM CtaCte WHERE  CtaCte.ID = " & idcomprobante
        'conn.Execute (sql)
    
        'sql = "delete from stock where idcomprobante=" & idcomprobante
        'conn.Execute (sql)

        'sql = "delete from artxfact where idcompbte=" & idcomprobante
        'conn.Execute (sql)
    
        'sql = "delete from ComisionesVendedores where idctactec=" & id
        'Db.Execute (sql)
        'sql = "update ctacte set anulado= True" & " where id=" & id
        'Db.Execute (sql)
        'sql = ""
        'sql = "update artxfact set anulado=true where idcompbte= " & id
        'Db.Execute (sql)
        'sql = ""
        'sql = "update stock set eliminado=true where idcomprobante=" & id
        'Db.Execute (sql)
    
    
        MsgBox "El comprobante ha sido eliminado exitosamente", vbInformation, "Aviso"
        Call LimpioPantalla
        Call EnableEdit(False)
    End If
End If
End If


End Sub

Private Sub btnGuardar_Click()



Dim i As Integer
Dim halt As Boolean
Dim i1 As Integer

Call Valido(halt)

If halt = False Then
    
    If modif = True Then
        If Me.ComboCondVta.Text = "Cta.Cte." And codigo2 = 0 Then
            MsgBox "Operacion de cuenta corriente invalida ", vbCritical, "Atencion"
            Exit Sub
        End If
    Else
        If Me.ComboCondVta.Text = "Cta.Cte." And fccliente = False Then
            MsgBox "Operacion de cuenta corriente invalida ", vbCritical, "Atencion"
            Exit Sub
        End If
    End If
    
    Call ArchivarDatos
    
    'OPIMPRIMIR = "NotasDebito"
    'frmOpImprecionfact.Show vbModal
    'If OPIMPRIMIR = "Nota de Debito" Then
    '    For i1 = 1 To CANTIMPRIMIR
    '        Call IMPFACTPQSC1ND
    '    Next i1
    'End If
    
    
    If Not txtsucufact.Text = "0004" Then
        If MsgBox("¿Imprime la ND.?", vbYesNo + vbInformation, "Atencion") = vbYes Then
            Call ImprimirNDCapitan
        End If
    End If
    
    
    
    
    
    
    
    
    
    Call LimpioPantalla
    Call InitGrid
    fccliente = False
    EnableEdit False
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
    'End If
    Unload Me
End If





End Sub

Private Sub btnquitaritem_Click()




Dim strMsg As String
Dim nDesp As Long
Dim nDesp2 As Long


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





End Sub

Private Sub btnquitarnombre_Click()

cmbletra.Clear
cmbletra.AddItem "A"
cmbletra.AddItem "B"
txtbuscofecha.Text = ""
txtbusconrofact.Text = ""
lblclientebusqueda.Caption = ""

End Sub

Private Sub btnquitartodo_Click()




    Dim strMsg As String
    strMsg = "¿Está seguro que desea anular todos lo datos" & Chr(13) & " cargados en el comprobante?"
    If MsgBox(strMsg, vbYesNo + vbQuestion, "Atención") = vbYes Then
        Call ClearGrid
        Call SumarTotales
    End If







End Sub

Private Sub btnreimprimir_Click()

Dim i As Integer
Dim i1 As Integer
If btnAlta.Enabled = True And Len(Trim$(txtnrofact.Text)) > 0 Then
    
    'OPIMPRIMIR = "NotasDebito"
    'frmOpImprecionfact.Show vbModal
    'If OPIMPRIMIR = "Nota de Debito" Then
    '    For i1 = 1 To CANTIMPRIMIR
    '        Call IMPFACTPQSC1ND
    '    Next i1
    'End If


    
    If MsgBox("¿Imprime la ND.?", vbYesNo + vbInformation, "Atencion") = vbYes Then
        Call ImprimirNDCapitan
    End If

    





End If



End Sub





Private Sub BtnSiguiente_Click()

Me.SSTab1.Tab = 1


If txtbusquedaxcodigo.Enabled = True Then
    txtbusquedaxcodigo.SetFocus
End If

End Sub

Private Sub cmbDATipoDoc_Click()


TCAsoc = "0"

With cmbDATipoDoc
    TCAsoc = .ItemData(.ListIndex)
End With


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
End Sub

Private Sub ComboCondPago_KeyPress(KeyAscii As Integer)

KeyAscii = 0



End Sub

Private Sub ComboCondVta_Change()
 
CombConddepago1

End Sub

Private Sub ComboCondVta_Click()

'TextCondVta.Text = ComboCondVta.Text
If Me.ComboCondVta.Text = "Tarj. de crédito" Then
    'TextNomTarj.Enabled = True
    ComboNomTarj.Enabled = True
    TextNroTarj.Enabled = True
    'TextCuotas.Enabled = True
    ComboCuotas.Enabled = True
Else
    'TextNomTarj.Enabled = False
    ComboNomTarj.Enabled = False
    'TextNroTarj.Enabled = False
    'TextCuotas.Enabled = False
    ComboCuotas.Enabled = False
End If
CombConddepago1
End Sub

Private Sub ComboCondVta_KeyPress(KeyAscii As Integer)
KeyAscii = 0
End Sub


Private Sub ComboIva_Change()
    If CmbNroSuc.ListIndex < 1 Then Exit Sub
    Call aplicaNroseguniva(Left$(ComboIva.Text, 1), CInt(CmbNroSuc.Text), lblflato.BorderStyle)
End Sub

Private Sub ComboIva_Click()
    If CmbNroSuc.ListIndex < 1 Then Exit Sub
    Call aplicaNroseguniva(Left$(ComboIva.Text, 1), CInt(CmbNroSuc.Text), lblflato.BorderStyle)
End Sub

Private Sub ComboIva_KeyPress(KeyAscii As Integer)
KeyAscii = 0
End Sub


Private Sub Command1_Click()

'OPIMPRIMIR = "NOTADEDEBITOBUSQ"
'Aux1 = 0
'frmBUSPRODUCTOSparafacturar.Show vbModal
'OPIMPRIMIR = ""


With frmBUSPRODUCTOS
    
    .lblDestino.Caption = "NOTADEDEBITOBUSQ"
    .lblidcliente.Caption = idclientefc
    .lblflato.BorderStyle = lblflato.BorderStyle
    OPIMPRIMIR = "NOTADEDEBITOBUSQ"
    Aux1 = 0
    
    If txtbusquedaxcodigo.Text <> "00000000000" Then
        .txtBusCodigo.Text = txtbusquedaxcodigo.Text
    End If
    
    
    .Show vbModal

End With

OPIMPRIMIR = ""










End Sub

Private Sub Command2_Click()



OPIMPRIMIR = "NOTADEDEBITOBUSQ"
frmBUSCLIENTES.Show vbModal
OPIMPRIMIR = ""

BtnSiguiente.SetFocus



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

'Set rsComp = New ADODB.Recordset

'STSQL = " SELECT Nrofact.Tipo, Nrofact.Sucursal, Nrofact.Compbte, Nrofact.NroFact, Nrofact.Flato " & _
        " From Nrofact Where  Nrofact.Flato  = 0  ORDER BY Nrofact.Compbte "

'rsComp.Open STSQL, Conn, adOpenDynamic, adLockOptimistic







Call LimpioPantalla
Call EnableEdit(False)

'Call combocliente
Call cargocombostodos

Call InitGrid
Call SeteoGridBusqueda

fccliente = False
Call flotosn
cmbletra.AddItem "A"
cmbletra.AddItem "B"
idclientefc = 0

Call LoarCMBTipoDocAsociado

Me.SSTab1.Tab = 0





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
    Call VolcarDatosAPantalla
    Call EnableEdit(False)

End If


End Sub

Private Sub gridDetalle_DblClick()


OPIMPRIMIR = ""
Aux1 = Me.gridDetalle.RowSel
With frmDETALLEDEITEMFACTCAPERCO
    OPIMPRIMIR = "NOTADEDEBITOBUSQ"
    .lblDestino.Caption = "NOTADEDEBITOBUSQ"
    .lblflato.BorderStyle = Me.lblflato.BorderStyle
    .Show vbModal
End With
OPIMPRIMIR = ""
    
    
    
    


End Sub




Private Sub TextCondPago_KeyPress(KeyAscii As Integer)
    KeyAscii = 0

End Sub

Private Sub TextCondVta_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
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
        TextFecha.Text = Format(Date, "dd/mm/yyyy")
        TextFecha.SelStart = Len(Me.TextFecha.Text)
    Else
     KeyAscii = fmtFecha(TextFecha, KeyAscii)
     
    End If

End Sub

Private Sub textFecha_LostFocus()
Dim a, B, c, d, e, f, Aux1, Aux2 As String
Dim fecha As String

    If TextFecha.Text <> "" Then
        fecha = TextFecha.Text
        TextFecha.Text = valFecha(fecha)
    End If

    If Len(TextFecha.Text) = 4 Or Len(TextFecha.Text) = 5 Then
        Beep
        MsgBox "Debe ingresar la fecha con el formato ddmmaa", 4144, "Error"
        TextFecha.SetFocus
        SendKeys "{HOME}" & "+" & "{END}"
    ElseIf Len(TextFecha.Text) = 6 Then
        a = Left(TextFecha.Text, 2)
        B = Right(Left(TextFecha.Text, 4), 2)
        c = Right(TextFecha.Text, 2)
        d = Right(a, 1)
        e = Right(B, 1)
        If d = "/" And e = "/" Or d = "-" And e = "-" Then
            TextFecha.Text = Format(TextFecha.Text, "dd/mm/yy")
        ElseIf d = "/" And e <> "/" Then
            Aux1 = Left(TextFecha.Text, 4)
            Aux2 = Right(TextFecha.Text, 2)
            TextFecha.Text = Format(Aux1 & "/" & Aux2, "dd/mm/yy")
        ElseIf d = "-" And e <> "-" Then
            Aux1 = Left(TextFecha.Text, 4)
            Aux2 = Right(TextFecha.Text, 2)
            TextFecha.Text = Format(Aux1 & "-" & Aux2, "dd/mm/yy")
        ElseIf d <> "/" And e = "/" Or d <> "-" And e = "-" Then
            Beep
            MsgBox "Debe ingresar la fecha correctamente", 4144, "Error"
            TextFecha.SetFocus
            SendKeys "{HOME}" & "+" & "{END}"
        Else
            TextFecha.Text = a & "/" & B & "/" & c
        End If
    ElseIf Len(TextFecha.Text) = 7 Then
        a = Left(TextFecha.Text, 2)
        B = Left(TextFecha.Text, 3)
        c = Right(TextFecha.Text, 3)
        d = Right(a, 1)
        e = Right(B, 1)
        f = Left(c, 1)
        If (d = "/" And f = "/") Or (e = "/" And f = "/") Or (d = "-" And f = "-") Or (e = "-" And f = "-") Then
            TextFecha.Text = Format(TextFecha.Text, "dd/mm/yy")
        ElseIf (e = "/" And f <> "/") Then
            Aux1 = Left(TextFecha.Text, 5)
            Aux2 = Right(TextFecha.Text, 2)
            TextFecha.Text = Format(Aux1 & "/" & Aux2, "dd/mm/yy")
        ElseIf (e <> "/" And f = "/") Then
            Aux1 = Left(TextFecha.Text, 2)
            Aux2 = Right(TextFecha.Text, 5)
            TextFecha.Text = Format(Aux1 & "/" & Aux2, "dd/mm/yy")
        ElseIf (e = "-" And f <> "-") Then
            Aux1 = Left(TextFecha.Text, 5)
            Aux2 = Right(TextFecha.Text, 2)
            TextFecha.Text = Format(Aux1 & "-" & Aux2, "dd/mm/yy")
        ElseIf (e <> "-" And f = "-") Then
            Aux1 = Left(TextFecha.Text, 2)
            Aux2 = Right(TextFecha.Text, 5)
            TextFecha.Text = Format(Aux1 & "-" & Aux2, "dd/mm/yy")
        End If
    ElseIf Len(TextFecha.Text) = 8 Then
        TextFecha.Text = Format(TextFecha.Text, "dd/mm/yy")
    End If

    If TextFecha.Text <> "" And Not IsDate(TextFecha.Text) Then
        Beep
        MsgBox "La fecha ingresada es incorrecta", 4144, "Error"
        TextFecha.SetFocus
        SendKeys "{HOME}" & "+" & "{END}"
    End If

End Sub


Private Sub TextIva_KeyPress(KeyAscii As Integer)
KeyAscii = 0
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
    
    sql = " SELECT  *  From Clientes WHERE  Clientes.id = " & nrocliente & "  AND  Clientes.Activo= 1 "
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
        
        frmTRANSPORTEPORFACTURA.Lblcodtransporte.Caption = ""
        frmTRANSPORTEPORFACTURA.lblnombtransporte.Caption = ""

        
        
        
        
        idclientefc = rs.Fields("Id").Value
        
        lblcodcliente.Caption = rs.Fields("CodCli").Value
        
        If Not IsNull(rs.Fields("RazonSoc").Value) Then
            Me.txtnombredecliente.Text = rs.Fields("RazonSoc").Value
        End If
        
        
        'If Not IsNull(rs.Fields("DomCom").Value) Then
        '    Me.txtdomicilio.Text = rs.Fields("DomCom").Value
        'End If
        
        
        
        
        If Not IsNull(rs.Fields("DomFiscal").Value) Then
            Me.txtdomicilio.Text = rs.Fields("DomFiscal").Value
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
        
        If Principal.lblflato.BorderStyle = 0 Then
            Dim rs2 As New ADODB.Recordset
            Set rs2 = New ADODB.Recordset
            sql = " SELECT Auxiliar.Tabla, Auxiliar.NroCod From Auxiliar WHERE (((Auxiliar.Tabla)='PercibeIIBB')) "
            
            rs2.Open sql, conn, adLockOptimistic
            If (rs2.BOF And rs2.EOF) = False Then
                If rs2.Fields!NroCod = 1 Then
                    If Not IsNull(rs.Fields("TASAPERCEPCION")) Then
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

        
        
        
        
        
        
        
        
        
        
        If Not IsNull(rs.Fields("CondVenta")) Then
            If rs.Fields("CondVenta") = "0 - CONTADO" Then
                ComboCondVta.Text = "Efectivo"
                'ElseIf rs.Fields("CondVenta") = 2 Then
                '    ComboCondVta.Text = "Tarj. de crédito"
                Else
                ComboCondVta.Text = "Cta.Cte."
            End If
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
        
         If CmbNroSuc.ListIndex = 0 Then
            nroSucursalIVA = 0
        Else
            nroSucursalIVA = CInt(CmbNroSuc.Text)
        End If
        Call aplicaNroseguniva(Left$(ComboIva.Text, 1), nroSucursalIVA, lblflato.BorderStyle)
        
        Call cargovendedor
        Call cargotransporte
    
    End If
    rs.Close

End Function






Private Sub LimpioPantalla()


TextFecha.Text = ""
TextLetra.Text = ""
txtnrofact.Text = ""

txtsucufact.Text = ""

lblcodcliente.Caption = ""
TextCuit.Text = ""
Texttelefono.Text = ""
txtdomicilio.Text = ""
TextProvin.Text = ""
Textlocalidad.Text = ""
TextCodigoPos.Text = ""
txtbusquedaxcodigo.Text = "00000000000"
TextEntrega.Text = ""

TextNroTarj.Text = ""


lblnombrevendedor.Caption = ""
lblcodvendedor.Caption = ""

frmTRANSPORTEPORFACTURA.Lblcodtransporte.Caption = ""
frmTRANSPORTEPORFACTURA.lblnombtransporte.Caption = ""
txtprovdeentrega.Text = ""
txtlocdeentrega.Text = ""
txtnombredecliente.Text = ""

ComboIva.Clear
ComboCondVta.Clear
ComboNomTarj.Clear
ComboCuotas.Clear
ComboCondPago.Clear
CmbTipo.Clear

CmbNroSuc.Clear
CmbNroSuc.AddItem "(Otro)"
CmbNroSuc.ItemData(CmbNroSuc.NewIndex) = 0


Label13.Visible = True
lblDescuento.Visible = True
Me.btndescuentoaltotal.Visible = True
Me.lblSubtotal2.Visible = True
Label17.Visible = True


lblSubTotal1.Caption = "0.00"
lblIva105.Caption = "0.00"
lblIva21.Caption = "0.00"
lblSubtotal2.Caption = "0.00"
lblDescuento.Caption = "0.00"
lblTotal.Caption = "0.00"

Me.lblNetoNoGravado.Caption = "0.00"


idclientefc = 0
idcomprobante = 0


Dim ultimodia As Integer
ultimodia = Day(DateSerial(Year(Date), Month(Date) + 1, 0))
Me.DTPservdesde.Value = "01/" & Format(Month(Date), "00") & "/" & Year(Date)
Me.DTPservHasta.Value = ultimodia & "/" & Format(Month(Date), "00") & "/" & Year(Date)
Me.DTPVtodepago.Value = ultimodia & "/" & Format(Month(Date), "00") & "/" & Year(Date)


Chckproductos.Value = 1
ChckServicios.Value = 0



Call ClearGrid



TCAsoc = "0"
Call LoarCMBTipoDocAsociado
txtDANroComprobante.Text = ""
txtDAPvta.Text = ""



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
    
    
    fracompteasoc.Enabled = lEdit
    
    Frameencabezado.Enabled = lEdit
    Framecliente.Enabled = lEdit
    gridDetalle.Enabled = lEdit
    txtbusquedaxcodigo.Enabled = lEdit
    TextEntrega.Enabled = lEdit
    
    btndescuentoaltotal.Enabled = lEdit
    Me.btnquitaritem.Enabled = lEdit
    Me.btnquitartodo.Enabled = lEdit
    
    Command1.Enabled = lEdit
    
    BtnSiguiente.Enabled = lEdit
    
    
    
    If idcomprobante > 0 Then
        btnModificacion.Enabled = Not lEdit
        btnanular.Enabled = Not lEdit
        btneliminar.Enabled = Not lEdit
        btnreimprimir.Enabled = Not lEdit
        SSTab1.TabEnabled(1) = True
    Else
        SSTab1.TabEnabled(1) = lEdit
        btnModificacion.Enabled = False
        btnanular.Enabled = False
        btneliminar.Enabled = False
        btnreimprimir.Enabled = False
    End If

    btnAlta.Enabled = Not lEdit
    btnguardar.Enabled = lEdit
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

    
    CmbTipo.Clear
    CmbTipo.AddItem "Nota de Débito"
    

    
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
sql = " SELECT CondPago.Codigo, CondPago.Descripcion FROM CondPago "
rs.Open sql, conn, adLockOptimistic

ComboCondPago.Clear
ComboCondPago.Enabled = True

If (rs.BOF And rs.EOF) = False Then
    rs.MoveFirst
    Do While Not rs.EOF
        a = rs.Fields("Codigo").Value
        B = rs.Fields("Descripcion").Value
        
        If Me.ComboCondVta.Text = "Cta.Cte." And Not a = 0 Then
            ComboCondPago.AddItem a & " - " & B
            ComboCondPago.Text = "1 - 15 días F/F"
        ElseIf ComboCondVta.Text = "Efectivo" And a = 0 Then
            ComboCondPago.AddItem a & " - " & B
            ComboCondPago.Text = "0 - CONTADO"
        ElseIf ComboCondVta.Text = "Tarj. de crédito" And Not a = 0 Then
            'ComboCondPago.AddItem a & " - " & b
            ComboCondPago.Text = "Tarjeta" ' "2 - 30 DIAS FECHA FACTURA"
            ComboCondPago.Enabled = False
        End If
        rs.MoveNext
    Loop
End If
rs.Close


End Function



Private Function aplicaNrosegunivaenfactura() As String

Dim sql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

sql = " select  n.Sucursal , n.NroFact " & _
      " From Pass as u " & _
      " Inner join PuestosVentaXComprobantes as p on p.IdPuesto = u.IdPuesto " & _
      " Inner join Nrofact as n ON n.Sucursal = p.sucursal " & _
      " Where u.idUser = " & nIdGLOBAL_ActualUser & _
      " AND n.sucursal = " & CInt(Me.txtsucufact.Text) & _
      " AND n.Tipo =  " & IIf(Me.TextLetra.Text = "A", 2, 7) & _
      " AND n.flato = 0  " & _
      " AND u.IdPuesto = " & nIdGLOBAL_ActualPuesto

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

Private Sub txtbusquedaxcodigo_GotFocus()
    txtbusquedaxcodigo.SelStart = 0
    txtbusquedaxcodigo.SelLength = Len(txtbusquedaxcodigo.Text)
End Sub


Private Function flotosn()

If Principal.lblflato.BorderStyle = 1 Then
    'Label25.Visible = False
    'Label24.Visible = False
    Label22.Visible = False
    Label21.Visible = False
    'Label17.Visible = False
    'lblSubTotal1.Visible = False
    lblIva105.Visible = False
    lblIva21.Visible = False
    'lblSubtotal2.Visible = False
    
Else
    
    'Label25.Visible = True
    Label24.Visible = True
    Label22.Visible = True
    Label21.Visible = True
    Label17.Visible = True
    lblSubTotal1.Visible = True
    lblIva105.Visible = True
    lblIva21.Visible = True
    lblSubtotal2.Visible = True


    
End If

End Function



Public Function Nrofilalibre() As Integer
Dim i0 As Integer
    For i0 = 1 To Me.gridDetalle.Rows - 1
        If Len(Trim$(gridDetalle.TextMatrix(i0, 2))) = 0 Then
            Nrofilalibre = i0
            Exit For
        End If
    Next i0
End Function










Public Sub SumarTotales()


Dim nDesp As Long
Dim nMax As Long

Dim curTot As Double

Dim Tot21 As Double
Dim Tot105 As Double
Dim Tot0 As Double

Dim T As Integer

Dim persiibb As Double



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
    
        
        'If IsNumeric(gridDetalle.TextMatrix(nDesp, 16)) = True Then
        '    Impcaperco = Impcaperco + (CDbl(gridDetalle.TextMatrix(nDesp, 16)) * CDbl(gridDetalle.TextMatrix(nDesp, 5)))
        'End If
        
        
        
        'If IsNumeric(gridDetalle.TextMatrix(nDesp, 17)) = True Then
        '    pesocaperco = pesocaperco + (CDbl(gridDetalle.TextMatrix(nDesp, 17)) * CDbl(gridDetalle.TextMatrix(nDesp, 5)))
        'End If

        
        
        'If IsNumeric(gridDetalle.TextMatrix(nDesp, 5)) = True Then
        '    pesodefecto = pesodefecto + CDbl(gridDetalle.TextMatrix(nDesp, 5))
        'End If

    Next nDesp
    
    
    
    
    
    
    
    
    
    
    
    
    
    
    
    T = 0
    
    If Tot21 > 0 Then
        T = T + 1
    End If
    
    If Tot105 > 0 Then
        T = T + 1
    End If
    
    If Tot0 > 0 Then
        T = T + 1
    End If
        
    If T > 1 Then
        Label13.Visible = False
        lblDescuento.Caption = 0
        lblDescuento.Visible = False
        Me.btndescuentoaltotal.Visible = False
        Me.lblSubtotal2.Visible = False
        Label17.Visible = False
    Else
        
        Me.lblSubtotal2.Visible = True
        Label17.Visible = True
        Label13.Visible = True
        'lblDescuento.Caption = 0
        lblDescuento.Visible = True
        Me.btndescuentoaltotal.Visible = True
    End If
    
    
    Me.lblNetoNoGravado.Caption = Tot0
    lblNetoNoGravado.Caption = Format(lblNetoNoGravado.Caption, fmtNro)
    
    lblSubTotal1.Caption = Tot21 + Tot105    ' curTot
    lblSubTotal1.Caption = Format(lblSubTotal1.Caption, fmtNro)
    
    lblSubtotal2.Caption = (lblSubTotal1.Caption - lblDescuento.Caption)
    lblSubtotal2.Caption = Format(lblSubtotal2.Caption, fmtNro)
    
    lblDescuento.Caption = Format(lblDescuento.Caption, fmtNro)
    
    
    If CDbl(Me.lblSubTotal1.Caption) > 0 Then
        'persiibb = (Lblvalortasaiibb.Caption / 100)
        'lblPERCP.Caption = Me.lblSubTotal1.Caption * persiibb
        
        'If ComboIva.Text = "1 - Inscripto" Then
            
        If TextLetra.Text = "A" Then    ' ComboIva.Text = "1 - Inscripto" Then
            
            
            
            persiibb = (Lblvalortasaiibb.Caption / 100)
            lblPERCP.Caption = Me.lblSubTotal1.Caption * persiibb
        
        Else
            'If T > 1 Then
            '    MsgBox "Para aplicar la percepcion no es posible facturar con dos valores de IVA al mismo tiempo"
            '    Exit Sub
            'End If
            
            If Tot105 > 0 Then
                MsgBox "Para aplicar la percepcion no es posible facturar con dos valores de IVA al mismo tiempo"
                Exit Sub
            End If
            
            Dim xpp  As Double
            persiibb = (Lblvalortasaiibb.Caption / 100)
            xpp = Me.lblSubTotal1.Caption / 1.21
            lblPERCP.Caption = xpp * persiibb
        End If
    Else
        Me.lblPERCP.Caption = 0
    End If
    
    lblPERCP.Caption = Format(lblPERCP.Caption, fmtNro)

    
    
    
    
    
    
    
    
    'If Principal.lblflato.BorderStyle = 0 And ComboIva.Text = "1 - Inscripto" Then
    '    lblIva21.Caption = (Tot21 * 1.21) - Tot21
    '    lblIva105.Caption = (Tot105 * 1.105) - Tot105
    '    lblIva105.Caption = Format(lblIva105.Caption, fmtNro)
    '    lblIva21.Caption = Format(lblIva21.Caption, fmtNro)
    'Else
    '    lblIva21.Caption = 0  ' (lblSubtotal2.Caption * 1.21) - lblSubtotal2.Caption
    '    lblIva21.Caption = Format(lblIva21.Caption, fmtNro)
    'End If
    
    
    'If ComboIva.Text = "1 - Inscripto" Then
    
    
    If TextLetra.Text = "A" Then
    
        
        lblIva21.Caption = (Tot21 * 1.21) - Tot21
        lblIva105.Caption = (Tot105 * 1.105) - Tot105
        lblIva105.Caption = Format(lblIva105.Caption, fmtNro)
        lblIva21.Caption = Format(lblIva21.Caption, fmtNro)
    Else
        
        lblIva105.Caption = 0
        lblIva105.Caption = Format(lblIva105.Caption, fmtNro)
        
        lblIva21.Caption = 0
        lblIva21.Caption = Format(lblIva21.Caption, fmtNro)
    End If
    
    lblTotal.Caption = (CDbl(lblNetoNoGravado.Caption) + CDbl(lblSubtotal2.Caption) + CDbl(lblIva21.Caption) + CDbl(lblIva105.Caption) + CDbl(lblPERCP.Caption))
    lblTotal.Caption = Format(lblTotal.Caption, fmtNro)
    
    Call numerargrid
    
    
    
    
    
    
    
    
    
    'For nDesp = 1 To nMax
    '    If gridDetalle.TextMatrix(nDesp, 6) <> "" Then
    '        If gridDetalle.TextMatrix(nDesp, 1) = "CH001" Then
    '            curTotNoGrav = curTotNoGrav + CDbl(gridDetalle.TextMatrix(nDesp, 6))
    '        Else
    '            curTot = curTot + CDbl(gridDetalle.TextMatrix(nDesp, 6))
    '        End If
    '        If Me.TextLetra.Text <> "B" Then
    '            If Val(gridDetalle.TextMatrix(nDesp, 4)) = 21 Then
    '                curIva21 = curIva21 + Val(gridDetalle.TextMatrix(nDesp, 6) * 0.21)
    '            ElseIf Val(gridDetalle.TextMatrix(nDesp, 4)) = 10.5 Then
    '                curIva105 = curIva105 + Val(gridDetalle.TextMatrix(nDesp, 6) * 0.105)
    '            End If
    '        End If
    '    End If
    'Next nDesp

    
    
    
    
    
    
    
    
    
    
    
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










Public Function numerargrid()
Dim i0 As Integer
    For i0 = 1 To Me.gridDetalle.Rows - 1
        If Len(Trim$(gridDetalle.TextMatrix(i0, 2))) > 0 Then
            gridDetalle.TextMatrix(i0, 1) = i0
        End If
    Next i0
End Function









Private Sub txtbusquedaxcodigo_KeyPress(KeyAscii As Integer)



'Dim f As String
'If KeyAscii = vbKeyReturn Then
'    KeyAscii = 0
'    Aux1 = 0
'    OPIMPRIMIR = "NOTADEDEBITOBUSQ"
'    'frmBUSPRODUCTOSparafacturar.Show vbModal
'    OPIMPRIMIR = ""
'End If

'f = UCase(Chr(KeyAscii))
'KeyAscii = Asc(f)




Dim f As String

If KeyAscii = 13 Then    'vbKeyReturn Then
    
    KeyAscii = 0
    Aux1 = 0
    With frmDETALLEDEITEMFACTCAPERCO
        .lblDestino.Caption = "NOTADEDEBITOBUSQ"
        .lblflato.BorderStyle = lblflato.BorderStyle
        OPIMPRIMIR = "NOTADEDEBITOBUSQ"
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

If TextFecha.Text = "" Then
    MsgBox "Introduzca la fecha del comprobante", vbInformation, "Aviso"
    SSTab1.Tab = 0
    TextFecha.SetFocus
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

If lblTotal.Caption = "" Then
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
    MsgBox "Introduzca un Numero de Cuit valido", vbInformation, "Aviso"
    SSTab1.Tab = 0
    TextCuit.SetFocus
    halt = True
    Exit Sub
End If


If Me.cmbDATipoDoc.Text = "" Then
    MsgBox "Falta Tipo de Documento Asociado", vbInformation, "Aviso"
    SSTab1.Tab = 0
    cmbDATipoDoc.SetFocus
    halt = True
    Exit Sub
End If

If Me.txtDAPvta.Text = "" Or Me.txtDAPvta.Text = "0000" Then
    MsgBox "Falta punto Vta de Documento Asociado", vbInformation, "Aviso"
    SSTab1.Tab = 0
    txtDAPvta.SetFocus
    halt = True
    Exit Sub
End If


If txtDANroComprobante.Text = "" Or txtDANroComprobante.Text = "00000000" Then
    MsgBox "Falta Numero de Documento Asociado", vbInformation, "Aviso"
    SSTab1.Tab = 0
    txtDANroComprobante.SetFocus
    halt = True
    Exit Sub
End If



If ValidarCondicionVentaNCND( _
    Val(TCAsoc), _
    txtDAPvta.Text, _
    txtDANroComprobante.Text, _
    ComboCondVta, idclientefc) Then
    halt = True
    Exit Sub
End If





If modif = False Then
    If Me.lblflato.BorderStyle = 1 Then
        If validNrofact = True Then
            MsgBox "Nro de comprobante Duplicado", vbCritical, "Atencion"
            halt = True
            Exit Sub
        End If
    End If
End If


If ComboCondVta.Text = "" Then
    MsgBox "Introduzca la condicion de venta del comprobante", vbInformation, "Aviso"
    SSTab1.Tab = 0
    ComboCondVta.SetFocus
    halt = True
    Exit Sub
End If





If Principal.lblflato.BorderStyle = 0 Then
    If Lblvalortasaiibb.Caption > 0 And Me.lblSubTotal1.Caption > 0 Then
        If Me.lblPERCP.Caption = 0 Then
            MsgBox "Error de dato en calculo de Percepción ", vbInformation, "Aviso"
            halt = True
            Exit Sub
        End If
    End If
End If














End Sub






Private Sub ArchivarDatos_old()



Dim sql As String

Dim i As Integer
Dim SaldoC As Double


Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset



MousePointer = vbHourglass

If modif = True Then
    sql = "select * from ctacte where id= " & idcomprobante
    rs.Open sql, conn, adOpenDynamic, adLockOptimistic
Else
    sql = "select * from ctacte"
    rs.Open sql, conn, adOpenDynamic, adLockOptimistic
    rs.AddNew
End If

With rs
    idcomprobante = rs.Fields("id").Value
    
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
    .Fields("Fecha").Value = IIf(TextFecha.Text = "", "", TextFecha.Text)
    .Fields("Teleffact").Value = IIf(Texttelefono.Text = "", "", Texttelefono.Text)
    .Fields("NroSuc").Value = IIf(Me.txtsucufact.Text = "", "0004", Me.txtsucufact.Text)
    
    
    
    If modif = False Then
        
        txtnrofact.Text = aplicaNrosegunivaenfactura
        .Fields("NroCompbte").Value = txtnrofact.Text
    
    
    Else
        
        .Fields("NroCompbte").Value = IIf(Me.txtnrofact.Text = "", "0", Me.txtnrofact.Text)
    
    End If
    
    '.Fields("CondVta").Value = IIf(ComboCondVta.Text = "", "", ComboCondVta.Text)
    
    
    .Fields("CondVta").Value = "Cta.Cte."
    
    
    
    .Fields("Letra").Value = IIf(TextLetra.Text = "", "", TextLetra.Text)
    
    .Fields("NomTarj").Value = IIf(ComboNomTarj.Text = "", ".", ComboNomTarj.Text)
    .Fields("NroTarj").Value = IIf(TextNroTarj.Text = "", ".", TextNroTarj.Text)
    
    .Fields("Cuotas").Value = IIf(ComboCuotas.Text = "", "0", ComboCuotas.Text)
    .Fields("CondPago").Value = IIf(ComboCondPago.Text = "", ".", ComboCondPago.Text)
    .Fields("LugEnt").Value = IIf(TextEntrega.Text = "", ".", TextEntrega.Text)
    
    
    .Fields("total").Value = CDbl(Me.lblTotal)
    .Fields("Neto2desc").Value = CDbl(lblSubTotal1.Caption)
    .Fields("neto").Value = CDbl(lblSubtotal2.Caption)
    .Fields("iva21").Value = CDbl(lblIva21.Caption)
    .Fields("IVA10,5").Value = CDbl(Me.lblIva105)
    .Fields("Desc").Value = CDbl(Me.lblDescuento)
    .Fields("NetoNoGrav").Value = CDbl(Me.lblNetoNoGravado.Caption)
    
    
    .Fields("ImpReci").Value = 0
    '.Fields("Observ").Value = IIf(TextBultos.Text = "", "", TextBultos.Text)
    .Fields("Tipo").Value = 2
    .Fields("VendFact").Value = IIf(IsNumeric(Me.lblcodvendedor) = True, Me.lblcodvendedor, 0)
    
    .Fields("TranspFact").Value = IIf(IsNumeric(frmTRANSPORTEPORFACTURA.Lblcodtransporte.Caption) = True, frmTRANSPORTEPORFACTURA.Lblcodtransporte.Caption, 0)
    .Fields("chofer").Value = IIf(IsNumeric(frmTRANSPORTEPORFACTURA.lblcodchofer.Caption) = True, frmTRANSPORTEPORFACTURA.lblcodchofer.Caption, 0)
    .Fields("patente").Value = frmTRANSPORTEPORFACTURA.txtpatente.Text
    
    
    .Fields("ProvEnt").Value = Me.txtprovdeentrega.Text
    .Fields("LocEnt").Value = Me.txtlocdeentrega.Text
    
    '.Fields("Orddecompra").Value = Me.txtordendecompra.Text
    '.Fields("Nroliquidacion").Value = Me.txtnrodeliquidacion.Text
    
    
    If IsNumeric(lblPERCP.Caption) Then
        .Fields("Retenibr").Value = CDbl(lblPERCP.Caption)
    End If
    
    
    If IsNumeric(Lblvalortasaiibb.Caption) Then
        .Fields("tasaIB").Value = CDbl(Lblvalortasaiibb.Caption)
    End If

    
    If ComboCondVta.Text = "Efectivo" Then
        .Fields("efectivo").Value = CDbl(Me.lblTotal.Caption)
    End If
    
    .Fields("flato").Value = IIf(Principal.lblflato.BorderStyle = 1, 1, 0)
    .Fields("Anulado").Value = False
    
    '.Fields("EMPRESA").Value = "1 - TODOMOTOR"
    
    
    
    .Fields!AsocTipo = TCAsoc
    .Fields!AsocNroSuc = txtDAPvta.Text
    .Fields!AsocNroCpte = txtDANroComprobante.Text

    
    
    
    
    
    
    .Update

End With


Call ArtXFact(idcomprobante)
'Call stock(Idremito)

Call actualizocheques(idcomprobante)

Call ProximoNroCompbte

MousePointer = vbNormal
MsgBox "Nota de Debito Ingresada Correctamente", vbInformation, "Aviso"

End Sub














Private Sub ArchivarDatos()

MousePointer = vbHourglass

Dim cmd As New ADODB.Command

' =====================================================
' Graba la Nota de Debito por SP: sp_Factura_CrearCabecera
' Ctacte.Tipo = 2 (ND)
' Numeracion NroFact: letra A -> Tipo 2 (NDA) / letra B -> Tipo 7 (NDB)
' siempre Sucursal = 4 y Flato = 0 (regla legacy)
' El incremento de NroFact lo hace el SP:
' NO llamar a ProximoNroCompbte (doble incremento)
' =====================================================
Dim dblTotal As Double
dblTotal = CDbl(lblTotal.Caption)

If CmbNroSuc.ListIndex > 0 Then
    txtnrofact.Text = aplicaNrosegunivaenfactura
End If


With cmd

    Set .ActiveConnection = conn

    .CommandType = adCmdStoredProc
    .CommandText = "sp_Factura_CrearCabecera"

    ' ===== El orden de los parametros DEBE ser el mismo que el del SP =====
    .Parameters.Append .CreateParameter("@Fecha", adDate, adParamInput, , CDate(TextFecha.Text))
    .Parameters.Append .CreateParameter("@Letra", adVarChar, adParamInput, 1, TextLetra.Text)
    .Parameters.Append .CreateParameter("@Flato", adInteger, adParamInput, , IIf(Principal.lblflato.BorderStyle = 1, 1, 0))
    .Parameters.Append .CreateParameter("@NroSuc", adVarChar, adParamInput, 50, IIf(Me.txtsucufact.Text = "", "0004", Me.txtsucufact.Text))
    .Parameters.Append .CreateParameter("@NroCompte", adVarChar, adParamInput, 50, txtnrofact.Text)
    
    If fccliente = False Then
        'se cargaron datos de nuevo cliente
        .Parameters.Append .CreateParameter("@IDCliente", adInteger, adParamInput, , 0)
        .Parameters.Append .CreateParameter("@Codigo", adInteger, adParamInput, , codigo2)
    Else
        .Parameters.Append .CreateParameter("@IDCliente", adInteger, adParamInput, , idclientefc)
        .Parameters.Append .CreateParameter("@Codigo", adInteger, adParamInput, , Val(lblcodcliente.Caption))
    End If
    
    .Parameters.Append .CreateParameter("@Nombre", adVarChar, adParamInput, 100, IIf(Me.txtnombredecliente.Text = "", "SN", Me.txtnombredecliente.Text))
    .Parameters.Append .CreateParameter("@Domicilio", adVarChar, adParamInput, 50, IIf(txtdomicilio.Text = "", "", txtdomicilio.Text))
    .Parameters.Append .CreateParameter("@Localidad", adVarChar, adParamInput, 30, IIf(Textlocalidad.Text = "", "", Textlocalidad.Text))
    .Parameters.Append .CreateParameter("@CodigoPos", adInteger, adParamInput, , NumSeguro(Me.TextCodigoPos.Text))
    .Parameters.Append .CreateParameter("@Provincia", adVarChar, adParamInput, 50, IIf(Me.TextProvin.Text = "", "", TextProvin.Text))
    .Parameters.Append .CreateParameter("@NroCuit", adVarChar, adParamInput, 50, IIf(TextCuit.Text = "", "0", TextCuit.Text))
    .Parameters.Append .CreateParameter("@CondIva", adVarChar, adParamInput, 50, IIf(ComboIva.Text = "", "", ComboIva.Text))
    .Parameters.Append .CreateParameter("@Teleffact", adVarChar, adParamInput, 50, IIf(Texttelefono.Text = "", "", Texttelefono.Text))
    .Parameters.Append .CreateParameter("@CondVta", adVarChar, adParamInput, 50, ComboCondVta.Text)
    .Parameters.Append .CreateParameter("@NomTarj", adVarChar, adParamInput, 50, IIf(ComboNomTarj.Text = "", ".", ComboNomTarj.Text))
    .Parameters.Append .CreateParameter("@NroTarj", adVarChar, adParamInput, 50, IIf(TextNroTarj.Text = "", ".", TextNroTarj.Text))
    .Parameters.Append .CreateParameter("@Cuotas", adInteger, adParamInput, , NumSeguro(ComboCuotas.Text))
    .Parameters.Append .CreateParameter("@CondPago", adVarChar, adParamInput, 50, IIf(ComboCondPago.Text = "", ".", ComboCondPago.Text))
    .Parameters.Append .CreateParameter("@LugEnt", adVarChar, adParamInput, 50, IIf(TextEntrega.Text = "", ".", TextEntrega.Text))

    .Parameters.Append .CreateParameter("@total", adDouble, adParamInput, , dblTotal)
    .Parameters.Append .CreateParameter("@Neto2desc", adDouble, adParamInput, , CDbl(lblSubTotal1.Caption))
    .Parameters.Append .CreateParameter("@neto", adDouble, adParamInput, , CDbl(lblSubtotal2.Caption))
    .Parameters.Append .CreateParameter("@IVA21", adDouble, adParamInput, , CDbl(lblIva21.Caption))
    .Parameters.Append .CreateParameter("@IVA105", adDouble, adParamInput, , CDbl(lblIva105.Caption))
    .Parameters.Append .CreateParameter("@Descuento", adDouble, adParamInput, , CDbl(lblDescuento.Caption))
    .Parameters.Append .CreateParameter("@RetenIBR", adDouble, adParamInput, , NumSeguro(lblPERCP.Caption))
    .Parameters.Append .CreateParameter("@NetoNoGrav", adDouble, adParamInput, , CDbl(lblNetoNoGravado.Caption))
    .Parameters.Append .CreateParameter("@valorDesc", adDouble, adParamInput, , Null)
    .Parameters.Append .CreateParameter("@TasaIB", adDouble, adParamInput, , NumSeguro(Lblvalortasaiibb.Caption))
    .Parameters.Append .CreateParameter("@ImpReci", adDouble, adParamInput, , 0)

    .Parameters.Append .CreateParameter("@Bultos", adInteger, adParamInput, , Null)
    .Parameters.Append .CreateParameter("@Observ", adVarChar, adParamInput, 200, Null)
    .Parameters.Append .CreateParameter("@ob2", adVarChar, adParamInput, 200, Null)
    .Parameters.Append .CreateParameter("@ob3", adVarChar, adParamInput, 200, Null)
    .Parameters.Append .CreateParameter("@ValorAsegurado", adDouble, adParamInput, , Null)
    .Parameters.Append .CreateParameter("@Kilos", adDouble, adParamInput, , Null)
    .Parameters.Append .CreateParameter("@Tipo", adInteger, adParamInput, , 2)
    .Parameters.Append .CreateParameter("@VendFact", adInteger, adParamInput, , IIf(IsNumeric(Me.lblcodvendedor.Caption) = True, Me.lblcodvendedor.Caption, 0))
    .Parameters.Append .CreateParameter("@TranspFact", adInteger, adParamInput, , IIf(IsNumeric(frmTRANSPORTEPORFACTURA.Lblcodtransporte.Caption) = True, frmTRANSPORTEPORFACTURA.Lblcodtransporte.Caption, 0))
    .Parameters.Append .CreateParameter("@chofer", adInteger, adParamInput, , IIf(IsNumeric(frmTRANSPORTEPORFACTURA.lblcodchofer.Caption) = True, frmTRANSPORTEPORFACTURA.lblcodchofer.Caption, 0))
    .Parameters.Append .CreateParameter("@patente", adVarChar, adParamInput, 50, frmTRANSPORTEPORFACTURA.txtpatente.Text)
    .Parameters.Append .CreateParameter("@ProvEnt", adVarChar, adParamInput, 50, Me.txtprovdeentrega.Text)
    .Parameters.Append .CreateParameter("@LocEnt", adVarChar, adParamInput, 50, Me.txtlocdeentrega.Text)
    .Parameters.Append .CreateParameter("@Orddecompra", adVarChar, adParamInput, 20, Null)
    .Parameters.Append .CreateParameter("@Nroliquidacion", adVarChar, adParamInput, 20, Null)
    .Parameters.Append .CreateParameter("@Nropedido", adVarChar, adParamInput, 20, Null)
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
    ' ===== datos agregados del comprobante =====
    .Parameters.Append .CreateParameter("@Efectivo", adDouble, adParamInput, , IIf(ComboCondVta.Text = "Efectivo", dblTotal, 0))
    .Parameters.Append .CreateParameter("@AsocTipo", adVarChar, adParamInput, 5, TCAsoc)
    .Parameters.Append .CreateParameter("@AsocNroSuc", adVarChar, adParamInput, 8, txtDAPvta.Text)
    .Parameters.Append .CreateParameter("@AsocNrocpte", adVarChar, adParamInput, 50, txtDANroComprobante.Text)
    .Parameters.Append .CreateParameter("@ModifId", adInteger, adParamInput, , IIf(modif = True, idcomprobante, 0))
    
    .Parameters.Append .CreateParameter("@IdComprobante", adInteger, adParamOutput)
    .Parameters.Append .CreateParameter("@NroComprobante", adVarChar, adParamOutput, 20)

    .Execute , , adExecuteNoRecords

    idcomprobante = .Parameters("@IdComprobante").Value
    txtnrofact.Text = .Parameters("@NroComprobante").Value

End With

Call ArtXFact(idcomprobante)
Call actualizocheques(idcomprobante)

'Call ProximoNroCompbte   ' ya no: el incremento de NroFact lo hace el SP

MousePointer = vbNormal
MsgBox "Nota de Debito Ingresada Correctamente", vbInformation, "Aviso"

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
Private Sub ArtXFact(Id As Long)

Dim nDesp As Long
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim sql As String

    'ssql = " DELETE  * From Clientes WHERE  Clientes.id  = " & Id
    'Conn.Execute ssql

sql = "delete from artxfact where idcompbte=" & Id
conn.Execute sql

sql = "select * from artxfact"
rs.Open sql, conn, adOpenDynamic, adLockOptimistic
For nDesp = 1 To Me.gridDetalle.Rows - 1
    If Len(Trim(gridDetalle.TextMatrix(nDesp, 2))) > 0 Then
        With rs
            .AddNew
                
                !Idcompbte = Id
                !fecha = Me.TextFecha.Text
                !nrocompbte = Me.txtnrofact.Text
                !tipo = 2
                !letra = UCase(Me.TextLetra.Text)
                !Idart = IIf(gridDetalle.TextMatrix(nDesp, 0) <> "", CLng(gridDetalle.TextMatrix(nDesp, 0)), 0)
                !Codigoart = IIf(gridDetalle.TextMatrix(nDesp, 2) <> "", gridDetalle.TextMatrix(nDesp, 2), " ")
                !descripcion = gridDetalle.TextMatrix(nDesp, 3)
                !cantidad = IIf(gridDetalle.TextMatrix(nDesp, 5) = "", 0, CInt(gridDetalle.TextMatrix(nDesp, 5)))
                !IVA = IIf(gridDetalle.TextMatrix(nDesp, 9) = "", 0, gridDetalle.TextMatrix(nDesp, 9))
                !PU = CDbl(gridDetalle.TextMatrix(nDesp, 7))
                If Len(Trim$(gridDetalle.TextMatrix(nDesp, 6))) = 0 Then
                    gridDetalle.TextMatrix(nDesp, 6) = 0
                End If
                If Len(Trim$(gridDetalle.TextMatrix(nDesp, 8))) = 0 Then
                    gridDetalle.TextMatrix(nDesp, 8) = 0
                End If
                !bonif = CDbl(gridDetalle.TextMatrix(nDesp, 8))
                !importe = CDbl(gridDetalle.TextMatrix(nDesp, 10))
                !Anulado = False
                !Eliminado = "N"
                !Bultos = IIf(gridDetalle.TextMatrix(nDesp, 11) = "", 0, gridDetalle.TextMatrix(nDesp, 11))
                !Lote = IIf(gridDetalle.TextMatrix(nDesp, 12) = "", "", gridDetalle.TextMatrix(nDesp, 12))
                !Partida = IIf(gridDetalle.TextMatrix(nDesp, 13) = "", "", gridDetalle.TextMatrix(nDesp, 13))
                !UnidadVta = IIf(gridDetalle.TextMatrix(nDesp, 14) = "", "", gridDetalle.TextMatrix(nDesp, 14))
                
                'MsgBox gridDetalle.TextMatrix(nDesp, 13)
                
                If IsNumeric(gridDetalle.TextMatrix(nDesp, 15)) = True Then
                    !idr = CDbl(gridDetalle.TextMatrix(nDesp, 15))
                End If
                
                
                '!EMPRESA = "1 - TODOMOTOR"
                !flato = IIf(Principal.lblflato.BorderStyle = 1, 1, 0)
                
                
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
                    !fecha = Me.TextFecha.Text
                    !tipo = 3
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
                    
                    !Lote = IIf(gridDetalle.TextMatrix(nDesp, 10) = "", "", gridDetalle.TextMatrix(nDesp, 10))
                    !Partida = IIf(gridDetalle.TextMatrix(nDesp, 11) = "", "", gridDetalle.TextMatrix(nDesp, 11))
                    !UnidadVta = IIf(gridDetalle.TextMatrix(nDesp, 12) = "", "", gridDetalle.TextMatrix(nDesp, 12))
                    !Anulado = False
                    
                    !CodArt = gridDetalle.TextMatrix(nDesp, 2)
                    !descripcion = gridDetalle.TextMatrix(nDesp, 3)
                    !cantidad = IIf(gridDetalle.TextMatrix(nDesp, 4) = "", 0, gridDetalle.TextMatrix(nDesp, 4))
                    !EOS = "E"
                    '!EMPRESA = "1 - TODOMOTOR"
                    !flato = IIf(Principal.lblflato.BorderStyle = 1, 1, 0)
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
sql = " Select * from Ctacte where NroSuc = '" & txtsucufact.Text & "' AND Nrofact = '" & txtnrofact.Text & "' AND Tipo = 2 AND Letra = '" & TextLetra.Text & "'  AND flato = " & lblflato.BorderStyle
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
        
        If TextLetra.Text = "A" Then
            
            sql = " UPDATE Nrofact SET Nrofact.NroFact = [Nrofact].[Nrofact]+1 " & _
                  " WHERE (((Nrofact.Flato)= 0 ) AND (( Nrofact.Tipo)= 2 )) "
            conn.Execute sql
        
        Else
            
            sql = " UPDATE Nrofact SET Nrofact.NroFact = [Nrofact].[Nrofact]+1 " & _
                  " WHERE (((Nrofact.Flato)= 0 ) AND (( Nrofact.Tipo)= 7 )) "
            conn.Execute sql
        
        End If

End If



End Sub



Private Sub SeteoGridBusqueda()
 With grdbusqueda
    .Cols = 6
    .Rows = 1
    .Col = 0
    .Row = 0
    .ColWidth(0) = 100
    .Text = ""
    .Col = 1
    .ColWidth(1) = 1100
    .Text = "Fecha"
    .Col = 2
    .ColWidth(2) = 4000
    .ColAlignment(2) = 1
    .Text = "Cliente"
    
    .Col = 3
    .ColWidth(3) = 2000
    .Text = "Número"
    
    .Col = 4
    .ColWidth(4) = 1000
    .Text = "Cond. Vta."
    
    .Col = 5
    .ColWidth(5) = 1500
    .Text = "Importe"
 End With
End Sub






Private Sub VolcarDatosAPantalla()

Dim sql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset


FEAutorizado = False



If grdbusqueda.Rows > 1 Then
    sql = "select * from ctacte where id=" & grdbusqueda.TextMatrix(grdbusqueda.Row, 0)
    rs.Open sql, conn, adLockOptimistic
    If (rs.BOF And rs.EOF) = False Then
        
        Me.txtnombredecliente.Text = IIf(IsNull(rs!Nombre), "", rs!Nombre)
        codigo2 = 0
        idclientefc = rs!idcliente
        codigo2 = rs!codigo
        
        If idclientefc > 0 Then
            fccliente = True
        End If
        
        Me.lblcodcliente.Caption = rs!codigo
        txtdomicilio.Text = IIf(IsNull(rs!Domicilio), "", rs!Domicilio)
        Textlocalidad.Text = IIf(IsNull(rs!Localidad), "", rs!Localidad)
        TextCodigoPos.Text = IIf(IsNull(rs!CodigoPos), "", rs!CodigoPos)
        TextProvin.Text = IIf(IsNull(rs!Provincia), "", rs!Provincia)
        
        'If Len(Trim$(rs!NroCuit)) = 13 Then
            TextCuit.Text = rs!NroCuit     'IIf(IsNull(rs!NroCuit), "  -        - ", Format(rs!NroCuit, "##-########-##"))
        'End If
        
        ComboIva.Text = IIf(IsNull(rs!CondIVA), "", rs!CondIVA)
        TextFecha.Text = IIf(IsNull(rs!fecha), "", rs!fecha)
        txtnrofact.Text = IIf(IsNull(rs!nrocompbte), "", rs!nrocompbte)
        TextLetra.Text = IIf(IsNull(rs!letra), "", rs!letra)
        Texttelefono.Text = IIf(IsNull(rs!Teleffact), "", rs!Teleffact)
        If NumSeguro(rs!efectivo) <> 0 Or StrComp(CStr(IIf(IsNull(rs!CondVta), "", rs!CondVta)), "Contado", vbTextCompare) = 0 Then
            ComboCondVta.Text = "Efectivo"
        Else
            ComboCondVta.Text = IIf(IsNull(rs!CondVta), "", rs!CondVta)
        End If
        ComboCondPago.Text = IIf(IsNull(rs!CondPago), "", rs!CondPago)
        
        If rs!cuotas >= 1 Then
            ComboCuotas.Text = IIf(IsNull(rs!cuotas), "", rs!cuotas)
        End If
        
        'If Len(Trim$(Rs!nomtarj)) > 4 Then
            
        If Not IsNull(rs!nomtarj) Then
            If Len(Trim$(rs!nomtarj)) > 4 Then
                ComboNomTarj.Text = IIf(IsNull(rs!nomtarj), "", rs!nomtarj)
            End If
        End If
        
        TextNroTarj.Text = IIf(IsNull(rs!nrotarj), "", rs!nrotarj)
        TextEntrega.Text = IIf(IsNull(rs!lugent), "", rs!lugent)
        
        
        
        lblTotal.Caption = IIf(IsNull(rs!total), 0, rs!total)
        lblTotal.Caption = Format(lblTotal.Caption, fmtNro)
        lblSubTotal1.Caption = IIf(IsNull(rs.Fields("Neto2desc")), 0, rs.Fields("Neto2desc"))
        lblSubTotal1.Caption = Format(lblSubTotal1.Caption, fmtNro)
        lblSubtotal2.Caption = IIf(IsNull(rs.Fields("Neto")), 0, rs.Fields("Neto"))
        lblSubtotal2.Caption = Format(lblSubtotal2.Caption, fmtNro)
        
        Me.lblNetoNoGravado.Caption = IIf(IsNull(rs.Fields("NetoNoGrav")), 0, rs.Fields("NetoNoGrav"))
        lblNetoNoGravado.Caption = Format(lblNetoNoGravado.Caption, fmtNro)
        
        
        
        lblIva21.Caption = rs.Fields("iva21").Value
        lblIva21.Caption = Format(lblIva21.Caption, fmtNro)
        lblIva105.Caption = rs.Fields!iva105
        lblIva105.Caption = Format(lblIva105.Caption, fmtNro)
        
        lblDescuento.Caption = rs.Fields!Descuento
        lblDescuento.Caption = Format(lblDescuento.Caption, fmtNro)
        
        
        
        
        Me.lblPERCP.Caption = rs.Fields("Retenibr").Value
        Me.lblPERCP.Caption = Format(lblPERCP.Caption, fmtNro)
        
        
        Lblvalortasaiibb.Caption = rs.Fields("tasaIB").Value
        Me.Lblvalortasaiibb.Caption = Format(Lblvalortasaiibb.Caption, fmtNro)
        
        
        Me.Chckproductos.Value = 0
        Me.ChckServicios.Value = 0
        
        If IsNull(rs.Fields!TipofactPS) = False Then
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
        
        
        If IsNull(rs.Fields!FServDesde) = False Then
            Me.DTPservdesde.Value = rs.Fields!FServDesde
        End If
        
        If IsNull(rs.Fields!FSerHasta) = False Then
            Me.DTPservHasta.Value = rs.Fields!FSerHasta
        End If
        
        If IsNull(rs.Fields!FVtodepago) = False Then
            Me.DTPVtodepago.Value = rs.Fields!FVtodepago
        End If
        
        If IsNull(rs.Fields!cae) = False Then
            FEAutorizado = True
        End If

        Me.txtsucufact.Text = IIf(IsNull(rs!NroSuc), "0000", rs!NroSuc)
        
        CmbTipo.Text = "Nota de Débito"
        
        txtDAPvta.Text = IIf(IsNull(rs!AsocNroSuc), "", rs!AsocNroSuc)
        txtDANroComprobante.Text = IIf(IsNull(rs!AsocNroCpte), "", rs!AsocNroCpte)
        
        If IsNull(rs.Fields!AsocTipo) = False Then
            Call cargaTipoDocAsociado(rs.Fields!AsocTipo)
        
        End If

        
        
        
        
        Call muestravend(rs.Fields("VendFact").Value)
        Call muestraTransporte(rs.Fields("TranspFact").Value)
        Call muestrachofer(rs.Fields("chofer").Value)
        
        txtprovdeentrega.Text = IIf(IsNull(rs!ProvEnt), "", rs!ProvEnt)
        txtlocdeentrega.Text = IIf(IsNull(rs!LocEnt), "", rs!LocEnt)
        frmTRANSPORTEPORFACTURA.txtpatente.Text = IIf(IsNull(rs!patente), "", rs!patente)
        
        idcomprobante = grdbusqueda.TextMatrix(grdbusqueda.Row, 0)
        
        Call CrgoCmbNroSuc(rs!letra, rs!NroSuc, Me.lblflato.BorderStyle)
        
        
        Call CargoArticulos(grdbusqueda.TextMatrix(grdbusqueda.Row, 0))
        
        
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

sql = "select * from artXFact where idcompbte=" & Id

If Principal.lblflato.BorderStyle = 0 Then
    rs.Open sql, conn, adLockOptimistic
Else
    rs.Open sql, conn, adLockOptimistic
End If

If (rs.BOF And rs.EOF) = False Then
    rs.MoveFirst
    Do While Not rs.EOF
        i = i + 1
        gridDetalle.TextMatrix(i, 0) = IIf(IsNull(rs!Idart) = False, rs!Idart, 0)
        gridDetalle.TextMatrix(i, 1) = i
        gridDetalle.TextMatrix(i, 2) = rs!Codigoart
        gridDetalle.TextMatrix(i, 3) = rs!descripcion
        
        gridDetalle.TextMatrix(i, 4) = ""
        
        gridDetalle.TextMatrix(i, 5) = rs!cantidad
        
        gridDetalle.TextMatrix(i, 7) = rs!PU
        gridDetalle.TextMatrix(i, 7) = Format(gridDetalle.TextMatrix(i, 7), fmtNro)
        
        gridDetalle.TextMatrix(i, 8) = rs!bonif
        gridDetalle.TextMatrix(i, 8) = Format(gridDetalle.TextMatrix(i, 8), fmtNro)
        
        
        gridDetalle.TextMatrix(i, 9) = rs!IVA
        
        gridDetalle.TextMatrix(i, 10) = rs!importe
        gridDetalle.TextMatrix(i, 10) = Format(gridDetalle.TextMatrix(i, 10), fmtNro)
        
        
        gridDetalle.TextMatrix(i, 11) = IIf(IsNull(rs.Fields("Bultos").Value) = False, rs.Fields("Bultos").Value, "")
        gridDetalle.TextMatrix(i, 12) = IIf(IsNull(rs.Fields("Lote").Value) = False, rs.Fields("Lote").Value, "")
        gridDetalle.TextMatrix(i, 13) = IIf(IsNull(rs.Fields("Partida").Value) = False, rs.Fields("Partida").Value, "")
        gridDetalle.TextMatrix(i, 14) = IIf(IsNull(rs.Fields("UnidadVta").Value) = False, rs.Fields("UnidadVta").Value, "")
        gridDetalle.TextMatrix(i, 15) = IIf(IsNull(rs.Fields("idr").Value) = False, rs.Fields("idr").Value, 0)
        
        
        
        rs.MoveNext
    Loop
End If
SSTab1.TabEnabled(1) = True


End Sub









Private Sub txtDANroComprobante_KeyPress(KeyAscii As Integer)



If InStr("0123456789" & Chr(8), Chr(KeyAscii)) = 0 Then KeyAscii = 0



End Sub

Private Sub txtDANroComprobante_LostFocus()

With txtDANroComprobante
    .Text = Format(.Text, "00000000")
End With


End Sub

Private Sub txtDAPvta_KeyPress(KeyAscii As Integer)



If InStr("0123456789" & Chr(8), Chr(KeyAscii)) = 0 Then KeyAscii = 0




End Sub

Private Sub txtDAPvta_LostFocus()

With txtDAPvta
    .Text = Format(.Text, "0000")
End With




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

Private Sub ImprimirFactLPT1()
    
Dim BL As String
Dim nMaxfila As Integer
Dim nMax As Integer
Dim nDesp As Integer

Dim nomb As String


BL$ = "                                                                                                            "
    
'Open "LPT1:" For Output As #1
    
    Open "C:\Capitan.txt" For Output As #1
    
    'Print #1, String(1, " ");
    'Print #1, String(120, "_")
    'Print #1, Spc(100); "FACTURA Nro " & "0001-" & FormFac.EtiNroFact.Caption
    'Left((FormFac.TextLocal.Text & "  " & FormFac.TextCodigoPos.Text + BL$), 74);
    'Print #1, Spc(4); Left((FormFac.TextDomic.Text + BL$), 74);
    
    Print #1, Chr(27); "@"
    Print #1, ""    ' 1
    Print #1, Spc(6); "0001 - " & txtnrofact.Text    ' 2
    
    Print #1, "" ' 3
    Print #1, "" ' 4
    Print #1, "" ' 5
    
    
    
    Print #1, Spc(54); "FECHA  " & TextFecha.Text     '6
    
    Print #1, "" ' 7
    Print #1, "" '8
    Print #1, "" '9
    Print #1, "" ' 10
    Print #1, "" ' 11
    'Print #1, Chr(13)
    
    
    
    
    'If GetRightCode(Me.ComboCli.Text) = "" Then
    '    nomb = ComboCli.Text
    
    'Else
    '    nomb = GetLeftCode(Me.ComboCli.Text)
    'End If
    
    
    
    Print #1, "" ' 12
    
    
    
    If Not nomb = "S/N" Then
        Print #1, Spc(6); UCase(nomb)    ' 13
        
        Print #1, Spc(6); Left(UCase(Me.txtdomicilio.Text) + BL$, 34);
        Print #1, Spc(1); UCase(Me.Texttelefono.Text)       '14
        
        'Print #1, Spc(47); "VENDEDOR : " & Left(UCase(CmbvijFact.Text), 7) ' 15
        Print #1, "" ' 15
        
        
        Print #1, Spc(6); Left(UCase(Me.Textlocalidad.Text) + BL$, 25);
        Print #1, Spc(1); Left("C. P. " & UCase(Me.TextCodigoPos.Text) + BL$, 18);
        Print #1, Spc(1); UCase(Me.TextProvin.Text)     '16
    Else
        Print #1, "" ' 13
        Print #1, "" ' 14
        Print #1, "" ' 15
        Print #1, "" ' 16
    End If
    
    
    
    Print #1, "" ' 17
    
    
    Print #1, Spc(6); Left(UCase(Me.ComboIva.Text) + BL$, 22);
    Print #1, Spc(1); Left(UCase(Me.TextCuit.Text) + BL$, 32)   '18
    
    
    'Print #1, Spc(1); UCase(frmfactura.txtnroremito) ' 18
    
    Print #1, "" ' 19
    
    
    
    
    
    Print #1, Spc(15); UCase(Me.ComboCondVta.Text) & "  " & UCase(Me.ComboCondPago.Text)  ' 20
    
    'Print #1, String(1, " ");
    'Print #1, String(128, "_")
    
    Print #1, "" ' 21
    Print #1, "" ' 22
    Print #1, "" ' 23
    Print #1, "" ' 24
    
    '.TextMatrix(0, 0) = ""
    '.TextMatrix(0, 1) = "Fila"
    '.TextMatrix(0, 2) = "Código"
    '.TextMatrix(0, 3) = "Descripción"
    '.TextMatrix(0, 4) = "Cant"
    '.TextMatrix(0, 5) = "P. de Lista"
    '.TextMatrix(0, 6) = "Bonif."
    '.TextMatrix(0, 7) = "Importe"
    '.TextMatrix(0, 8) = "Importe"
    '.TextMatrix(0, 9) = "Bonificación"
    '.TextMatrix(0, 10) = "Gravado"

    nMax = gridDetalle.Rows - 1
    For nDesp = 1 To nMax
        If gridDetalle.TextMatrix(nDesp, 2) <> "" Then
            Print #1, Spc(0); Left(IIf(gridDetalle.TextMatrix(nDesp, 2) <> "", gridDetalle.TextMatrix(nDesp, 2), " ") + BL$, 8);
            
            'If Not gridDetalle.TextMatrix(nDesp, 1) = "" Then
            '    Dim rsM As dao.Recordset
            '    Dim sqlM As String
                
            '    sqlM = "SELECT Articulos.Codigo, Articulos.Des, MarcasArticulos.marcanombre  " & _
                       "FROM MarcasArticulos INNER JOIN Articulos ON MarcasArticulos.ID = Articulos.IdMarcaArticulo " & _
                       "WHERE  Articulos.Codigo = '" & gridDetalle.TextMatrix(nDesp, 1) & "'"
                  
            '      Set rsM = Db.OpenRecordset(sqlM, dbOpenSnapshot)
             '   If rsM.RecordCount > 0 Then
             '       Print #1, Spc(1); Left(gridDetalle.TextMatrix(nDesp, 2) + BL$, 27) & Left(" " & rsM.Fields("marcanombre") + BL$, 10);
             '   End If
             '   rsM.Close
            'Else
                Print #1, Spc(1); Left(gridDetalle.TextMatrix(nDesp, 3) + BL$, 38);
            'End If
            
            
            
            
            
            
            
            
            Print #1, Spc(0); Left(IIf(gridDetalle.TextMatrix(nDesp, 4) = "", 0, gridDetalle.TextMatrix(nDesp, 4)) + BL$, 3);
            
            
            If IsNumeric(gridDetalle.TextMatrix(nDesp, 6)) = True Then
                Print #1, Spc(1); Left(IIf(gridDetalle.TextMatrix(nDesp, 5) = "", 0, CDbl(gridDetalle.TextMatrix(nDesp, 5))) & IIf(CDbl(gridDetalle.TextMatrix(nDesp, 6)) > 0, "-" & Int(gridDetalle.TextMatrix(nDesp, 6)) & "%", "") + BL$, 13);
            Else
                Print #1, Spc(1); Left(IIf(gridDetalle.TextMatrix(nDesp, 5) = "", 0, CDbl(gridDetalle.TextMatrix(nDesp, 5))) + BL$, 13);
            End If
            
            Print #1, Spc(0); CDbl(gridDetalle.TextMatrix(nDesp, 7))           '        Left(IIf(gridDetalle.TextMatrix(nDesp, 5) = "", 0, gridDetalle.TextMatrix(nDesp, 5)) + BL$, 16);         ' 25
            
            '.CurrentX = 17
            'Printer.Print Val(gridDetalle.TextMatrix(nDesp, 7))
            
            nMaxfila = nMaxfila + 1
        
        End If
    
    Next
    
    nDesp = nMaxfila
    nMaxfila = 0
    For nMaxfila = nDesp To 12
        Print #1, ""
    Next
    '1 X 26
    '2 X 27
    '3 X 28
    '4 X 29
    '5 X 30
    '6 X 31
    '7 X 32
    '8 X 33
    '9 X 34
    '10 X 35
    '11 X 36
    '12 X 37
    
    
    'Print #1, Spc(0); UCase(txtObservaciones.Text)  '38
    'Print #1, ""

    
    Print #1, ""   '38
    
    
    Print #1, ""   '39
        
    
    
    Print #1, ""   '40
    
    
    Print #1, ""  ' 41
    
    
    Print #1, Spc(0); Left(Format(lblSubTotal1.Caption, fmtIMPORTE2) + BL$, 12);
    Print #1, Spc(1); " - " & Left(Format(lblDescuento.Caption, fmtIMPORTE2) + BL$, 15);
    Print #1, Spc(1); Left(Format(lblSubtotal2.Caption, fmtIMPORTE2) + BL$, 11);
    Print #1, Spc(1); Left(Format(lblIva21.Caption, fmtIMPORTE2) + BL$, 8);
    Print #1, Spc(6); Left(Format(lblIva105.Caption, fmtIMPORTE2) + BL$, 10);
    Print #1, Spc(1); Format(lblTotal.Caption, fmtIMPORTE2)    ' 42
    
    
    
    
    
    
    
    
    Dim I10 As Integer
    For I10 = 1 To 17
        Print #1, ""
    Next I10
    
    '1 X 43
    '2 X 44
    '3 X 45
    '4 X 46
    '5 X 47
    '6 X 48
    '7 X 49
    '8 X 50
    '9 X 51
    '10 X 52
    '11 X 53
    '12 X 54
    '13 X 55
    '14 X 56
    '15 X 57
    '16 X 58
    '17 X 59
    
    
Close #1
    

End Sub


Private Function cargovendedor()


Dim sql As String

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset


sql = " SELECT Vendedor.Codigo, Vendedor.Nombre, Clientes.id, Clientes.CodCli, Clientes.Activo, Vendedor.PorcInic, Vendedor.comisionvta " & _
      " FROM Clientes INNER JOIN Vendedor ON Clientes.Vendedor = Vendedor.Codigo " & _
      " WHERE  Clientes.id = " & idclientefc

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
      " WHERE  Clientes.id  = " & idclientefc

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




Private Sub txtsucufact_LostFocus()
    Me.txtsucufact.Text = Format(Me.txtsucufact.Text, "0000")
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
        If Not IsNull(rs.Fields("RazonSoc").Value) Then
            lblclientebusqueda.Caption = rs.Fields("RazonSoc").Value & "-" & rs.Fields("CodCli").Value
        End If
    End If
    rs.Close
End Function











Private Sub IMPFACTPQSC1ND()



Dim aux  As String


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
    If Me.TextLetra.Text = "A" Then
        
        .CurrentY = 1.5
        .CurrentX = 2
        sTemp = " NOTA DE DEBITO "
        Printer.Print sTemp
        
        .CurrentY = 3.8
        .CurrentX = 13.8
        sTemp = Left$(Me.TextFecha.Text, 2)
        Printer.Print sTemp;
        .CurrentX = 15
        sTemp = Mid$(Me.TextFecha.Text, 4, 2)
        Printer.Print sTemp;
        .CurrentX = 16.2
        sTemp = Mid$(Me.TextFecha.Text, 7, 4)
        Printer.Print sTemp
    
        .CurrentY = 2.5
        .CurrentX = 2
        sTemp = "E-mail: contacto@pqssa.com"
        Printer.Print sTemp
    
        '.CurrentY = 4
        '.CurrentX = 8.5
        'sTemp = "II.BB.: CM 902-789367-5"
        'Printer.Print sTemp
    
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
    
        .CurrentY = 7.8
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
    
        Cont = 3
        While Not Right(Left(ComboCondPago.Text, Cont), 3) = " - "
            Cont = Cont + 1
        Wend
    
        sTemp = Right(Me.ComboCondPago.Text, Len(Me.ComboCondPago.Text) - Cont)
        Printer.Print sTemp;

        .CurrentX = 10.5
        sTemp = Me.lblcodcliente.Caption
        Printer.Print sTemp
    
        '.CurrentX = 17.5
        'sTemp = Me.txtnroremito
        'Printer.Print sTemp
    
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
            If Not gridDetalle.TextMatrix(nDesp, 8) = "" Then
                Printer.Font.Size = 11
                Printer.Font.Bold = True
            
                'sTemp = gridDetalle.TextMatrix(nDesp, 4)
                'Printer.CurrentX = 2
                'Printer.Print sTemp;
                
                aux = Right("00,000.00", Len(Format(gridDetalle.TextMatrix(nDesp, 4), "#,##0.00")))
                Printer.CurrentX = 1.3 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
                Printer.Print Format(gridDetalle.TextMatrix(nDesp, 4), "#,##0.00");

                
                sTemp = ""
            
                If Not gridDetalle.TextMatrix(nDesp, 12) = "UN" Then
                    sTemp = gridDetalle.TextMatrix(nDesp, 12)
                Else
                    sTemp = "     "
                End If
            
                sTemp = sTemp & "." & gridDetalle.TextMatrix(nDesp, 3)
                Printer.CurrentX = 3.7
                Printer.Print sTemp;
                
                
                If gridDetalle.TextMatrix(nDesp, 2) <> "0" Then
                
                sTemp = gridDetalle.TextMatrix(nDesp, 2)
                Printer.CurrentX = 12
                Printer.Print sTemp;
                
                End If
            
                'sTemp = gridDetalle.TextMatrix(nDesp, 5) & IIf(CDbl(gridDetalle.TextMatrix(nDesp, 6)) > 0, " -" & gridDetalle.TextMatrix(nDesp, 6), "")
                
                
                aux = Right("00,000.00", Len(Format(gridDetalle.TextMatrix(nDesp, 5), "#,##0.00")))
                Printer.CurrentX = 14 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
                Printer.Print Format(gridDetalle.TextMatrix(nDesp, 5), "#,##0.00");
                
                
                
                If CDbl(gridDetalle.TextMatrix(nDesp, 6)) > 0 Then
                
                aux = Right("00,000.00", Len(Format(gridDetalle.TextMatrix(nDesp, 6), "#,##0.00")))
                Printer.CurrentX = 15.5 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
                Printer.Print Format(gridDetalle.TextMatrix(nDesp, 6), "#,##0.00");
                
                End If
                
                aux = Right("00,000.00", Len(Format(gridDetalle.TextMatrix(nDesp, 8), "#,##0.00")))
                Printer.CurrentX = 17.5 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
                Printer.Print Format(gridDetalle.TextMatrix(nDesp, 8), "#,##0.00")
                
            End If
        Next nDesp
    
        .CurrentY = 17.4
        .CurrentX = 10.8
        Printer.Print "21"
    
        .CurrentY = 18.3
        
        '.CurrentX = 1.8
        'Printer.Print Me.lblSubTotal1.Caption & IIf(CDbl(lblDescuento.Caption) > 0, " -" & lblDescuento.Caption, "");
        
        
        If CDbl(Me.lblSubTotal1.Caption) = 0 Then
        
            aux = Right("00,000.00", Len(Format(Me.lblNetoNoGravado.Caption, "#,##0.00")))
            Printer.CurrentX = 1.5 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
            Printer.Print Format(Me.lblNetoNoGravado.Caption, "#,##0.00");
        
        
        Else
            
            aux = Right("00,000.00", Len(Format(Me.lblSubTotal1.Caption, "#,##0.00")))
            Printer.CurrentX = 1.5 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
            Printer.Print Format(Me.lblSubTotal1.Caption, "#,##0.00");

            aux = Right("00,000.00", Len(Format(Me.lblNetoNoGravado.Caption, "#,##0.00")))
            Printer.CurrentX = 4 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
            Printer.Print "No Grav" & Format(Me.lblNetoNoGravado.Caption, "#,##0.00");

        End If
        
        
        
        '.CurrentX = 5
        'Printer.Print lblPERCP.Caption;    ' nose que es esto todavia
        
        
        
        aux = Right("00,000.00", Len(Format(Me.lblPERCP.Caption, "#,##0.00")))
        Printer.CurrentX = 7 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
        Printer.Print Format(Me.lblPERCP.Caption, "#,##0.00");
        
        
        
        
        
        '.CurrentX = 10.5
        'Printer.Print Me.lbliva21.Caption;
        
        
        aux = Right("00,000.00", Len(Format(Me.lblIva21.Caption, "#,##0.00")))
        Printer.CurrentX = 10.5 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
        Printer.Print Format(Me.lblIva21.Caption, "#,##0.00");
        
        
        
        
        aux = Right("00,000.00", Len(Format(Me.lblIva105.Caption, "#,##0.00")))
        Printer.CurrentX = 13.5 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
        Printer.Print Format(Me.lblIva105.Caption, "#,##0.00");

        
        
        
        
        '.CurrentX = 17.5
        'Printer.Print Me.lblTotal.Caption
        
        aux = Right("00,000.00", Len(Format(Me.lblTotal.Caption, "#,##0.00")))
        Printer.CurrentX = 17.5 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
        Printer.Print Format(Me.lblTotal.Caption, "#,##0.00")
        
        
        
        
        
    Else
    
        .CurrentY = 1.5
        .CurrentX = 2
        sTemp = " NOTA DE DEBITO "
        Printer.Print sTemp
        
        .CurrentY = 3.5
        .CurrentX = 13.8
        sTemp = Left$(Me.TextFecha.Text, 2)
        Printer.Print sTemp;
        
        .CurrentX = 15
        sTemp = Mid$(Me.TextFecha.Text, 4, 2)
        Printer.Print sTemp;
        
        .CurrentX = 16.2
        sTemp = Mid$(Me.TextFecha.Text, 7, 4)
        Printer.Print sTemp
    
        .CurrentY = 2.6
        .CurrentX = 2
        sTemp = "E-mail: contacto@pqssa.com"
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
    
        .CurrentY = 7.9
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
    
        Cont = 3
        While Not Right(Left(ComboCondPago.Text, Cont), 3) = " - "
            Cont = Cont + 1
        Wend
    
        sTemp = Right(Me.ComboCondPago.Text, Len(Me.ComboCondPago.Text) - Cont)
        Printer.Print sTemp;

        .CurrentX = 10.5
        sTemp = Me.lblcodcliente.Caption
        Printer.Print sTemp
    
    
    
        .CurrentY = 10.4
    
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
            If Not gridDetalle.TextMatrix(nDesp, 8) = "" Then
                Printer.Font.Size = 11
                Printer.Font.Bold = True
                
                aux = Right("00,000.00", Len(Format(gridDetalle.TextMatrix(nDesp, 4), "#,##0.00")))
                Printer.CurrentX = 1.3 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
                Printer.Print Format(gridDetalle.TextMatrix(nDesp, 4), "#,##0.00");
                
                sTemp = ""
            
                If Not gridDetalle.TextMatrix(nDesp, 12) = "UN" Then
                    sTemp = gridDetalle.TextMatrix(nDesp, 12)
                Else
                    sTemp = "     "
                End If
            
                sTemp = sTemp & "." & gridDetalle.TextMatrix(nDesp, 3)
                Printer.CurrentX = 3.7
                Printer.Print sTemp;
                
                
                If gridDetalle.TextMatrix(nDesp, 2) <> "0" Then
                
                sTemp = gridDetalle.TextMatrix(nDesp, 2)
                Printer.CurrentX = 12
                Printer.Print sTemp;
                
                End If
            
                'sTemp = gridDetalle.TextMatrix(nDesp, 5) & IIf(CDbl(gridDetalle.TextMatrix(nDesp, 6)) > 0, " -" & gridDetalle.TextMatrix(nDesp, 6), "")
                
                
                aux = Right("00,000.00", Len(Format(gridDetalle.TextMatrix(nDesp, 5), "#,##0.00")))
                Printer.CurrentX = 14 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
                Printer.Print Format(gridDetalle.TextMatrix(nDesp, 5), "#,##0.00");
                
                
                
                If CDbl(gridDetalle.TextMatrix(nDesp, 6)) > 0 Then
                
                aux = Right("00,000.00", Len(Format(gridDetalle.TextMatrix(nDesp, 6), "#,##0.00")))
                Printer.CurrentX = 15.5 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
                Printer.Print Format(gridDetalle.TextMatrix(nDesp, 6), "#,##0.00");
                
                End If
                
                aux = Right("00,000.00", Len(Format(gridDetalle.TextMatrix(nDesp, 8), "#,##0.00")))
                Printer.CurrentX = 17.5 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
                Printer.Print Format(gridDetalle.TextMatrix(nDesp, 8), "#,##0.00")
            
            End If
        Next nDesp
    
        
        .CurrentY = 17.5
        aux = Right("00,000.00", Len(Format(Me.lblPERCP.Caption, "#,##0.00")))
        Printer.CurrentX = 3 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
        Printer.Print "Percepción IIBB " & Format(Me.lblPERCP.Caption, "#,##0.00");
        
        .CurrentY = 18.1
        aux = Right("00,000.00", Len(Format(Me.lblTotal.Caption, "#,##0.00")))
        Printer.CurrentX = 17.5 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
        Printer.Print Format(Me.lblTotal.Caption, "#,##0.00");

        
        
        
    End If
    
    
    
    
    .EndDoc
End With

End Sub





Private Sub ImprimirNDCapitan()
    

Dim cLinea As String
Dim cCli As String
Dim cCod As String
Dim cDesc As String
Dim cUnit As String
Dim cCant As String
Dim cImp As String
Dim nLineas As Long
Dim giva As String
Dim nMax As Integer
    
Dim Desp As Integer
    
Dim nDesp As Integer
    
    
    'IMPRIME FACTURA
    '========================================================================================
    
    Open "LPT1" For Output As #1
  
     'Open "C:\Capitan.txt" For Output As #1
    
    'ENCABEZADO
  
    Print #1, Chr(13)   '1
    Print #1, Chr(13)   '2
    Print #1, Chr(13)  '3
    Print #1, Chr(13)  '4
    Print #1, Prn(Space(57) & Me.TextFecha.Text)   '5
    Print #1, Chr(13)  '6
    Print #1, Chr(13)  '7
    Print #1, Chr(13)  '8
    Print #1, Chr(13)  '9
      
    Print #1, PrnInit  '10
    'Stop
    
    Print #1, Prn(Space(10) & lblcodcliente.Caption & " - " & txtnombredecliente.Text)                     ' 11
    
    'Print #1, Prn(Space(10) & txtnombredecliente.Text)    ' 11
    
    Print #1, Chr(13)   '12
    

    Print #1, Prn(Space(10) & Left(txtdomicilio.Text & Space(50), 50) & Textlocalidad.Text)  '13
    Print #1, Chr(13)  '14
    
    Print #1, Space(10) & Prn(Left(Me.ComboIva.Text & Space(50), 50) & TextCuit.Text)  '15
    Print #1, Space(20) & "CONTADO"   '16
    
    Print #1, Chr(13) '17
    Print #1, Chr(13)  '18
    Print #1, Chr(13)  '19
    Print #1, Chr(13)  '20
    
    'CUERPO
    
    
    
    
    
    
    'nMaxfila = 1
    
    nLineas = 1
    nMax = gridDetalle.Rows - 1
    For Desp = 1 To nMax
        If Len(Trim$(gridDetalle.TextMatrix(Desp, 2))) > 0 Then
            
            cCod = Left(gridDetalle.TextMatrix(Desp, 2) & "          ", 5)
            cDesc = Left(gridDetalle.TextMatrix(Desp, 3) & "                                        ", 40)
            cUnit = Right("          " & gridDetalle.TextMatrix(Desp, 7), 5)
            cCant = Left(gridDetalle.TextMatrix(Desp, 5) & "          ", 10)
            cImp = Right("          " & gridDetalle.TextMatrix(Desp, 10), 10)
            
            cLinea = Prn(Space(5) & cCant & cDesc & cUnit & cImp)
            
            
            
            Print #1, cLinea
            
            Print #1, ""
            nLineas = nLineas + 2
        End If
    
    Next Desp
    
    For nDesp = 1 To (19 - nLineas)
        Print #1, Chr(13)
    Next
    
    'PIE
    
    'neto# = CCur(lblSubtotal2.Caption)
    
    'percepIIBB# = IIf(CDbl(lblPERCP.Caption) > 0, CDbl(lblPERCP.Caption), 0)
    
    
    '1 x 21
    '2 x 22
    '3 x 23
    '4 x 24
    '5 x 25
    '6 x 26
    '7 x 27
    '8 x 28
    '9 x 29
    '10 x 30
    '11 x 31
    '12 x 32
    '13 x 33
    '14 x 34
    '15 x 35
    '16 x 36
    '17 x 37
    '18 x 38
    '19 x 39
    
    
    
    Print #1, ""            '40
    
    'Print #1, Space(60) & Right("        " & Format(lblSubtotal2.Caption, "##,##0.00"), 10)     '41
    'Print #1, Chr(13)    '42
    
    
    Print #1, Space(60) & Right("        " & Format(lblNetoNoGravado.Caption, "##,##0.00"), 10)     '41
    Print #1, Space(60) & Right("        " & Format(lblSubtotal2.Caption, "##,##0.00"), 10)     '41
    
    
    
    
    If CDbl(Me.lblIva21.Caption) > 0 Then
        Print #1, Space(57); 21 & "%" & Right("        " & Format(lblIva21.Caption, "##,##0.00"), 10)      '43
    ElseIf CDbl(Me.lblIva105.Caption) > 0 Then
        Print #1, Space(55); 10.5 & "%" & Right("      " & Format(Me.lblIva105.Caption, "##,##0.00"), 10)
    End If
    
    'Print #1, Space(57); giva & "%" & Right("        " & Format((neto# * (giva / 100)), "##,##0.00"), 10)
    'Print #1, Space(57); giva & "IVA" & Right("        " & Format((neto# * (giva / 100)), "##,##0.00"), 10)
    
    
    
    
    Print #1, Space(60) & Right("Pe. IIBB" & Format(lblPERCP.Caption, "##,##0.00"), 10)     '44
    Print #1, Space(60) & Right("        " & Format(Me.lblTotal.Caption, "##,##0.00"), 10)  '45
    
    Print #1, ""    '46
    Print #1, ""    '47
    Print #1, ""    '47
    Print #1, ""    '48
    
    'Print #1, Chr(13)
    'Print #1, Chr(13)
    
    
    Close #1
    
    
    
    
    
    
    
    
    

End Sub


Private Function Prn(StrFuente As String) As String
Dim Str As String
Dim nDesp As Long
Dim nMax As Long
Dim cChar As String

    nMax = Len(StrFuente)
    Str = ""
    For nDesp = 1 To nMax
        cChar = Mid(StrFuente, nDesp, 1)
        
        If cChar = "Ñ" Then
            cChar = Chr(165)
        
        ElseIf cChar = "ñ" Then
            cChar = Chr(164)
        
        ElseIf cChar = Chr(186) Then
            cChar = Chr(167)
            
        End If
        Str = Str & cChar
    Next
    
    Prn = Str

    
End Function


Function PrnInit() As String
    PrnInit = Chr(27) & Chr(64)
    
End Function


Private Sub actualizocheques(Id As Long)

Dim nDesp As Long
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim sql As String
Dim fecha As String

fecha = Format(Me.TextFecha.Text, "yyyymmdd")


For nDesp = 1 To Me.gridDetalle.Rows - 1
    If IsNumeric(gridDetalle.TextMatrix(nDesp, 0)) Then
        sql = " UPDATE ChequexReci SET ChequexReci.Utilizado = 'S' , ChequexReci.NroND = " & Id & "   , ChequexReci.AQuien =  'ND Nro  " & Me.txtnrofact.Text & "'  , ChequexReci.FechaSalida = '" & fecha & "' " & _
              " WHERE  ChequexReci.ID = " & CLng(Me.gridDetalle.TextMatrix(nDesp, 0))
        
        conn.Execute sql
    End If
Next nDesp


End Sub


Private Sub txtbusNroSuc_KeyPress(KeyAscii As Integer)
If InStr("0123456789" & Chr(8), Chr(KeyAscii)) = 0 Then KeyAscii = 0
End Sub

Private Sub txtbusNroSuc_LostFocus()
Me.txtbusNroSuc.Text = Format(txtbusNroSuc.Text, "0000")
End Sub


Private Sub LoarCMBTipoDocAsociado()

With Me.cmbDATipoDoc
    
    .Clear
    
    .AddItem "FCA"
    .ItemData(.ListCount - 1) = 1
    .AddItem "FCB"
    .ItemData(.ListCount - 1) = 6
    .AddItem "NCA"
    .ItemData(.ListCount - 1) = 2
    .AddItem "NCB"
    .ItemData(.ListCount - 1) = 7
    
End With

End Sub



Private Sub cargaTipoDocAsociado(i As String)

With cmbDATipoDoc
    Select Case i
        Case 1
            .Text = "FCA"
        Case 2
            .Text = "NCA"
        Case 6
            .Text = "FCB"
        Case 7
            .Text = "NCB"
    End Select
End With

End Sub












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
          " From pass as u " & _
          " Inner join PuestosVentaXComprobantes as  p  ON p.IdPuesto = u.IdPuesto " & _
          " Inner Join Nrofact as n ON n.Sucursal = p.sucursal " & _
          " Where u.IdUser  = " & nIdGLOBAL_ActualUser & _
          " AND n.Tipo = 2 " & _
          " AND n.Flato = " & Me.lblflato.BorderStyle & _
          " AND u.IdPuesto = " & nIdGLOBAL_ActualPuesto
        
    
    rs.Open sql, conn, adOpenStatic, adLockOptimistic
    Do While Not rs.EOF
        CmbNroSuc.AddItem IIf(IsNull(rs!sucursal), "", rs!sucursal)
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

sql = " Select * from NroFact where tipo = " & IIf(letra = "A", 2, 7) & " AND sucursal = " & suc & " AND flato = " & Me.lblflato.BorderStyle

rs.Open sql, conn, adLockOptimistic

If (rs.BOF And rs.EOF) Then
    Me.CmbNroSuc.ListIndex = 0  '(Otro)
End If

End Sub






Private Function aplicaNroseguniva(condicIncrip As String, NSuc As Integer, nflato As Integer)

Dim sql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset
 
    sql = " SELECT tipo, sucursal, compbte, nroFact, flato " & _
          " From Nrofact " & _
          " WHERE tipo = " & IIf(nflato = 1, 1, IIf(condicIncrip = "1" Or condicIncrip = "4", 2, 7)) & _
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




