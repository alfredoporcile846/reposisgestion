VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmordpago 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Ordenes de Pago"
   ClientHeight    =   8085
   ClientLeft      =   2025
   ClientTop       =   2535
   ClientWidth     =   9480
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
   Icon            =   "Ordpago.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   8085
   ScaleWidth      =   9480
   Visible         =   0   'False
   Begin VB.CommandButton cmdreimprimo 
      Caption         =   "Reeimprimir"
      Height          =   375
      Left            =   6720
      TabIndex        =   54
      Top             =   7560
      Width           =   1455
   End
   Begin VB.CommandButton cmdsalir 
      Cancel          =   -1  'True
      Caption         =   "Salir"
      Height          =   375
      Left            =   8280
      TabIndex        =   52
      Top             =   7560
      Width           =   1095
   End
   Begin VB.CommandButton cmdnuevo 
      Caption         =   "Nuevo"
      Height          =   375
      Left            =   3840
      TabIndex        =   51
      Top             =   7560
      Width           =   1095
   End
   Begin VB.CommandButton cmdeliminar 
      Caption         =   "Eliminar OP"
      Height          =   375
      Left            =   5040
      TabIndex        =   50
      Top             =   7560
      Width           =   1575
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   7335
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   14895
      _ExtentX        =   26273
      _ExtentY        =   12938
      _Version        =   393216
      Style           =   1
      Tab             =   1
      TabHeight       =   520
      TabCaption(0)   =   "Orden de Pago"
      TabPicture(0)   =   "Ordpago.frx":0442
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "BtnSiguiente"
      Tab(0).Control(1)=   "Frameterceros"
      Tab(0).Control(2)=   "txtimporteapagar"
      Tab(0).Control(3)=   "btnaplicar"
      Tab(0).Control(4)=   "Command2"
      Tab(0).Control(5)=   "cmdborraritem"
      Tab(0).Control(6)=   "Frame1"
      Tab(0).Control(7)=   "Frame2"
      Tab(0).Control(8)=   "Label17"
      Tab(0).Control(9)=   "Label3"
      Tab(0).Control(10)=   "EtiTotal"
      Tab(0).ControlCount=   11
      TabCaption(1)   =   "Detalle"
      TabPicture(1)   =   "Ordpago.frx":045E
      Tab(1).ControlEnabled=   -1  'True
      Tab(1).Control(0)=   "Label11"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).Control(1)=   "lblterceros"
      Tab(1).Control(1).Enabled=   0   'False
      Tab(1).Control(2)=   "Label9"
      Tab(1).Control(2).Enabled=   0   'False
      Tab(1).Control(3)=   "lblpropios"
      Tab(1).Control(3).Enabled=   0   'False
      Tab(1).Control(4)=   "lblcheques"
      Tab(1).Control(4).Enabled=   0   'False
      Tab(1).Control(5)=   "lblEfectivo"
      Tab(1).Control(5).Enabled=   0   'False
      Tab(1).Control(6)=   "lbltotal"
      Tab(1).Control(6).Enabled=   0   'False
      Tab(1).Control(7)=   "Label7"
      Tab(1).Control(7).Enabled=   0   'False
      Tab(1).Control(8)=   "Label13"
      Tab(1).Control(8).Enabled=   0   'False
      Tab(1).Control(9)=   "Label14"
      Tab(1).Control(9).Enabled=   0   'False
      Tab(1).Control(10)=   "Label31"
      Tab(1).Control(10).Enabled=   0   'False
      Tab(1).Control(11)=   "GridCheques"
      Tab(1).Control(11).Enabled=   0   'False
      Tab(1).Control(12)=   "cmdborrarcheque"
      Tab(1).Control(12).Enabled=   0   'False
      Tab(1).Control(13)=   "cmdcargarcheque"
      Tab(1).Control(13).Enabled=   0   'False
      Tab(1).Control(14)=   "Frame3"
      Tab(1).Control(14).Enabled=   0   'False
      Tab(1).Control(15)=   "Frame7"
      Tab(1).Control(15).Enabled=   0   'False
      Tab(1).Control(16)=   "btnguardar"
      Tab(1).Control(16).Enabled=   0   'False
      Tab(1).ControlCount=   17
      TabCaption(2)   =   "Búsqueda de Ordenes de Pago"
      TabPicture(2)   =   "Ordpago.frx":047A
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "lblresultados"
      Tab(2).Control(1)=   "Frame4"
      Tab(2).Control(2)=   "btnBuscar"
      Tab(2).Control(3)=   "Frame5"
      Tab(2).ControlCount=   4
      Begin VB.CommandButton BtnSiguiente 
         Caption         =   "&Siguiente >>"
         Height          =   375
         Left            =   -67080
         TabIndex        =   87
         Top             =   6120
         Width           =   1335
      End
      Begin VB.Frame Frameterceros 
         Height          =   3495
         Left            =   -74880
         TabIndex        =   85
         Top             =   2400
         Width           =   9135
         Begin MSComctlLib.ListView ListView1 
            Height          =   3255
            Left            =   60
            TabIndex        =   86
            Top             =   120
            Width           =   9015
            _ExtentX        =   15901
            _ExtentY        =   5741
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
      Begin VB.CommandButton btnguardar 
         BackColor       =   &H00C0E0FF&
         Caption         =   "Grabar/Imprimir"
         Height          =   435
         Left            =   6840
         Style           =   1  'Graphical
         TabIndex        =   80
         Top             =   5880
         Width           =   2295
      End
      Begin VB.TextBox txtimporteapagar 
         Alignment       =   1  'Right Justify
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
         Left            =   -74880
         Locked          =   -1  'True
         TabIndex        =   74
         Text            =   "0.00"
         Top             =   6360
         Visible         =   0   'False
         Width           =   2655
      End
      Begin VB.CommandButton btnaplicar 
         Caption         =   "&Aplicar el pago a los comprobantes"
         Enabled         =   0   'False
         Height          =   540
         Left            =   -63720
         TabIndex        =   73
         Top             =   2160
         Width           =   1695
      End
      Begin VB.CommandButton Command2 
         Caption         =   "&Agregar Comprobante"
         Height          =   435
         Left            =   -63840
         TabIndex        =   72
         Top             =   4560
         Visible         =   0   'False
         Width           =   2055
      End
      Begin VB.Frame Frame7 
         Height          =   1935
         Left            =   0
         TabIndex        =   62
         Top             =   3720
         Width           =   5415
         Begin VB.Label lblgantotalretenido 
            Alignment       =   1  'Right Justify
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   3000
            TabIndex        =   70
            Top             =   1320
            Width           =   1935
         End
         Begin VB.Label lblgantotalretacumulado 
            Alignment       =   1  'Right Justify
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   3000
            TabIndex        =   69
            Top             =   960
            Width           =   1935
         End
         Begin VB.Label Label30 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Total Actual"
            ForeColor       =   &H80000008&
            Height          =   240
            Left            =   60
            TabIndex        =   68
            Top             =   600
            Width           =   1260
         End
         Begin VB.Label Label29 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Total a Retener"
            ForeColor       =   &H80000008&
            Height          =   240
            Left            =   60
            TabIndex        =   67
            Top             =   1320
            Width           =   2900
         End
         Begin VB.Label Label28 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Total Retenido Acumulado"
            ForeColor       =   &H80000008&
            Height          =   240
            Left            =   60
            TabIndex        =   66
            Top             =   960
            Width           =   2900
         End
         Begin VB.Label Label27 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Total Acumulado"
            ForeColor       =   &H80000008&
            Height          =   240
            Left            =   60
            TabIndex        =   65
            Top             =   240
            Width           =   2900
         End
         Begin VB.Label lblgantotalacumulado 
            Alignment       =   1  'Right Justify
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   3000
            TabIndex        =   64
            Top             =   240
            Width           =   1935
         End
         Begin VB.Label lblgantotalactual 
            Alignment       =   1  'Right Justify
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   3000
            TabIndex        =   63
            Top             =   600
            Width           =   1935
         End
      End
      Begin VB.Frame Frame3 
         Height          =   855
         Left            =   5520
         TabIndex        =   59
         Top             =   3720
         Width           =   3615
         Begin VB.CommandButton btnaplicaiibb 
            BackColor       =   &H00C0E0FF&
            Caption         =   "Ret. IIBB (Tasa)"
            Height          =   255
            Left            =   1920
            Style           =   1  'Graphical
            TabIndex        =   77
            Top             =   120
            Width           =   1575
         End
         Begin VB.Label Lblvalortasaiibb 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "0"
            ForeColor       =   &H80000008&
            Height          =   225
            Left            =   120
            TabIndex        =   82
            Top             =   480
            Width           =   1215
         End
         Begin VB.Label lbliibb 
            Alignment       =   1  'Right Justify
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   1800
            TabIndex        =   61
            Top             =   480
            Width           =   1695
         End
         Begin VB.Label Label21 
            Caption         =   "Ret. IIBB:"
            ForeColor       =   &H000000FF&
            Height          =   255
            Left            =   120
            TabIndex        =   60
            Top             =   120
            Width           =   915
         End
      End
      Begin VB.CommandButton cmdborraritem 
         Caption         =   "&Quitar Comprobante"
         Height          =   435
         Left            =   -63840
         TabIndex        =   53
         Top             =   5160
         Visible         =   0   'False
         Width           =   2055
      End
      Begin VB.Frame Frame5 
         Height          =   4575
         Left            =   -74880
         TabIndex        =   38
         Top             =   1800
         Width           =   9015
         Begin MSFlexGridLib.MSFlexGrid grdbusqueda 
            Height          =   4095
            Left            =   120
            TabIndex        =   39
            Top             =   240
            Width           =   8775
            _ExtentX        =   15478
            _ExtentY        =   7223
            _Version        =   393216
         End
      End
      Begin VB.CommandButton btnBuscar 
         Caption         =   "Buscar"
         Height          =   825
         Left            =   -66960
         Picture         =   "Ordpago.frx":0496
         Style           =   1  'Graphical
         TabIndex        =   37
         Top             =   840
         Width           =   1020
      End
      Begin VB.Frame Frame4 
         Height          =   1215
         Left            =   -74880
         TabIndex        =   31
         Top             =   600
         Width           =   7695
         Begin VB.CommandButton btnquitarnombre 
            Height          =   315
            Left            =   6960
            Picture         =   "Ordpago.frx":0A93
            Style           =   1  'Graphical
            TabIndex        =   58
            Top             =   720
            Width           =   375
         End
         Begin VB.CommandButton Command1 
            Caption         =   "..."
            Height          =   315
            Left            =   6720
            TabIndex        =   56
            Top             =   720
            Width           =   255
         End
         Begin VB.TextBox txtproveddorbus 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Left            =   2400
            TabIndex        =   55
            Top             =   720
            Width           =   4335
         End
         Begin VB.TextBox txtbuscoop 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Left            =   4800
            TabIndex        =   33
            Top             =   240
            Width           =   1935
         End
         Begin VB.TextBox txtbuscofecha 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Left            =   1560
            TabIndex        =   32
            Top             =   240
            Width           =   1575
         End
         Begin VB.Label lblclaveproveedorbus 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Left            =   1560
            TabIndex        =   57
            Top             =   720
            Width           =   855
         End
         Begin VB.Label Label15 
            Caption         =   "Proveedor:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Left            =   120
            TabIndex        =   36
            Top             =   720
            Width           =   1455
         End
         Begin VB.Label Label6 
            Caption         =   "Orden Nº:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Left            =   3360
            TabIndex        =   35
            Top             =   240
            Width           =   1575
         End
         Begin VB.Label Label5 
            Caption         =   "Fecha:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Left            =   240
            TabIndex        =   34
            Top             =   240
            Width           =   855
         End
      End
      Begin VB.CommandButton cmdcargarcheque 
         Caption         =   "Cargar Cheque"
         Height          =   375
         Left            =   6000
         TabIndex        =   30
         Top             =   2640
         Width           =   1575
      End
      Begin VB.CommandButton cmdborrarcheque 
         Caption         =   "Eliminar Cheque"
         Height          =   375
         Left            =   7560
         TabIndex        =   27
         Top             =   2640
         Width           =   1575
      End
      Begin VB.Frame Frame1 
         Height          =   975
         Left            =   -74880
         TabIndex        =   8
         Top             =   360
         Width           =   9135
         Begin VB.TextBox txtnroretiibb 
            Alignment       =   1  'Right Justify
            Height          =   360
            Left            =   7200
            TabIndex        =   78
            Top             =   480
            Width           =   1695
         End
         Begin VB.OptionButton Option1 
            Caption         =   "Pago anticipado"
            Height          =   195
            Left            =   120
            TabIndex        =   75
            Top             =   600
            Visible         =   0   'False
            Width           =   2655
         End
         Begin VB.TextBox textfecha 
            Alignment       =   1  'Right Justify
            Height          =   360
            Left            =   960
            TabIndex        =   10
            Top             =   120
            Width           =   1575
         End
         Begin VB.TextBox textnrorden 
            Alignment       =   1  'Right Justify
            Height          =   360
            Left            =   7200
            TabIndex        =   9
            Top             =   120
            Width           =   1695
         End
         Begin VB.Label Label19 
            Alignment       =   1  'Right Justify
            Caption         =   "Nro.Ret.IIBB:"
            Height          =   240
            Left            =   4500
            TabIndex        =   79
            Top             =   480
            Width           =   2600
         End
         Begin VB.Label Label2 
            Caption         =   "Fecha:"
            Height          =   240
            Left            =   120
            TabIndex        =   12
            Top             =   140
            Width           =   855
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            Caption         =   "Nro. de Orden de Pago:"
            Height          =   240
            Left            =   4500
            TabIndex        =   11
            Top             =   140
            Width           =   2600
         End
      End
      Begin VB.Frame Frame2 
         Height          =   1095
         Left            =   -74880
         TabIndex        =   1
         Top             =   1320
         Width           =   9135
         Begin VB.CheckBox CheckSNganancias 
            Caption         =   "Aplicar si no retiene sobre impuesto a las ganancias"
            Height          =   255
            Left            =   240
            TabIndex        =   81
            Top             =   720
            Width           =   5535
         End
         Begin VB.TextBox txtnombrEPROV 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Left            =   3360
            TabIndex        =   48
            Top             =   360
            Width           =   3375
         End
         Begin VB.CommandButton btnaddprov 
            Caption         =   "..."
            Height          =   315
            Left            =   6720
            TabIndex        =   47
            Top             =   360
            Width           =   255
         End
         Begin VB.TextBox Txtcreditototal 
            Height          =   375
            Left            =   6720
            TabIndex        =   42
            Text            =   "0"
            Top             =   2760
            Visible         =   0   'False
            Width           =   1335
         End
         Begin VB.Frame Frame6 
            Height          =   375
            Left            =   8880
            TabIndex        =   44
            Top             =   2160
            Width           =   735
            Begin VB.Label Label18 
               BackColor       =   &H000000FF&
               Caption         =   "Total Créditos a compensar:"
               Height          =   255
               Left            =   3000
               TabIndex        =   46
               Top             =   360
               Visible         =   0   'False
               Width           =   1575
            End
            Begin VB.Label Label16 
               BackColor       =   &H0000C000&
               Caption         =   "Tenía a favor"
               Height          =   255
               Left            =   480
               TabIndex        =   45
               Top             =   120
               Visible         =   0   'False
               Width           =   1335
            End
         End
         Begin VB.CheckBox chkadelanto 
            Caption         =   "Adelanto"
            Height          =   255
            Left            =   240
            TabIndex        =   29
            Top             =   2280
            Width           =   1215
         End
         Begin VB.ComboBox Combofact 
            Height          =   315
            Left            =   5640
            TabIndex        =   4
            Tag             =   "id"
            Top             =   2280
            Width           =   2895
         End
         Begin VB.TextBox textacobrar 
            Height          =   285
            Left            =   4200
            TabIndex        =   3
            Top             =   2280
            Visible         =   0   'False
            Width           =   1095
         End
         Begin VB.ComboBox combotipoprov 
            Height          =   315
            Left            =   240
            Style           =   2  'Dropdown List
            TabIndex        =   2
            Top             =   360
            Width           =   2175
         End
         Begin VB.Label lblcuitprov 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            Height          =   375
            Left            =   7080
            TabIndex        =   84
            Top             =   360
            Width           =   1815
         End
         Begin VB.Label Label20 
            Caption         =   "CUIT:"
            Height          =   240
            Left            =   7080
            TabIndex        =   83
            Top             =   120
            Width           =   1815
         End
         Begin VB.Label lblcodPROV 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Left            =   2520
            TabIndex        =   49
            Top             =   360
            Width           =   855
         End
         Begin VB.Label lblcreditos 
            Caption         =   "0"
            Height          =   255
            Left            =   1440
            TabIndex        =   43
            Top             =   2280
            Visible         =   0   'False
            Width           =   975
         End
         Begin VB.Label lblimporteapagar 
            BorderStyle     =   1  'Fixed Single
            Caption         =   "0"
            Height          =   375
            Left            =   1920
            TabIndex        =   41
            Top             =   2160
            Width           =   1215
         End
         Begin VB.Label Label4 
            Caption         =   "A pagar:"
            Height          =   255
            Left            =   3360
            TabIndex        =   28
            Top             =   2280
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label12 
            Caption         =   "Tipo de Proveedor:"
            Height          =   240
            Left            =   240
            TabIndex        =   7
            Top             =   120
            Width           =   1815
         End
         Begin VB.Label Label10 
            Caption         =   "Proveedor:"
            Height          =   240
            Left            =   2520
            TabIndex        =   6
            Top             =   120
            Width           =   975
         End
         Begin VB.Label Label8 
            Caption         =   "Facturas, N. de Débito,N.Crédito :"
            Height          =   240
            Left            =   5640
            TabIndex        =   5
            Top             =   2040
            Width           =   2895
         End
      End
      Begin MSFlexGridLib.MSFlexGrid GridCheques 
         Height          =   2295
         Left            =   120
         TabIndex        =   16
         Top             =   360
         Width           =   9015
         _ExtentX        =   15901
         _ExtentY        =   4048
         _Version        =   393216
         Rows            =   15
         BackColorSel    =   -2147483625
         BackColorBkg    =   -2147483633
         FocusRect       =   0
         SelectionMode   =   1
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
      Begin VB.Label Label17 
         Alignment       =   1  'Right Justify
         Caption         =   "Total a pagar:"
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
         Height          =   420
         Left            =   -63840
         TabIndex        =   76
         Top             =   1200
         Width           =   1815
      End
      Begin VB.Label Label31 
         Caption         =   "Ret. de Ganancias"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   0
         TabIndex        =   71
         Top             =   3480
         Width           =   3015
      End
      Begin VB.Label lblresultados 
         BorderStyle     =   1  'Fixed Single
         Height          =   375
         Left            =   -74880
         TabIndex        =   40
         Top             =   6600
         Width           =   2295
      End
      Begin VB.Label Label14 
         Caption         =   "Total pagado:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   5520
         TabIndex        =   26
         Top             =   4800
         Width           =   1695
      End
      Begin VB.Label Label13 
         Caption         =   "Efectivo:"
         Height          =   240
         Left            =   15
         TabIndex        =   25
         Top             =   2760
         Width           =   960
      End
      Begin VB.Label Label7 
         Caption         =   "Cheques:"
         Height          =   360
         Left            =   15
         TabIndex        =   24
         Top             =   3120
         Width           =   960
      End
      Begin VB.Label lbltotal 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Left            =   5520
         TabIndex        =   23
         Top             =   5200
         Width           =   3615
      End
      Begin VB.Label lblEfectivo 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   1080
         TabIndex        =   22
         Top             =   2760
         Width           =   1575
      End
      Begin VB.Label lblcheques 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   1080
         TabIndex        =   21
         Top             =   3120
         Width           =   1575
      End
      Begin VB.Label lblpropios 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Height          =   345
         Left            =   7080
         TabIndex        =   20
         Top             =   3120
         Width           =   1695
      End
      Begin VB.Label Label9 
         Caption         =   "Propios"
         Height          =   345
         Left            =   6000
         TabIndex        =   19
         Top             =   3120
         Width           =   1095
      End
      Begin VB.Label lblterceros 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Height          =   345
         Left            =   3960
         TabIndex        =   18
         Top             =   3120
         Width           =   1575
      End
      Begin VB.Label Label11 
         Caption         =   "Terceros"
         Height          =   345
         Left            =   2880
         TabIndex        =   17
         Top             =   3120
         Width           =   1095
      End
      Begin VB.Label Label3 
         Caption         =   "Total a pagar:"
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
         Height          =   375
         Left            =   -74880
         TabIndex        =   14
         Top             =   6000
         Visible         =   0   'False
         Width           =   1695
      End
      Begin VB.Label EtiTotal 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   -62760
         TabIndex        =   13
         Top             =   3480
         Width           =   2175
      End
   End
   Begin VB.Label lblFlato 
      Height          =   375
      Left            =   9000
      TabIndex        =   15
      Top             =   0
      Width           =   975
   End
End
Attribute VB_Name = "frmordpago"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Public restaadelanto, Tot As Double

Dim conn As New ADODB.Connection

Dim filas As Integer
Dim saldo As Currency
Dim lInEdit As Boolean
Dim lModificacion As Boolean
Dim Id As Long
Dim IDprov As Long


Const fmtNro = "####,##0.00"

Const Iva As Double = 1.21

Dim retienesn As Boolean

Dim saldosiva As Double
Dim tasaret As Double

Dim Indice As Integer












Private Sub LimpioControles()

textnrorden.Text = ""
textfecha.Text = ""

Me.txtnroretiibb.Text = ""



lblcodPROV.Caption = ""
txtnombrEPROV.Text = ""

Me.lblcuitprov.Caption = ""

Combofact.Text = ""
chkadelanto.Value = 0
textacobrar.Text = ""
EtiTotal.Caption = Format(0, fmtNro)

'Call ClearGridrow0(gridrecibo)

ListView1.ListItems.Clear

lblEfectivo.Caption = Format(0, fmtNro)
lblcheques.Caption = Format(0, fmtNro)
lbltotal.Caption = Format(0, fmtNro)
GridCheques.Rows = 1
lblterceros.Caption = Format(0, fmtNro)
lblpropios.Caption = Format(0, fmtNro)


'lblbaseiibb.Caption = Format(0, fmtNro)

lbliibb.Caption = Format(0, fmtNro)
lblgantotalacumulado.Caption = Format(0, fmtNro)
lblgantotalactual.Caption = Format(0, fmtNro)
lblgantotalretacumulado.Caption = Format(0, fmtNro)
lblgantotalretenido.Caption = Format(0, fmtNro)
lbltotal.Caption = Format(0, fmtNro)

Lblvalortasaiibb.Caption = Format(0, fmtNro)

txtimporteapagar.Text = Format(0, fmtNro)


combotipoprov.Clear
combotipoprov.AddItem "1 - Principal"
combotipoprov.AddItem "2 - Acreedores Vs"





End Sub













Private Sub btnaddprov_Click()
    If Len(combotipoprov.Text) > 0 Then
        OPIMPRIMIR = "ORPAGO"
        frmBUSPROVEEDORES.Show vbModal
        OPIMPRIMIR = ""
        Frame1.Enabled = False
        Call Detalleimputable
        txtimporteapagar.Enabled = True
        Me.btnaplicar.Enabled = True
    End If
End Sub




Private Sub btnaplicaiibb_Click()
    frmCALCULOIIBB.lblIDProvx = IDprov
    frmCALCULOIIBB.Show vbModal
    Call TotalesdeOP
    Call NroOrdendeiibb
End Sub

Private Sub btnaplicar_Click()
    
    Me.Frame2.Enabled = False
    
    
    Call imputopago
    Call TotalesdeOP
    
    
    If Me.CheckSNganancias.Value = 0 Then
        Call GetAcumuladoParaRetenciones
        Call TotalesdeOP
    End If
    
    
    If retienesn = True Then
        Call reteIIBBOP
        Call TotalesdeOP
        Call NroOrdendeiibb
    End If
    
    
    
    

End Sub

Private Sub btnBuscar_Click()
    Call busquedadeODPAGO
End Sub

Private Sub btnGuardar_Click()

Dim GrabOk As Integer
Dim Msg As String
Dim i As Integer

    '*******************
    'Control de errores.
    '*******************

    GrabOk = True
    '----------------
    'Datos en blanco.
    '----------------
    If textnrorden.Text = "" Then
        GrabOk = False
    End If
    If textfecha.Text = "" Then
        GrabOk = False
    End If
    
    If CDbl(Me.lblEfectivo.Caption) < 0 Then
        GrabOk = False
    End If
    
    If CDbl(Me.lbltotal.Caption) <= 0 Then
        GrabOk = False
    End If
    
    
    '=================
    'Grabar los datos.
    '=================
    
    If GrabOk Then
        Call GrabarOP
        If MsgBox("La operación finalizó exitosamente!!! ¿Imprimir OP?", vbInformation + vbYesNo, "Aviso") = vbYes Then
            Call printerOrdenPago
            If CDbl(lbliibb.Caption) > 0 Then
                For i = 1 To 2
                    Call ImprimoRetencionIIBB
                Next i
            End If
            If CDbl(lblgantotalretenido.Caption) > 0 Then
                For i = 1 To 2
                    Call ImprimoRetencionGana
                Next i
            End If
        End If
        Call LimpioControles
        Call EnableEdit(False)
        filas = 1
        Unload frmordpagocheques
    Else
        Msg = "Atención!!!" & Chr(13) & Chr(10)
        Msg = Msg & "Para poder efectuar la grabación del comprobante "
        Msg = Msg & "los siguientes datos deben estar completos:" & Chr(13) & Chr(10)
        Msg = Msg & "   - Nro. de Comprobante" & Chr(13) & Chr(10)
        Msg = Msg & "   - Fecha" & Chr(13) & Chr(10)
        Msg = Msg & "   - Proveedor" & Chr(13) & Chr(10)
        Msg = Msg & "   - Importe" & Chr(13) & Chr(10)
        Msg = Msg & Chr(13) & Chr(10) & "La operación queda cancelada."
        Beep
        MsgBox Msg, 4144, "Error"
    End If

End Sub




Private Sub btnquitarnombre_Click()

txtbuscofecha.Text = ""
txtbuscoop.Text = ""
lblclaveproveedorbus.Caption = ""
txtproveddorbus.Text = ""

End Sub

Private Sub BtnSiguiente_Click()

If lInEdit = True Then
    Call sumaapagar
End If

Me.SSTab1.Tab = 1


End Sub

Private Sub Command1_Click()
    
    OPIMPRIMIR = "ORPAGOBUS"
    frmBUSPROVEEDORES.Show vbModal
    OPIMPRIMIR = ""

End Sub



Private Sub Command2_Click()

FRMCOMPAORDENESDEPAGO.Show vbModal

End Sub







Private Sub CheckSNganancias_Click()

If Me.CheckSNganancias.Value = 1 Then
    'MsgBox "SI"
Else
    'MsgBox "NO"
    lblgantotalretenido.Caption = "0.00"
End If




End Sub

Private Sub chkadelanto_Click()


If Me.chkadelanto Then
    'gridrecibo.Row = filas
    'filas = filas + 1
    'gridrecibo.TextMatrix(gridrecibo.Row, 7) = 5
    'gridrecibo.TextMatrix(gridrecibo.Row, 6) = Me.Txtcreditototal
    'Call TotalAImputar
End If

End Sub

Private Sub cmdborrarcheque_Click()

'Call GridCheques.RemoveItem(GridCheques.RowSel)

Dim strMsg As String
Dim nDesp As Long
Dim nDesp2 As Long


If GridCheques.Rows > 1 Then

For nDesp = 1 To GridCheques.Cols - 1
    GridCheques.TextMatrix(GridCheques.RowSel, nDesp) = ""
Next
    
For nDesp2 = 1 To GridCheques.Rows - 1
    If nDesp2 < GridCheques.Rows - 1 Then
        If GridCheques.TextMatrix(nDesp2, 1) = "" Then
            If GridCheques.TextMatrix(nDesp2 + 1, 1) <> "" Then
                For nDesp = 1 To GridCheques.Cols - 1
                    GridCheques.TextMatrix(nDesp2, nDesp) = GridCheques.TextMatrix(nDesp2 + 1, nDesp)
                    GridCheques.TextMatrix(nDesp2 + 1, nDesp) = ""
                Next
            End If
        End If
    End If
Next


GridCheques.Rows = GridCheques.Rows - 1

End If

GridCheques.Highlight = flexHighlightNever



Call TotalesdeOP


End Sub

Private Sub cmdborraritem_Click()

'If gridrecibo.Rows > 1 Then
'    gridrecibo.RemoveItem (gridrecibo.Row)
'    filas = filas - 1
'    gridrecibo.Rows = gridrecibo.Rows + 1
   
    'Call TotalRC
    'Call SumarTotalesOP

'End If



End Sub

Private Sub cmdcargarcheque_Click()
    frmordpagocheques.Show vbModal
    
    Call TotalesdeOP
    
    
End Sub


Private Sub cmdeliminar_Click()
Dim sql As String
If Id > 0 Then
    
    Call LiberoChequesUsados
    
    sql = "Delete from comprobantesXOp where idop=" & Id & " AND  ComprobantesXOP.NroOP = '" & textnrorden.Text & "' "
    conn.Execute (sql)
    
    sql = "delete from chequexreciprov where idop=" & Id
    conn.Execute (sql)
    
    sql = "delete from operacionesbancarias where idop=" & Id
    conn.Execute (sql)

    sql = " UPDATE [Altas de Datos] SET [Altas de Datos].NETO = 0, [Altas de Datos].TOTAL = 0, [Altas de Datos].RETENIVA = 0, [Altas de Datos].RETENIBR = 0, [Altas de Datos].RETGANAN = 0, [Altas de Datos].IMPRECI = 0, [Altas de Datos].EFECTIVO = 0, [Altas de Datos].CHEQUES = 0, [Altas de Datos].Anulado = True , [Altas de Datos].Rg2784 = 0, [Altas de Datos].ChequesTerceros = 0, [Altas de Datos].ChequesPropios = 0, [Altas de Datos].coefIIBB = 0, [Altas de Datos].NetoIIBB = 0, [Altas de Datos].Tgacumulado = 0, [Altas de Datos].tgactual = 0, [Altas de Datos].tgretenido = 0 " & _
          " WHERE  [Altas de Datos].ID = " & Id
    
    conn.Execute (sql)
    
    MsgBox " La orden de pago se ha eliminado exitosamente", vbInformation, "Aviso"
    
    Call LimpioControles

End If
End Sub

Private Sub LiberoChequesUsados()

Dim sql As String
Dim i As Integer

For i = 1 To GridCheques.Rows - 1
    If GridCheques.TextMatrix(i, 6) = "Terceros" Then
        sql = "update chequexreci set utilizado='" & "N" & "' where id=" & CLng(GridCheques.TextMatrix(i, 0))
        conn.Execute (sql)
    End If
Next i



End Sub






Private Sub cmdnuevo_Click()


Id = 0
Call LimpioControles
Call EnableEdit(True)

Call NroOrden
Me.txtnroretiibb.Text = "00000000"

textfecha.Text = Date
lModificacion = False

Me.SSTab1.Tab = 0

End Sub

Private Sub cmdreimprimo_Click()
Dim i As Integer

Call printerOrdenPago

If CDbl(lbliibb.Caption) > 0 Then
    For i = 1 To 2
        Call ImprimoRetencionIIBB
    Next i
End If

If CDbl(lblgantotalretenido.Caption) > 0 Then
    For i = 1 To 2
        Call ImprimoRetencionGana
    Next i
End If

 
 
End Sub

Private Sub cmdSalir_Click()


If lInEdit Then
    Call LimpioControles
    Id = 0
    Call EnableEdit(False)
    Unload frmCALCULOIIBB
    Unload frmordpagocheques

    txtimporteapagar.Enabled = False
    Me.btnaplicar.Enabled = False
Else
    Unload frmCALCULOIIBB
    Unload frmordpagocheques

    Unload Me
End If
End Sub





Private Sub NroOrden()


Dim sql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset
    
sql = "select nrofact from nrofact where tipo=15"

If Principal.lblFlato.BorderStyle = 1 Then
    sql = " SELECT * From Nrofact WHERE  Nrofact.Tipo=16 "
End If
 
rs.Open sql, conn, adLockOptimistic
If (rs.BOF And rs.EOF) = False Then
    textnrorden.Text = Format(rs!Nrofact, "00000000")
End If

rs.Close


End Sub







Private Sub GrillaBusqueda()
'------------------
'Ancho de columnas.
'------------------
With grdbusqueda
    .Cols = 5
    .Rows = 1
    .ColWidth(0) = 100
    .ColWidth(1) = 1200
    .ColWidth(2) = 4200
    .ColWidth(3) = 1700
    .ColWidth(4) = 1200


    '-------------------
    'Nombre de columnas.
    '-------------------
    .Row = 0
    .Col = 0
    .Text = ""
    .Col = 1
    .Text = "Fecha"
    .Col = 2
    .Text = "Proveedor"
    .Col = 3
    .Text = "Nº Comprobante"
    .Col = 4
    .Text = "Importe"
End With

End Sub

Private Sub GrillaCheques()
With GridCheques
    .Font.Size = 10
    .Cols = 9
    .Rows = 1
    .ColWidth(0) = 100
    .ColWidth(6) = 1300
    .ColWidth(4) = 1900
    .ColWidth(1) = 1200
    .ColWidth(2) = 1200
    .ColWidth(3) = 1600
    .ColWidth(5) = 1200
    .ColWidth(7) = 0
    .ColWidth(8) = 0
    .Row = 0
    .Col = 0
    .Text = ""
    .Col = 6
    .Text = "Tipo Cheque"
    .Col = 3
    .Text = "Nº Cheque"
    .Col = 1
    .Text = "Fecha"
    .Col = 2
    .Text = "Fecha Pago Dif."
    
    .Col = 4
    .Text = "Banco"
    .Col = 5
    .Text = "Importe"
    
    .Col = 7
    .Text = "Flato"
    
    .Col = 8
    .Text = "CtaBria"




End With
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


'Dim rs As New ADODB.Recordset
'Set rs = New ADODB.Recordset

Call CenterWin(Me)


Call configgrid
Call GrillaCheques
Call GrillaBusqueda
'Call CargoSoloProveedores

combotipoprov.Clear
combotipoprov.AddItem "1 - Principal"
combotipoprov.AddItem "2 - Acreedores Vs"

filas = 1
saldo = 0

EtiTotal.Caption = "0.00"
lblEfectivo.Caption = "0.00"
lblcheques.Caption = "0.00"
lbltotal.Caption = "0.00"
lblterceros.Caption = "0.00"
lblpropios.Caption = "0.00"
SSTab1.Tab = 0

Call EnableEdit(False)

    Call PieDeFormulario(Me)
End Sub




Private Sub Form_Unload(Cancel As Integer)

    On Error Resume Next
    conn.Close


End Sub

Private Sub grdbusqueda_DblClick()

If grdbusqueda.Rows > 1 Then
    Call LimpioControles
    Call Cargardatos
    Call EnableEdit(False)
    SSTab1.Tab = 0
End If

End Sub







Private Sub ListView1_Click()
Me.Frame2.Enabled = False

'Call sumaapagar

End Sub

Private Sub SSTab1_Click(PreviousTab As Integer)

If Me.SSTab1.Tab = 1 Then
    If lInEdit = True Then
        Call sumaapagar
    End If
End If


End Sub

Private Sub textFecha_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
  textfecha.Text = Format(Now, "dd/mm/yyyy")
Else
    KeyAscii = fmtFecha(textfecha, KeyAscii)
End If
End Sub

Private Sub GrabarOP()

Dim i As Integer
Dim Id As Long
Dim total, Tot As Currency
Dim sql As String


Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset


If lModificacion Then
    sql = "select * from [altas de datos] where id= " & Id
    rs.Open sql, conn, adOpenDynamic, adLockOptimistic

Else
    sql = "select * from [altas de datos] "
    rs.Open sql, conn, adOpenDynamic, adLockOptimistic
    rs.AddNew
End If


' ////////////////////////////////////////////////////////////////
'For i = 1 To gridrecibo.Rows - 1
'    If gridrecibo.TextMatrix(i, 2) <> "" Then
'        'total = total + IIf((gridrecibo.TextMatrix(i, 7) = 1 Or gridrecibo.TextMatrix(i, 7) = 2), CCur(gridrecibo.TextMatrix(i, 5)), CCur(gridrecibo.TextMatrix(i, 5)) * -1)
'        total = total + CCur(gridrecibo.TextMatrix(i, 7))
'    End If
'Next

    'If total > Val(str(Me.txtadelanto.Text)) Then
    '        restaadelanto = Val(str(Me.txtadelanto.Text))
    '        tot = total - Me.txtadelanto
    'Else
    '        restaadelanto = total
    '        tot = 0
    'End If
    
' ////////////////////////////////////////////////////////////
    

For i = 1 To Me.ListView1.ListItems.Count
    If Me.ListView1.ListItems(i).Checked = True Then
        total = total + CDbl(ListView1.ListItems(i).ListSubItems(6).Text)
    End If
Next i














If Me.txtimporteapagar.Text > 0 Then
    With rs
        Id = rs!Id
        
        !flato = lblFlato.BorderStyle
        
        !Fecha = textfecha.Text
        !numero = textnrorden.Text
        
        !NUMEROIIBB = txtnroretiibb.Text
        
        
        
        !COMPBTE = "Orden de Pago"
        !tipoprove = combotipoprov.Text
        
        If Len(Trim$(lblcodPROV.Caption)) > 0 Then
            !Codigo = lblcodPROV.Caption
        Else
            !Codigo = "0"
        End If
        
        !IDprov = IDprov
        
        
        !RazonSocial = Me.txtnombrEPROV.Text
        !total = lbltotal.Caption
        
        If Len(Trim$(Me.lblcuitprov.Caption)) > 0 Then
            !Cuit = lblcuitprov.Caption
        End If
        
   
        !IMPRECI = 0 'tot
        !Tipo = 7
        !efectivo = lblEfectivo.Caption
        !cheques = lblcheques.Caption
        !chequespropios = lblpropios.Caption
        !chequesterceros = lblterceros.Caption
        !retenibr = Me.lbliibb.Caption
        !Rg2784 = Me.lblgantotalretenido.Caption
        
        
        If IsNumeric(frmCALCULOIIBB.txtcoeficienteiibb.Text) Then
            !coefIIBB = CDbl(frmCALCULOIIBB.txtcoeficienteiibb.Text)
        End If
        
        If IsNumeric(frmCALCULOIIBB.txtnetosiibb.Text) Then
            !NetoIIBB = CDbl(frmCALCULOIIBB.txtnetosiibb.Text)
        End If
        
        
        !Tgacumulado = CDbl(Me.lblgantotalacumulado.Caption)
        !tgactual = CDbl(Me.lblgantotalactual.Caption)
        !tgretenido = CDbl(Me.lblgantotalretacumulado.Caption)
        
        
        .Update
        .Close
    End With
       
       
       
    Call ComprobantesXOP(Id)
    Call Grabocheques(Id)
    Call OperacionesBancarias(Id)
    
    Call ActualizoSaldoComprobantes
    Call ProximoNroCompbte
    
    If CDbl(Me.txtnroretiibb.Text) > 0 Then
        Call ProximoNroIIBB
    End If

End If



End Sub
Private Sub ComprobantesXOP(Id As Long)

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim sql As String
Dim i As Integer



If lModificacion = True Then
    sql = "delete * from comprobantesxOP where idop=" & Id & " AND  ComprobantesXOP.NroOP = '" & textnrorden.Text & "'"
    conn.Execute (sql)
    sql = "select * from comprobantesxOP  "
    rs.Open sql, conn, adOpenDynamic, adLockOptimistic
Else
    sql = "select * from comprobantesxOP "
    rs.Open sql, conn, adOpenDynamic, adLockOptimistic
End If

'For i = 1 To Me.ListView1.ListItems.Count
'    If Me.ListView1.ListItems(i).Checked = True Then
'        txtimporteapagar.Text = CDbl(txtimporteapagar.Text) + CDbl(ListView1.ListItems(i).ListSubItems(6).Text)
'    End If
'Next i


For i = 1 To Me.ListView1.ListItems.Count
    If Me.ListView1.ListItems(i).Checked = True Then
        rs.AddNew
            rs!idop = Id
            rs!Idproveedor = IDprov
            rs!Idcompbte = CDbl(ListView1.ListItems(i).ListSubItems(1).Text)
            rs!Fecha = ListView1.ListItems(i).ListSubItems(2).Text
            rs!TipoComp = ListView1.ListItems(i).ListSubItems(3).Text
            rs!NroCompbte = ListView1.ListItems(i).ListSubItems(4).Text
            rs!Proveedor = "."
            
            'If rs!TipoComp = "NC" Or rs!TipoComp = "S. Ant." Then
            '    rs!Importe = (CDbl(ListView1.ListItems(i).ListSubItems(5).Text) * -1)
            '    rs!pagado = (CDbl(ListView1.ListItems(i).ListSubItems(6).Text) * -1)
            'Else
                rs!Importe = IIf(CDbl(ListView1.ListItems(i).ListSubItems(5).Text) < 0, (CDbl(ListView1.ListItems(i).ListSubItems(5).Text) * -1), CDbl(ListView1.ListItems(i).ListSubItems(5).Text))
                rs!pagado = IIf(CDbl(ListView1.ListItems(i).ListSubItems(6).Text) < 0, (CDbl(ListView1.ListItems(i).ListSubItems(6).Text) * -1), CDbl(ListView1.ListItems(i).ListSubItems(6).Text))     'ListView1.ListItems(i).ListSubItems(6).Text
            'End If
            
            rs!Tipo = 0
            rs!nroop = textnrorden.Text
        rs.Update
    End If
Next i
rs.Close


End Sub
Private Sub ActualizoSaldoComprobantes()


'Dim rs As New ADODB.Recordset
'Set rs = New ADODB.Recordset

'Dim sql As String
'Dim i As Integer
'Dim Importe As Double

    'For i = 1 To gridrecibo.Rows - 1
    '    If gridrecibo.TextMatrix(i, 5) <> "" And gridrecibo.TextMatrix(i, 2) <> "" Then
    '        Importe = gridrecibo.TextMatrix(i, 7)
    '        If Importe > 0 Then
    '            sql = "select impreci from [altas de datos] where id=" & gridrecibo.TextMatrix(i, 0)
    '            rs.Open sql, Conn, adOpenDynamic, adLockOptimistic
    '            If (rs.BOF And rs.EOF) = False Then
    '                rs!IMPRECI = rs!IMPRECI + Importe
    '                rs.Update
    '            End If
    '            rs.Close
    '        End If
    '    End If
    'Next





End Sub

Private Sub ProximoNroCompbte()

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim sql As String

sql = "select nrofact from nrofact where tipo=15"

If Principal.lblFlato.BorderStyle = 1 Then
    sql = " SELECT * From Nrofact WHERE  Nrofact.Tipo=16 "
End If

rs.Open sql, conn, adOpenDynamic, adLockOptimistic
If (rs.BOF And rs.EOF) = False Then
    rs!Nrofact = rs!Nrofact + 1
    rs.Update
End If
rs.Close

End Sub



Private Sub Grabocheques(Id As Long)

Dim i As Integer
Dim idcheque As Long
Dim sql As String


Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset



If lModificacion = True Then
    sql = "delete * from chequexreciprov where idop=" & Id
    conn.Execute (sql)
    sql = "select * from chequexreciprov  "
    rs.Open sql, conn, adOpenDynamic, adLockOptimistic
Else
    sql = "select * from chequexreciprov "
    rs.Open sql, conn, adOpenDynamic, adLockOptimistic
End If



For i = 1 To GridCheques.Rows - 1
    rs.AddNew
        'rs!idcheque = Numcheque
        rs!idcheque = IIf(GridCheques.TextMatrix(i, 0) <> "", GridCheques.TextMatrix(i, 0), 0)
        rs!idop = Id
        idcheque = rs!idcheque
        rs!Tipo = GridCheques.TextMatrix(i, 6)
        rs!Fecha = GridCheques.TextMatrix(i, 1)
        rs!FechaPagDif = GridCheques.TextMatrix(i, 2)
        rs!NroCheque = GridCheques.TextMatrix(i, 3)
        rs!Banco = GridCheques.TextMatrix(i, 4)
        rs!Importe = CCur(GridCheques.TextMatrix(i, 5))
        rs!nroordpago = textnrorden.Text
        rs!Proveedor = Me.txtnombrEPROV.Text
        rs!flato = lblFlato.BorderStyle
        rs!ctabria = GridCheques.TextMatrix(i, 8)
        rs!Idproveedor = IDprov

    rs.Update
    
    sql = "update chequexreci set utilizado='" & "S" & "', aquien='" & Me.txtnombrEPROV.Text & "'"
    sql = sql & ", fechasalida=#" & Format(textfecha.Text, "mm/dd/yyyy") & "# where id=" & idcheque
    
    conn.Execute (sql)
    
    idcheque = 0
    sql = ""

Next i

rs.Close


End Sub

Private Sub OperacionesBancarias(Id As Long)

Dim sql As String
Dim i As Integer

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

For i = 1 To GridCheques.Rows - 1
    If GridCheques.TextMatrix(i, 6) = "Propio" Then
        sql = "select * from operacionesbancarias"
        rs.Open sql, conn, adOpenDynamic, adLockOptimistic
        rs.AddNew
            rs!DepExt = "P"
            rs!idop = Id
            rs!FechaOperacion = GridCheques.TextMatrix(i, 2)
            rs!BancoOperacion = GridCheques.TextMatrix(i, 4)
            rs!nroboleta = textnrorden.Text
            rs!NroCheque = GridCheques.TextMatrix(i, 3)
            rs!FechaCheque = GridCheques.TextMatrix(i, 1)
            rs!FechaPagDif = GridCheques.TextMatrix(i, 2)
            rs!BancoCheque = GridCheques.TextMatrix(i, 4)
            rs!ImpCheque = GridCheques.TextMatrix(i, 5)
            rs!cuenta = GridCheques.TextMatrix(i, 8)
            rs!ImpEfectivo = 0
        rs.Update
        rs.Close
    End If
Next i

End Sub





Public Sub TotalesdeOP()

Dim Fila As Integer
Dim saldo As Double

Dim cheq As Double
Dim cheqP As Double
Dim cheqT As Double

With Me.GridCheques
    Fila = 0
    For Fila = 1 To .Rows - 1
        If IsNumeric(.TextMatrix(Fila, 5)) Then
            cheq = cheq + CDbl(.TextMatrix(Fila, 5))
        End If
    Next Fila

    Fila = 0
    For Fila = 1 To .Rows - 1
        If IsNumeric(.TextMatrix(Fila, 5)) And .TextMatrix(Fila, 6) = "Propio" Then
            cheqP = cheqP + CDbl(.TextMatrix(Fila, 5))
        End If
    Next Fila
    
    
    Fila = 0
    For Fila = 1 To .Rows - 1
        If IsNumeric(.TextMatrix(Fila, 5)) And .TextMatrix(Fila, 6) = "Terceros" Then
            cheqT = cheqT + CDbl(.TextMatrix(Fila, 5))
        End If
    Next Fila


End With

'With Me.gridrecibo
'    Fila = 0
'    For Fila = 1 To .Rows - 1
'        If IsNumeric(.TextMatrix(Fila, 7)) Then
'            saldo = saldo + CDbl(.TextMatrix(Fila, 7))
'        End If
'    Next Fila
'End With


saldo = CDbl(Me.txtimporteapagar.Text)



lblEfectivo.Caption = Format(saldo, fmtNro)
lblcheques.Caption = Format(cheq, fmtNro)
lblterceros.Caption = Format(cheqT, fmtNro)
lblpropios.Caption = Format(cheqP, fmtNro)


If IsNumeric(lbliibb.Caption) = False Then
    lbliibb.Caption = 0
End If

If IsNumeric(lblgantotalretenido.Caption) = False Then
    lblgantotalretenido.Caption = 0
End If




lblEfectivo.Caption = Format(CDbl(lblEfectivo.Caption) - CDbl(lblcheques.Caption) - CDbl(lbliibb.Caption) - CDbl(lblgantotalretenido.Caption), fmtNro)

lbltotal.Caption = Format(CDbl(lblEfectivo.Caption) + CDbl(lblcheques.Caption) + CDbl(lbliibb.Caption) + CDbl(lblgantotalretenido.Caption), fmtNro)
EtiTotal.Caption = Format(saldo, fmtNro)


End Sub



Private Sub EnableEdit(lEdit As Boolean)
lInEdit = lEdit

textnrorden.Enabled = lEdit
Me.txtnroretiibb.Enabled = lEdit
textfecha.Enabled = lEdit
Frame2.Enabled = lEdit


Frameterceros.Enabled = lEdit


'gridrecibo.Enabled = lEdit

cmdborraritem.Enabled = lEdit
cmdcargarcheque.Enabled = lEdit
btnaplicaiibb.Enabled = lEdit
GridCheques.Enabled = lEdit
cmdborrarcheque.Enabled = lEdit
btnguardar.Enabled = lEdit

Me.SSTab1.TabVisible(2) = Not lEdit

If Id > 0 Then
    cmdeliminar.Enabled = Not lEdit
    cmdreimprimo.Enabled = Not lEdit
Else
    cmdeliminar.Enabled = False
    cmdreimprimo.Enabled = False
End If
cmdnuevo.Enabled = Not lEdit
cmdsalir.Caption = IIf(lEdit, "Cancelar", "Salir")
btnguardar.Enabled = lEdit
If lEdit Then
    combotipoprov.SetFocus
End If





End Sub

Private Sub Cargardatos()

Dim sql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim i As Integer
Dim idop As Long
Dim filas As Integer




filas = 0
SSTab1.Tab = 0

sql = "select * from [altas de datos] where id=" & grdbusqueda.TextMatrix(grdbusqueda.Row, 0)
rs.Open sql, conn, adLockOptimistic
If (rs.BOF And rs.EOF) = False Then
    Id = rs!Id
    textnrorden.Text = rs!numero
    
    If Not IsNull(rs!NUMEROIIBB) Then
    
    Me.txtnroretiibb.Text = rs!NUMEROIIBB
    
    End If
    
    textfecha.Text = rs!Fecha
    combotipoprov.Text = rs!tipoprove
    Me.txtnombrEPROV.Text = rs!RazonSocial
    Me.lblcodPROV.Caption = rs!Codigo
    EtiTotal.Caption = Format(rs!total, fmtIMPORTE2)
    lblEfectivo.Caption = Format(rs!efectivo, fmtIMPORTE2)
    lblcheques.Caption = Format(rs!cheques, fmtIMPORTE2)
    lbltotal.Caption = Format(rs!total, fmtIMPORTE2)
    idop = grdbusqueda.TextMatrix(grdbusqueda.Row, 0)
    lblterceros.Caption = Format(rs!chequesterceros, fmtIMPORTE2)
    lblpropios.Caption = Format(rs!chequespropios, fmtIMPORTE2)
    lblFlato.BorderStyle = rs!flato
    
    
    Me.lblcuitprov.Caption = IIf(IsNull(rs!Cuit) = False, rs!Cuit, "")
    
    
    lblgantotalacumulado.Caption = Format(rs!Tgacumulado, fmtIMPORTE2)
    lblgantotalactual.Caption = Format(rs!tgactual, fmtIMPORTE2)
    lblgantotalretacumulado.Caption = Format(rs!tgretenido, fmtIMPORTE2)
    lblgantotalretenido.Caption = Format(rs!Rg2784, fmtIMPORTE2)
    
    
    lbliibb.Caption = Format(rs!retenibr, fmtIMPORTE2)
    frmCALCULOIIBB.txtnetosiibb.Text = rs!NetoIIBB
    frmCALCULOIIBB.txtcoeficienteiibb.Text = rs!coefIIBB
    
End If
rs.Close

sql = "select * from comprobantesxop where idop=" & grdbusqueda.TextMatrix(grdbusqueda.Row, 0)
rs.Open sql, conn, adLockOptimistic
If (rs.BOF And rs.EOF) = False Then
    rs.MoveFirst
    filas = 1
    Do While Not rs.EOF
        'gridrecibo.TextMatrix(filas, 0) = rs!Idcompbte
        'gridrecibo.TextMatrix(filas, 1) = rs!Fecha
        'gridrecibo.TextMatrix(filas, 2) = rs!TipoComp
        'gridrecibo.TextMatrix(filas, 3) = rs!nrocompbte
        'If Not IsNull(rs!Proveedor) Then
        '    gridrecibo.TextMatrix(filas, 4) = rs!Proveedor
        'End If
        'gridrecibo.TextMatrix(filas, 5) = Format(rs!Importe, fmtIMPORTE2)
        'gridrecibo.TextMatrix(filas, 7) = Format(rs!Pagado, fmtIMPORTE2)
        
        ListView1.ListItems.Add , , ""
        ListView1.ListItems(filas).Checked = True
        ListView1.ListItems(filas).SubItems(1) = rs!Idcompbte
        ListView1.ListItems(filas).SubItems(2) = rs!Fecha
        ListView1.ListItems(filas).SubItems(3) = rs!TipoComp
        ListView1.ListItems(filas).SubItems(4) = rs!NroCompbte
        
        If rs!TipoComp = "NC" Then
            ListView1.ListItems(filas).SubItems(5) = Format(rs!Importe * -1, fmtIMPORTE2)
            ListView1.ListItems(filas).SubItems(6) = Format(rs!pagado * -1, fmtIMPORTE2)
        Else
            ListView1.ListItems(filas).SubItems(5) = Format(rs!Importe, fmtIMPORTE2)
            ListView1.ListItems(filas).SubItems(6) = Format(rs!pagado, fmtIMPORTE2)
        End If
        
        filas = filas + 1
        ListView1.Refresh
        rs.MoveNext
        
    Loop
End If
rs.Close


sql = "select * from chequexreciprov where idop=" & grdbusqueda.TextMatrix(grdbusqueda.Row, 0)
rs.Open sql, conn, adLockOptimistic
If (rs.BOF And rs.EOF) = False Then
    rs.MoveFirst
    filas = 1
    Do While Not rs.EOF
        GridCheques.AddItem "" & vbTab & ""
        GridCheques.TextMatrix(filas, 0) = rs!idcheque
        GridCheques.TextMatrix(filas, 1) = rs!Fecha
        GridCheques.TextMatrix(filas, 2) = rs!FechaPagDif
        GridCheques.TextMatrix(filas, 3) = rs!NroCheque
        GridCheques.TextMatrix(filas, 4) = rs!Banco
        GridCheques.TextMatrix(filas, 5) = Format(rs!Importe, fmtIMPORTE2)
        GridCheques.TextMatrix(filas, 6) = rs!Tipo
        GridCheques.TextMatrix(filas, 8) = IIf(IsNull(rs!ctabria), "", rs!ctabria)
        rs.MoveNext
        filas = filas + 1
    Loop
End If
rs.Close

sql = ""
filas = 0






End Sub



Private Sub textnrorden_LostFocus()

    Me.textnrorden.Text = Format(Me.textnrorden.Text, "00000000")


End Sub

Private Sub txtbuscofecha_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
  txtbuscofecha.Text = Format(Now, "dd/mm/yyyy")
Else
    KeyAscii = fmtFecha(txtbuscofecha, KeyAscii)
End If
End Sub

Private Sub txtbuscoop_LostFocus()
txtbuscoop.Text = Format(txtbuscoop.Text, "00000000")
End Sub

Private Sub txtimporteapagar_GotFocus()

    txtimporteapagar.SelStart = 0
    txtimporteapagar.SelLength = Len(txtimporteapagar.Text)


End Sub

Private Sub txtimporteapagar_KeyPress(KeyAscii As Integer)
 
 
    If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then
    
    ElseIf KeyAscii = 13 Then
        KeyAscii = 0
        'Me.Btnconfirmar.SetFocus
    Else
        KeyAscii = 0
    End If
 
 



End Sub

Private Sub txtimporteapagar_LostFocus()
 Me.lblimporteapagar.Caption = Me.txtimporteapagar.Text
  
End Sub




Private Sub ClearGridrow0(grilla As MSFlexGrid)

Dim x As Long
Dim Y As Long
    With grilla
        For x = 0 To .Cols - 1
            For Y = 1 To .Rows - 1
                .TextMatrix(Y, x) = ""
            Next
        Next
    End With
    


End Sub







Public Function CARGOPROVEEDOR(nrocliente As Long)
    Dim sql As String
    Dim rs As New ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    
    retienesn = False
    
    sql = " SELECT  * From Proveedores WHERE  Id = " & nrocliente
    
    rs.Open sql, conn, adLockOptimistic
    
    If (rs.BOF And rs.EOF) = False Then
        If Not IsNull(rs.Fields("RazonSoc").Value) Then
            Me.lblcodPROV.Caption = rs.Fields("Codigo").Value
            Me.txtnombrEPROV.Text = rs.Fields("RazonSoc").Value
            Me.lblcuitprov.Caption = IIf(IsNull(rs.Fields("CUIT").Value) = False, rs.Fields("CUIT").Value, "0")
            
            IDprov = rs.Fields("Id").Value
            If Principal.lblFlato.BorderStyle = 0 Then
                Dim rs2 As New ADODB.Recordset
                Set rs2 = New ADODB.Recordset
                sql = " SELECT Auxiliar.Tabla, Auxiliar.NroCod From Auxiliar WHERE (((Auxiliar.Tabla)='RetieneIIBB')) "
                rs2.Open sql, conn, adLockOptimistic
                If (rs2.BOF And rs2.EOF) = False Then
                    If rs2.Fields!NroCod = 1 Then
                        If Not IsNull(rs.Fields("tasaretiibb")) Then
                            Me.Lblvalortasaiibb.Caption = rs.Fields("tasaretiibb").Value
                            retienesn = True
                        End If
                    Else
                        Me.Lblvalortasaiibb.Caption = 0
                        retienesn = False
                    End If
                End If
                rs2.Close
            Else
                Me.Lblvalortasaiibb.Caption = 0
                retienesn = False
            End If
        End If
    End If
    rs.Close


End Function


Private Sub Detalleimputable()


Dim safavor As Double

Dim sql As String

Dim comprobante As String
Dim cdes As Boolean



Dim OPSN As Boolean

cdes = False

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset




OPSN = False

Indice = 1
ListView1.ListItems.Clear

    sql = " SELECT ComprobantesXOP.Idproveedor, ComprobantesXOP.TipoComp, Sum(ComprobantesXOP.Pagado) AS SumaDePagado " & _
          " From ComprobantesXOP " & _
          " GROUP BY ComprobantesXOP.Idproveedor, ComprobantesXOP.TipoComp " & _
          " HAVING (((ComprobantesXOP.Idproveedor)=  " & IDprov & " ) AND ((ComprobantesXOP.TipoComp)='S. Ant.')) "
    rs.Open sql, conn, adLockOptimistic
    If (rs.EOF And rs.BOF) = False Then
        OPSN = True
    End If
    rs.Close
    
    If OPSN = True Then
    
        sql = " SELECT ComprobantesXOP.Idproveedor, ComprobantesXOP.TipoComp, SaldosIni.fechaalta, SaldosIni.fechamod, SaldosIni.saldo, Sum(ComprobantesXOP.Pagado) AS SumaDePagado, SaldosIni.CP " & _
              " FROM SaldosIni LEFT JOIN ComprobantesXOP ON SaldosIni.Idcp = ComprobantesXOP.Idproveedor " & _
              " GROUP BY ComprobantesXOP.Idproveedor, ComprobantesXOP.TipoComp, SaldosIni.fechaalta, SaldosIni.fechamod, SaldosIni.saldo, SaldosIni.CP " & _
              " HAVING (((ComprobantesXOP.Idproveedor)= " & IDprov & " ) AND ((ComprobantesXOP.TipoComp)='S. Ant.') AND ((Sum(ComprobantesXOP.Pagado)) Is Null Or (Sum(ComprobantesXOP.Pagado))<[saldosini].[saldo]) AND ((SaldosIni.CP)='P')) "

    
        rs.Open sql, conn, adLockOptimistic
        If (rs.EOF And rs.BOF) = False Then
            ListView1.ListItems.Add , , ""
            ListView1.ListItems(Indice).SubItems(1) = 0
            ListView1.ListItems(Indice).SubItems(2) = rs.Fields!Fechamod
            ListView1.ListItems(Indice).SubItems(3) = "S. Ant."
            ListView1.ListItems(Indice).SubItems(4) = "00000000"  'Format(rs.Fields!saldo, fmtIMPORTE2)
            ListView1.ListItems(Indice).SubItems(5) = Format(rs.Fields!saldo, fmtIMPORTE2)
            ListView1.ListItems(Indice).SubItems(6) = Format(rs.Fields!saldo - rs.Fields!SumaDePagado, fmtIMPORTE2)
            
            Indice = Indice + 1
            ListView1.Refresh
        End If
        rs.Close
    End If
    
    
    If OPSN = False Then
        sql = " SELECT SaldosIni.Id, SaldosIni.CP, SaldosIni.Idcp, SaldosIni.cod, SaldosIni.tipo, SaldosIni.fechaalta, SaldosIni.fechamod, SaldosIni.saldo " & _
              " From SaldosIni WHERE (((SaldosIni.CP)='P') AND ((SaldosIni.Idcp)= " & IDprov & " ))   "
        rs.Open sql, conn, adLockOptimistic
        If (rs.EOF And rs.BOF) = False Then
            If rs.Fields!Tipo = "D" Then
                ListView1.ListItems.Add , , ""
                ListView1.ListItems(Indice).SubItems(1) = rs.Fields!Id
                ListView1.ListItems(Indice).SubItems(2) = rs.Fields!Fechamod
                ListView1.ListItems(Indice).SubItems(3) = "S. Ant."
                ListView1.ListItems(Indice).SubItems(4) = "00000000"
                ListView1.ListItems(Indice).SubItems(5) = Format(rs.Fields!saldo, fmtIMPORTE2)
                ListView1.ListItems(Indice).SubItems(6) = Format(rs.Fields!saldo, fmtIMPORTE2)
                Indice = Indice + 1
                ListView1.Refresh
            Else
                'safavor = rs.Fields!saldo
                ListView1.ListItems.Add , , ""
                ListView1.ListItems(Indice).SubItems(1) = rs.Fields!Id
                ListView1.ListItems(Indice).SubItems(2) = rs.Fields!Fechamod
                ListView1.ListItems(Indice).SubItems(3) = "S. Ant."
                ListView1.ListItems(Indice).SubItems(4) = "00000000"
                ListView1.ListItems(Indice).SubItems(5) = Format(rs.Fields!saldo * -1, fmtIMPORTE2)
                ListView1.ListItems(Indice).SubItems(6) = Format(rs.Fields!saldo * -1, fmtIMPORTE2)
                Indice = Indice + 1
                ListView1.Refresh
            End If
        End If
        rs.Close
    End If
    
    
    
    
    sql = " SELECT ComprobantesXOP.Idcompbte, [Altas de Datos].FECHA, [Altas de Datos].Idprov, [Altas de Datos].TOTAL, Sum(ComprobantesXOP.Pagado) AS SumaDePagado, ComprobantesXOP.TipoComp, [Altas de Datos].TIPO, [Altas de Datos].NROSUC, [Altas de Datos].NUMERO, [Altas de Datos].ID " & _
          " FROM [Altas de Datos] LEFT JOIN ComprobantesXOP ON [Altas de Datos].ID = ComprobantesXOP.Idcompbte " & _
          " GROUP BY ComprobantesXOP.Idcompbte, [Altas de Datos].FECHA, [Altas de Datos].Idprov, [Altas de Datos].TOTAL, ComprobantesXOP.TipoComp, [Altas de Datos].TIPO, [Altas de Datos].NROSUC, [Altas de Datos].NUMERO, [Altas de Datos].ID " & _
          " Having ((([Altas de Datos].IDprov) = " & IDprov & " ) And ((Sum(ComprobantesXOP.Pagado)) Is Null Or (Sum(ComprobantesXOP.Pagado)) < Sum([Altas de Datos].[total])) And (([Altas de Datos].Tipo) = 1 Or ([Altas de Datos].Tipo) = 2  Or ([Altas de Datos].Tipo) = 3)) " & _
          " ORDER BY [Altas de Datos].FECHA , [Altas de Datos].TIPO "

    rs.Open sql, conn, adLockOptimistic
    If (rs.BOF And rs.EOF) = False Then
        rs.MoveFirst
            Do While Not rs.EOF
                
                If rs!Tipo = 1 Then
                    comprobante = "FC"
                ElseIf rs!Tipo = 2 Then
                    comprobante = "ND"
                ElseIf rs!Tipo = 7 Then
                    comprobante = "RC"
                ElseIf rs!Tipo = 3 Then
                    comprobante = "NC"
                End If
                
                saldo = 0
                
                
                If IsNumeric(rs.Fields!SumaDePagado) Then
                    saldo = rs.Fields!SumaDePagado
                Else
                    saldo = 0
                End If
                
                
                'If safavor > 0 Then
                '    saldo = saldo + safavor
                '    safavor = 0
                'End If
                
                If rs.Fields!total > saldo Then
                    ListView1.ListItems.Add , , ""
                    ListView1.ListItems(Indice).SubItems(1) = rs.Fields!Id
                    ListView1.ListItems(Indice).SubItems(2) = rs.Fields!Fecha
                    ListView1.ListItems(Indice).SubItems(3) = comprobante
                    ListView1.ListItems(Indice).SubItems(4) = rs.Fields!NroSuc & " - " & rs.Fields!numero
                    If rs!Tipo = 3 Then
                        ListView1.ListItems(Indice).SubItems(5) = Format(rs.Fields!total * -1, fmtIMPORTE2)
                        ListView1.ListItems(Indice).SubItems(6) = ((rs.Fields!total - saldo) * -1)
                    Else
                        ListView1.ListItems(Indice).SubItems(5) = Format(rs.Fields!total, fmtIMPORTE2)
                        ListView1.ListItems(Indice).SubItems(6) = rs.Fields!total - saldo
                    End If
                    ListView1.ListItems(Indice).SubItems(6) = Format(ListView1.ListItems(Indice).SubItems(6), fmtIMPORTE2)
                    Indice = Indice + 1
                    ListView1.Refresh
                    rs.MoveNext
                Else
                    rs.MoveNext
                End If
            Loop
        End If
    rs.Close

End Sub











Private Sub busquedadeODPAGO()

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim sSql As String

MousePointer = vbHourglass
sSql = ""


grdbusqueda.Rows = 1
If txtbuscofecha <> "" Then
    sSql = sSql & " AND "           ' IIf(Len(ssql) > 0, " AND ", " AND ")
    sSql = sSql & " Fecha =# " & Format(txtbuscofecha.Text, "mm/dd/yyyy") & "#"
End If
    
If Me.txtproveddorbus.Text <> "" Then
    sSql = sSql & " AND "                     'IIf(Len(ssql) > 0, " AND ", "")
    sSql = sSql & " RAZONSOCIAL = '" & Me.txtproveddorbus.Text & "'"
End If
    
If txtbuscoop <> "" Then
    sSql = sSql & " AND "         '    IIf(Len(ssql) > 0, " AND ", "")
    sSql = sSql & " numero ='" & Trim(txtbuscoop.Text) & "'"
End If


sSql = "select * from [altas de datos] where tipo=7 " & IIf(sSql <> "", sSql, "") & _
       " order by fecha,numero "




rs.Open sSql, conn, adLockOptimistic

With rs
    If (.BOF And .EOF) = False Then
        .MoveFirst
        Do While Not .EOF
            grdbusqueda.Rows = grdbusqueda.Rows + 1
            grdbusqueda.TextMatrix(grdbusqueda.Rows - 1, 0) = !Id
            grdbusqueda.TextMatrix(grdbusqueda.Rows - 1, 1) = !Fecha
            
            If !Anulado = True Then
                grdbusqueda.TextMatrix(grdbusqueda.Rows - 1, 2) = !RazonSocial & " - Anulado - "
                grdbusqueda.TextMatrix(grdbusqueda.Rows - 1, 3) = !numero
                grdbusqueda.TextMatrix(grdbusqueda.Rows - 1, 4) = Format(0, fmtIMPORTE2)
            Else
                grdbusqueda.TextMatrix(grdbusqueda.Rows - 1, 2) = !RazonSocial
                grdbusqueda.TextMatrix(grdbusqueda.Rows - 1, 3) = !numero
                grdbusqueda.TextMatrix(grdbusqueda.Rows - 1, 4) = Format(!total, fmtIMPORTE2)
            End If
            .MoveNext
        Loop
        lblresultados = "Condicencias : " & grdbusqueda.Rows - 1
    Else
        grdbusqueda.Rows = 1
        lblresultados = "Condicencias : 0"
    End If
End With

rs.Close
MousePointer = vbNormal

End Sub





Private Sub imputopago()


'Dim Fila As Integer
'Dim tx As Double
'If IsNumeric(Me.txtimporteapagar.Text) = True Then
'    tx = CDbl(Me.txtimporteapagar.Text)
'    With Me.gridrecibo
'        Fila = 0
'        For Fila = 1 To .Rows - 1
'            If IsNumeric(.TextMatrix(Fila, 6)) = True Then
'                If CDbl(.TextMatrix(Fila, 6)) >= tx Then
'                    .TextMatrix(Fila, 7) = tx
'                    .Row = Fila
'                    .Col = 7
'                    .CellAlignment = 7
'                    .TextMatrix(Fila, 7) = Format(.TextMatrix(Fila, 7), fmtNro)
'                    tx = 0
'                Else
'                    .TextMatrix(Fila, 7) = .TextMatrix(Fila, 6)
'                    tx = tx - CDbl(.TextMatrix(Fila, 7))
'                    .Row = Fila
'                    .Col = 7
'                    .CellAlignment = 7
'                    .TextMatrix(Fila, 7) = Format(.TextMatrix(Fila, 7), fmtNro)
'                End If
'            End If
'        Next Fila
'    End With

'Call SumarTotales
'End If


SSTab1.TabEnabled(1) = True
txtimporteapagar.Enabled = False
    
MousePointer = vbNormal

End Sub











Private Sub GetAcumuladoParaRetenciones()

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim sql As String
Dim nAno, nMes As Long
Dim nNeto As Currency
Dim nRg2784 As Currency
Dim nNetoActual As Currency
Dim nMontoARetenerAhora As Currency

    'Calculo en base a las ordenes de pagos emitidas en el periodo
    'de la orden de pago en curso la retenciones que se hicieron
    
    nAno = Year(Me.textfecha.Text)
    nMes = Month(Me.textfecha.Text)
    nNeto = 0
    nRg2784 = 0
        
    sql = " SELECT Year([FECHA]) AS Expr1 , [Altas de Datos].Idprov, Sum([Altas de Datos].TOTAL) AS SumaDeTOTAL, [Altas de Datos].TIPO, Month([FECHA]) AS Expr2, Sum([Altas de Datos].Rg2784) AS SumaDeRg2784 " & _
            " From [Altas de Datos] " & _
            " GROUP BY Year([FECHA]), [Altas de Datos].Idprov, [Altas de Datos].TIPO, Month([FECHA]) " & _
            " HAVING (((Year([FECHA]))= " & nAno & " ) AND (([Altas de Datos].TIPO)=7)   AND (([Altas de Datos].Idprov)= " & IDprov & ")    AND ((Month([FECHA]))= " & nMes & " )) "
    
    rs.Open sql, conn, adLockOptimistic
    
    If (rs.BOF And rs.EOF) = False Then
        
        nNeto = rs!SumaDeTotal / 1.21
        
        nNetoActual = CDbl(Me.lbltotal.Caption)
        nNetoActual = nNetoActual / 1.21
        
        nRg2784 = rs!SumaDeRg2784
        nMontoARetenerAhora = RetProf2784(nNeto + nNetoActual) - nRg2784
    Else
        
        nNeto = 0
        
        nNetoActual = CDbl(Me.lbltotal.Caption)
        nNetoActual = nNetoActual / 1.21
        
        
        nRg2784 = 0
        nMontoARetenerAhora = RetProf2784(nNeto + nNetoActual) - nRg2784
        
        
    End If
    rs.Close
        
        
    If nMontoARetenerAhora < 0 Then
        lblgantotalacumulado.Caption = Format(0, fmtIMPORTE2)
        lblgantotalactual.Caption = Format(0, fmtIMPORTE2)
        lblgantotalretacumulado.Caption = Format(0, fmtIMPORTE2)
        lblgantotalretenido.Caption = Format(0, fmtIMPORTE2)
    Else
        lblgantotalacumulado.Caption = Format(nNeto, fmtIMPORTE2)
        lblgantotalactual.Caption = Format(nNetoActual, fmtIMPORTE2)
        lblgantotalretacumulado.Caption = Format(nRg2784, fmtIMPORTE2)
        lblgantotalretenido.Caption = Format(nMontoARetenerAhora, fmtIMPORTE2)
    End If


End Sub






Function RetProf2784(SubTot) As Currency
Dim CURvAL As Currency

    RetProf2784 = 0
    
    
GoTo RG830
    
    ' if ((SubTot - 1124.27) < 10000, (SubTot - 1124.27) * 10 / 100, SI((SubTot - 1124.27) > 20000, 2350 + (SubTot - 1124.27 - 20000) * 17 / 100, SI((SubTot - 1124.27) > 10000, 1000 + (SubTot - 1124.27 - 10000) * 13.5 / 100)))
    If (SubTot - 1124.27) < 10000 Then
        RetProf2784 = (SubTot - 1124.27) * 10 / 100
    Else
        If (SubTot - 1124.27) > 20000 Then
            RetProf2784 = 2350 + (SubTot - 1124.27 - 20000) * 17 / 100
        Else

            If (SubTot - 1124.27) > 10000 Then
                RetProf2784 = 1000 + (SubTot - 1124.27 - 10000) * 13.5 / 100
            End If

        End If
    End If

'--------------------------------------------------------
' RESOLUCION GENERAL 830 VIGENTE A PARTIR DEL 1 DE AGOSTO
'--------------------------------------------------------
RG830:

If SubTot > 12000 Then
    CURvAL = SubTot - 12000

   ' If CURvAL >}2000 Then
        RetProf2784 = 0 + (CURvAL * 0.02)

     ' ElseIf CURvAL >= 2000 And CURvAL < 4000 Then
       ' RetProf2784 = 200 + (CURvAL * 0.14)

      'ElseIf CURvAL >= 4000 And CURvAL < 8000 Then
       ' RetProf2784 = 400 + (CURvAL * 0.18)

       '    ElseIf CURvAL >= 8000 And CURvAL < 14000 Then
       ' RetProf2784 = 1200 + (CURvAL * 0.22)

       '    ElseIf CURvAL >= 14000 And CURvAL < 20000 Then
       ' RetProf2784 = 2520 + (CURvAL * 0.26)

       ' ElseIf CURvAL >= 24000 And CURvAL < 40000 Then
       ' RetProf2784 = 5120 + (CURvAL * 0.28)

       'ElseIf CURvAL >= 40000 Then
       ' RetProf2784 = 8800 + (CURvAL * 0.3)

   ' End If
 End If
End Function


Private Sub printerOrdenPago()
    
    
    Dim rs As New ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim sql As String
    
    Dim x, i, Cont As Integer
    
    Dim Proveedor, Domic, Cuit, aux, CodProv As String
    Dim ImpFc, ImpCance As Double
    
    Dim salxcomp As Double
    Dim deudor As Double
    Dim ncancelado As Double
    
    '-----------
    'Encabezado.
    '-----------
    Printer.FontBold = False
    Printer.PaperSize = vbPRPSA4
    Printer.ScaleMode = vbCentimeters
    Printer.Orientation = 1
    Printer.Font.Underline = False
    Printer.FontName = "Times New Roman"
    Printer.FontSize = 10

    
    
    Printer.CurrentY = 1
    Printer.CurrentX = 1
    Printer.Print "Procesos Quimicos Sur";

    Printer.CurrentX = 15
    Printer.Print "Orden de Pago Nº:  " & Me.textnrorden.Text

    Printer.CurrentY = 1.5
    Printer.CurrentX = 1
    Printer.Print "Av. Zapiola 4910  -  Bernal";

    Printer.CurrentX = 15
    Printer.Print "Fecha:  " & Me.textfecha.Text

   
    Printer.CurrentX = 1
    Printer.Print Repite("=", 88)

    
    ' ver tipo de proveedor
    sql = " SELECT  * From Proveedores WHERE  Id = " & IDprov
    
    
    rs.Open sql, conn, adLockOptimistic
    If (rs.BOF And rs.EOF) = False Then
        If Not IsNull(rs!Cuit) Then
            Cuit = rs!Cuit
        End If
        
        If Not IsNull(rs!Cuit) Then
            Cuit = rs!Cuit
        End If
        
        If Not IsNull(rs!DomCom) Then
          Domic = rs!DomCom
        End If
        
        If Not IsNull(rs!Localidad) Then
          Domic = Domic & " - " & rs!Localidad
        End If
    End If
    
    rs.Close
    
    Printer.CurrentX = 1
    Printer.Print "Proveedor:  " & txtnombrEPROV.Text

 
    Printer.CurrentX = 1
    Printer.Print Repite("=", 88)

    Printer.CurrentX = (Printer.Width - Printer.TextWidth("DETALLE DE FACTURAS CANCELADAS")) / 2
    Printer.Print "DETALLE DE FACTURAS CANCELADAS"

    '--------------------
    'Detalle de Facturas.
    '--------------------
  '  Printer.CurrentY = cm * 6

    Printer.CurrentX = 1
    Printer.Print "Fecha";

    Printer.CurrentX = 3.5
    Printer.Print "Factura";

    Printer.CurrentX = 7.5
    Printer.Print "Importe";

    Printer.CurrentX = 11.5
    Printer.Print "Cancelado";

    
    Printer.CurrentX = 15.5
    Printer.Print "Saldo"
    
    
    
    
    Printer.CurrentX = 1
    Printer.Print Repite("- ", 88)

    salxcomp = 0
    
    
    'For i = 1 To Me.ListView1.ListItems.Count
    'If Me.ListView1.ListItems(i).Checked = True Then
    'txtimporteapagar.Text = CDbl(txtimporteapagar.Text) + CDbl( ListView1.ListItems(i).ListSubItems(6).Text)
    'End If
    'Next i

    
    For x = 1 To Me.ListView1.ListItems.Count
        If Me.ListView1.ListItems(x).Checked = True Then
            Printer.CurrentX = 1
            Printer.Print ListView1.ListItems(x).ListSubItems(2).Text;
            
            Printer.CurrentX = 3.5
            Printer.Print ListView1.ListItems(x).ListSubItems(3).Text & " " & ListView1.ListItems(x).ListSubItems(4).Text;
            
            aux = Right("00,000.00", Len(Format(ListView1.ListItems(x).ListSubItems(5).Text, "#,##0.00")))
            Printer.CurrentX = 7.5 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
            Printer.Print Format(ListView1.ListItems(x).ListSubItems(5).Text, "#,##0.00");
            
            ncancelado = CDbl(ListView1.ListItems(x).ListSubItems(5).Text) - CDbl(ListView1.ListItems(x).ListSubItems(6).Text)
            aux = Right("00,000.00", Len(Format(ncancelado, "#,##0.00")))
            Printer.CurrentX = 11.5 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
            Printer.Print Format(ncancelado, "#,##0.00");
            ncancelado = 0
            
            salxcomp = salxcomp + CDbl(ListView1.ListItems(x).ListSubItems(6).Text)
            aux = Right("00,000.00", Len(Format(salxcomp, "#,##0.00")))
            Printer.CurrentX = 15.5 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
            Printer.Print Format(salxcomp, "#,##0.00")
            
        End If
    Next x
    
    Printer.CurrentX = 1
    Printer.Print Repite("=", 88)

    Printer.CurrentX = (Printer.Width - Printer.TextWidth("DETALLE DE CHEQUES")) / 2
    Printer.Print "DETALLE DE CHEQUES"

    '-------------------
    'Detalle de Cheques.
    '-------------------
   ' Printer.CurrentY = cm * 6.5

    Printer.CurrentX = 1
    Printer.Print "Fecha";

    Printer.CurrentX = 3.5
    Printer.Print "Fecha Pago Dif.";

    Printer.CurrentX = 6
    Printer.Print "Cheque Nº";

    Printer.CurrentX = 10.5
    Printer.Print "Banco";

    Printer.CurrentX = 14.5
    Printer.Print "Importe";

    Printer.CurrentX = 17
    Printer.Print "Tipo de Cheque"

    Printer.CurrentX = 1
    Printer.Print Repite("- ", 88)
    
    
    For x = 1 To Me.GridCheques.Rows - 1
        If Not Me.GridCheques.TextMatrix(x, 3) = "" Then
            
            
                Printer.CurrentX = 1
                Printer.Print Me.GridCheques.TextMatrix(x, 1);
        
                Printer.CurrentX = 3.5
                Printer.Print Me.GridCheques.TextMatrix(x, 2);
            
                Printer.CurrentX = 6
                Printer.Print Me.GridCheques.TextMatrix(x, 3);
            
                Printer.CurrentX = 10.5
                Printer.Print Me.GridCheques.TextMatrix(x, 4);
            
                aux = Right("00,000.00", Len(Format(GridCheques.TextMatrix(x, 5), "#,##0.00")))
                Printer.CurrentX = 14.5 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
                Printer.Print Format(GridCheques.TextMatrix(x, 5), "#,##0.00");
            
                Printer.CurrentX = 17
                Printer.Print Me.GridCheques.TextMatrix(x, 6)
            
        End If
    Next x
    
    
    Printer.Print ""
    Printer.Print ""
    
    
    
    Printer.CurrentX = 1
    Printer.Print "Efectivo:";

    aux = Right("00,000.00", Len(Format(Me.lblEfectivo.Caption, "#,##0.00")))
    Printer.CurrentX = 4.5 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
    Printer.Print Format(Me.lblEfectivo.Caption, "#,##0.00")
   
    Printer.CurrentX = 1
    Printer.Print "Retención IIBB:";

    aux = Right("00,000.00", Len(Format(Me.lbliibb.Caption, "#,##0.00")))
    Printer.CurrentX = 4.5 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
    Printer.Print Format(lbliibb.Caption, "#,##0.00")
    
    Printer.CurrentX = 1
    Printer.Print "Retención Ganancias:";
    
    aux = Right("00,000.00", Len(Format(lblgantotalretenido.Caption, "#,##0.00")))
    Printer.CurrentX = 4.5 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
    Printer.Print Format(lblgantotalretenido.Caption, "#,##0.00")
    
    Printer.CurrentX = 1
    Printer.Print "Cheques:";
    
    aux = Right("00,000.00", Len(Format(Me.lblcheques.Caption, "#,##0.00")))
    Printer.CurrentX = 4.5 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
    Printer.Print Format(Me.lblcheques.Caption, "#,##0.00")

    Printer.CurrentX = 1
    Printer.Print "Total:";

    aux = Right("00,000.00", Len(Format(lbltotal.Caption, "#,##0.00")))
    Printer.CurrentX = 4.5 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
    Printer.Print Format(Me.lbltotal.Caption, "#,##0.00")


Printer.EndDoc



End Sub






Private Sub NroOrdendeiibb()

If Principal.lblFlato.BorderStyle = 0 Then
    If CDbl(Me.lbliibb.Caption) > 0 Then
        Dim sql As String
        Dim rs As New ADODB.Recordset
        Set rs = New ADODB.Recordset
    
        sql = "select nrofact from nrofact where tipo= 23"
        rs.Open sql, conn, adLockOptimistic
        If (rs.BOF And rs.EOF) = False Then
            Me.txtnroretiibb.Text = Format(rs!Nrofact, "00000000")
        End If
        rs.Close

    Else
        Me.txtnroretiibb.Text = "00000000"
    End If
Else
    Me.txtnroretiibb.Text = "00000000"
End If

End Sub












Private Sub txtnroretiibb_LostFocus()

    Me.txtnroretiibb.Text = Format(Me.txtnroretiibb.Text, "00000000")


End Sub


Private Sub ImprimoRetencionIIBB()
    
    Dim rs As New ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim sql As String

    Dim x, i, Cont As Integer
    
    Dim Proveedor, Domic, Cuit, aux, CodProv, IIBB As String
    Dim ImpFc, ImpCance As Double
    
    Dim salxcomp As Double

    

    Printer.FontBold = False
    Printer.PaperSize = vbPRPSA4
    Printer.ScaleMode = vbCentimeters
    Printer.Orientation = 1
    Printer.Font.Underline = False
    Printer.FontName = "Times New Roman"
    Printer.FontSize = 10

    
    Printer.CurrentY = 1
    Printer.CurrentX = 1
    Printer.Print "PROCESOS QUIMICOS SUR S.A.";

    Printer.CurrentX = 11
    Printer.Print "   Retención  IIBB Buenos Aires Nº:  " & "0001" & " - " & textnrorden.Text

    Printer.CurrentY = 1.5
    Printer.CurrentX = 1
    Printer.Print "Av. Zapiola  4910  -  Bernal - Quilmes";

    Printer.CurrentX = 15
    Printer.Print "Fecha:  " & textfecha.Text
    
    Printer.CurrentY = 2.5
    Printer.CurrentX = 1
    Printer.Print "Cuit: 30-64371555-0"
    
    Printer.CurrentY = 3
    Printer.CurrentX = 1
    Printer.Print "Ingresos Brutos: C.M. 902-789367-5"

    Printer.CurrentY = 3.5
    Printer.CurrentX = 1
    Printer.Print "Tel.  4270-0650"

    Printer.CurrentY = 4
    Printer.CurrentX = 1
    Printer.Print Repite("=", 88)
    
    
    ' ver tipo de proveedor
    sql = " SELECT  * From Proveedores WHERE  Id = " & IDprov
    
    
    rs.Open sql, conn, adLockOptimistic
    If (rs.BOF And rs.EOF) = False Then
        If Not IsNull(rs!Cuit) Then
            Cuit = rs!Cuit
        End If
        
        If Not IsNull(rs!Cuit) Then
            Cuit = rs!Cuit
        End If
        
        If Not IsNull(rs!DomCom) Then
          Domic = rs!DomCom
        End If
        
        If Not IsNull(rs!Localidad) Then
          Domic = Domic & " - " & rs!Localidad
        End If
        
        
        If Not IsNull(rs!IIBB) Then
          IIBB = rs!IIBB
        End If
    
    End If
    
    rs.Close

    Printer.CurrentX = 6
    Printer.FontBold = True
    Printer.Print "----------  Datos del sujeto a retención  -------------"
    Printer.FontBold = False
    

    Printer.CurrentX = 1
    Printer.Print "Proveedor:  " & Me.txtnombrEPROV.Text

    Printer.CurrentX = 1
    Printer.Print "Domicilio:  " & Domic

    Printer.CurrentX = 1
    Printer.Print "C.U.I.T.:  " & Cuit
    
    Printer.CurrentX = 1
    Printer.Print "IIBB:  " & IIBB

    Printer.CurrentY = 7.5
    Printer.CurrentX = 1
    Printer.Print Repite("=", 88)
    
    Printer.Print ""

    '--------------------
    'Detalle de Facturas.
    '--------------------
    Printer.CurrentY = 8

    Printer.CurrentX = 1
    Printer.Print "Fecha";

    Printer.CurrentX = 3.5
    Printer.Print "Factura";

    Printer.CurrentX = 7
    Printer.Print "Importe a Cancelar";

    Printer.CurrentX = 11.5
    Printer.Print "Pagado"

    'Printer.CurrentX = 15.5
    'Printer.Print "Saldo"

    Printer.CurrentX = 1
    Printer.Print Repite("- ", 88)
    
    salxcomp = 0
    
    For x = 1 To Me.ListView1.ListItems.Count
        If Me.ListView1.ListItems(x).Checked = True Then
            Printer.CurrentX = 1
            Printer.Print ListView1.ListItems(x).ListSubItems(2).Text;
            
            Printer.CurrentX = 3.5
            Printer.Print ListView1.ListItems(x).ListSubItems(3).Text & " " & ListView1.ListItems(x).ListSubItems(4).Text;
            
            aux = Right("00,000.00", Len(Format(ListView1.ListItems(x).ListSubItems(5).Text, "#,##0.00")))
            Printer.CurrentX = 7 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
            Printer.Print Format(ListView1.ListItems(x).ListSubItems(5).Text, "#,##0.00");
            
            salxcomp = salxcomp + CDbl(ListView1.ListItems(x).ListSubItems(6).Text)
            
            'Aux = Right("00,000.00", Len(Format(ListView1.ListItems(x).ListSubItems(6).Text, "#,##0.00")))
            'Printer.CurrentX = 11.5 + Printer.TextWidth("00,000.00") - Printer.TextWidth(Aux)
            'Printer.Print Format(ListView1.ListItems(x).ListSubItems(6).Text, "#,##0.00")
            
            aux = Right("00,000.00", Len(Format(salxcomp, "#,##0.00")))
            Printer.CurrentX = 11.5 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
            Printer.Print Format(salxcomp, "#,##0.00")
        
        
        
        End If
    Next x

    
    Printer.CurrentY = 10.5
    Printer.CurrentX = 1
    Printer.Print Repite("=", 88)
    
    
    Printer.CurrentX = 1
    Printer.Print " Base Retención                                                     Retenido"
    
    Printer.CurrentX = 1
    Printer.Print Format((frmCALCULOIIBB.txtnetosiibb.Text), "#,##0.00");
    
   
    aux = Right("00,000.00", Len(Format(Me.lbliibb.Caption, "#,##0.00")))
    Printer.CurrentX = 10 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
    Printer.Print Format(Me.lbliibb.Caption, "#,##0.00")
    
    
    
    
    Printer.CurrentX = 1
    Printer.Print Repite("=", 88)

    Printer.CurrentX = 1
    Printer.Print "TOTALES"

    '--------
    'Totales.
    '--------
   
    Printer.CurrentX = 1
    Printer.Print "Total:";

    aux = Right("00,000.00", Len(Format(Me.lbltotal.Caption, "#,##0.00")))
    Printer.CurrentX = 2.5 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
    Printer.Print Format(Me.lbltotal.Caption, "#,##0.00");
    

    aux = Right("00,000.00", Len(Format(Me.lbliibb.Caption, "#,##0.00")))
    Printer.CurrentX = 10 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
    Printer.Print Format(Me.lbliibb.Caption, "#,##0.00")
    
    Printer.CurrentX = 1
    Printer.Print ""
    
    Printer.CurrentX = 1
    Printer.Print "Este certificado es para el pago interno número " & Me.textnrorden.Text & " , pagado el "
    Printer.CurrentX = 1
    Printer.Print Me.textfecha.Text & " ,y se incluirá en la declaración mensual " & Mid(textfecha.Text, 4, 2) & " del 20" & Right(textfecha.Text, 2)

    
    Printer.CurrentX = 1
    Printer.Print ""
    Printer.Print ""
    Printer.CurrentX = 1
    Printer.Print "Responsable Administrativo"
    
    Printer.EndDoc


End Sub






Private Sub ImprimoRetencionGana()
    
    Dim rs As New ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim sql As String
    
    Dim x, i, Cont As Integer
    Dim Proveedor, Domic, Cuit, aux, CodProv, IIBB As String
    Dim ImpFc, ImpCance As Double

    
    Dim salxcomp As Double

    
    Printer.FontBold = False
    Printer.PaperSize = vbPRPSA4
    Printer.ScaleMode = vbCentimeters
    Printer.Orientation = 1
    Printer.Font.Underline = False
    Printer.FontName = "Times New Roman"
    Printer.FontSize = 10

    
    
    Printer.CurrentX = 1
    
    Printer.Print "PROCESOS QUIMICOS SUR S.A.";

    Printer.CurrentX = 11
    Printer.Print "       Retención  Ganancias Nº:  " & "0001" & " - " & Me.textnrorden.Text

    Printer.CurrentY = 1.5
    Printer.CurrentX = 1
    Printer.Print "Av. Zapiola  4910  -  Bernal - Quilmes";

    Printer.CurrentX = 15
    Printer.Print "Fecha:  " & textfecha.Text
    
    Printer.CurrentY = 2.5
    Printer.CurrentX = 1
    Printer.Print "Cuit: 30-64371555-0"
    
    Printer.CurrentY = 3
    Printer.CurrentX = 1
    Printer.Print "Ingresos Brutos: C.M. 902-789367-5"

    Printer.CurrentY = 3.5
    Printer.CurrentX = 1
    Printer.Print "Tel.  4270-0650"

    Printer.CurrentY = 4
    Printer.CurrentX = 1
    Printer.Print Repite("=", 88)

    ' ver tipo de proveedor
    sql = " SELECT  * From Proveedores WHERE  Id = " & IDprov
    
    rs.Open sql, conn, adLockOptimistic
    If (rs.BOF And rs.EOF) = False Then
        If Not IsNull(rs!Cuit) Then
            Cuit = rs!Cuit
        End If
        
        If Not IsNull(rs!Cuit) Then
            Cuit = rs!Cuit
        End If
        
        If Not IsNull(rs!DomCom) Then
          Domic = rs!DomCom
        End If
        
        If Not IsNull(rs!Localidad) Then
          Domic = Domic & " - " & rs!Localidad
        End If
        
        
        If Not IsNull(rs!IIBB) Then
          IIBB = rs!IIBB
        End If
    
    End If
    
    rs.Close


    Printer.CurrentX = 6
    Printer.FontBold = True
    Printer.Print "----------  Datos del sujeto a retención  -------------"
    Printer.FontBold = False
    

    Printer.CurrentX = 1
    Printer.Print "Proveedor:  " & Me.txtnombrEPROV.Text

    Printer.CurrentX = 1
    Printer.Print "Domicilio:  " & Domic

    Printer.CurrentX = 1
    Printer.Print "C.U.I.T.:  " & Cuit
    
    Printer.CurrentX = 1
    Printer.Print "IIBB:  " & IIBB

    Printer.CurrentY = 7.5
    Printer.CurrentX = 1
    Printer.Print Repite("=", 88)

   ' Printer.CurrentX = (Printer.Width - Printer.TextWidth("DETALLE DE FACTURAS CANCELADAS")) / 2
    Printer.Print ""

    '--------------------
    'Detalle de Facturas.
    '--------------------
    Printer.CurrentY = 8

    Printer.CurrentX = 1
    Printer.Print "Fecha";

    Printer.CurrentX = 3.5
    Printer.Print "Factura";

    Printer.CurrentX = 7
    Printer.Print "Importe a Cancelar";

    Printer.CurrentX = 11.5
    Printer.Print "Pagado"

    'Printer.CurrentX = 15.5
    'Printer.Print "Saldo"

    Printer.CurrentX = 1
    Printer.Print Repite("- ", 88)
    
    salxcomp = 0
    
    For x = 1 To Me.ListView1.ListItems.Count
        If Me.ListView1.ListItems(x).Checked = True Then
            Printer.CurrentX = 1
            Printer.Print ListView1.ListItems(x).ListSubItems(2).Text;
            
            Printer.CurrentX = 3.5
            Printer.Print ListView1.ListItems(x).ListSubItems(3).Text & " " & ListView1.ListItems(x).ListSubItems(4).Text;
            
            aux = Right("00,000.00", Len(Format(ListView1.ListItems(x).ListSubItems(5).Text, "#,##0.00")))
            Printer.CurrentX = 7 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
            Printer.Print Format(ListView1.ListItems(x).ListSubItems(5).Text, "#,##0.00");
            
            'Aux = Right("00,000.00", Len(Format(ListView1.ListItems(x).ListSubItems(6).Text, "#,##0.00")))
            'Printer.CurrentX = 11.5 + Printer.TextWidth("00,000.00") - Printer.TextWidth(Aux)
            'Printer.Print Format(ListView1.ListItems(x).ListSubItems(6).Text, "#,##0.00")
        
            salxcomp = salxcomp + CDbl(ListView1.ListItems(x).ListSubItems(6).Text)
            
            'Aux = Right("00,000.00", Len(Format(ListView1.ListItems(x).ListSubItems(6).Text, "#,##0.00")))
            'Printer.CurrentX = 11.5 + Printer.TextWidth("00,000.00") - Printer.TextWidth(Aux)
            'Printer.Print Format(ListView1.ListItems(x).ListSubItems(6).Text, "#,##0.00")
            
            aux = Right("00,000.00", Len(Format(salxcomp, "#,##0.00")))
            Printer.CurrentX = 11.5 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
            Printer.Print Format(salxcomp, "#,##0.00")
        
        
        End If
    Next x

    
    Printer.CurrentY = 10.5
    Printer.CurrentX = 1
    Printer.Print Repite("=", 88)
    
    
    Printer.CurrentX = 1
    Printer.Print " Base Retención                                                     Retenido"
    
    Printer.CurrentX = 1
    Printer.Print Format((lblgantotalactual.Caption) - 12000, "#,##0.00");
    
   
    aux = Right("00,000.00", Len(Format(lblgantotalretenido.Caption, "#,##0.00")))
    Printer.CurrentX = 10 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
    Printer.Print Format(Me.lblgantotalretenido.Caption, "#,##0.00")
    
    Printer.CurrentX = 1
    Printer.Print Repite("=", 88)

    Printer.CurrentX = 1
    Printer.Print "TOTALES"

    '--------
    'Totales.
    '--------
    
    Printer.CurrentX = 1
    Printer.Print "Total:";

    aux = Right("00,000.00", Len(Format(Me.lbltotal.Caption, "#,##0.00")))
    Printer.CurrentX = 2.5 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
    Printer.Print Format(Me.lbltotal.Caption, "#,##0.00");
    

    aux = Right("00,000.00", Len(Format(Me.lblgantotalretenido.Caption, "#,##0.00")))
    Printer.CurrentX = 10 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
    Printer.Print Format(Me.lblgantotalretenido.Caption, "#,##0.00")
    
    Printer.CurrentX = 1
    Printer.Print ""
    
    Printer.CurrentX = 1
    Printer.Print "Este certificado es para el pago interno número " & Me.textnrorden.Text & " , pagado el "
    Printer.CurrentX = 1
    Printer.Print textfecha.Text & " ,y se incluirá en la declaración mensual " & Mid(textfecha.Text, 4, 2) & " del 20" & Right(textfecha.Text, 2)

    
    Printer.CurrentX = 1
    Printer.Print ""
    Printer.Print ""
    Printer.CurrentX = 1
    Printer.Print "Responsable Administrativo"
    
    Printer.EndDoc


End Sub





Public Function PROVEOPPARABUSQ(nrocliente As Long)
    Dim sql As String
    Dim rs As New ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    
    sql = " SELECT Proveedores.Id, Proveedores.Codigo, Proveedores.RazonSoc " & _
          " From Proveedores WHERE  Proveedores.Id = " & nrocliente
    
    rs.Open sql, conn, adLockOptimistic
    
    If (rs.BOF And rs.EOF) = False Then
        If Not IsNull(rs.Fields("RazonSoc").Value) Then
            lblclaveproveedorbus.Caption = rs!Codigo
            txtproveddorbus.Text = rs!RazonSoc
        End If
    End If
    rs.Close

End Function



Private Sub ProximoNroIIBB()

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset
Dim sql As String

If Principal.lblFlato.BorderStyle = 0 Then
    sql = "select nrofact from nrofact where tipo=23"
    rs.Open sql, conn, adOpenDynamic, adLockOptimistic
    If (rs.BOF And rs.EOF) = False Then
        rs!Nrofact = rs!Nrofact + 1
        rs.Update
    End If
    rs.Close
End If

End Sub





Private Sub reteIIBBOP()



saldosiva = CDbl(lbltotal.Caption) / Iva
tasaret = (Lblvalortasaiibb.Caption / 100)
lbliibb.Caption = saldosiva * tasaret
lbliibb.Caption = Format(lbliibb.Caption, fmtNro)

End Sub





Private Sub configgrid()

    With ListView1
        ' El tipo de Listview que queremos es del tipo "reporte"
        .View = lvwReport
        ' Que muestre las líneas de separación entre datos
        .Gridlines = True
        ' Que no se puedan modificar los datos del listview
        .LabelEdit = lvwManual
        ' Añadimos las cabeceras
        .ColumnHeaders.Add , , "", 400
        .ColumnHeaders.Add , , "ID", 0
        .ColumnHeaders.Add , , "Fecha", 1400
        .ColumnHeaders.Add , , "Doc.", 1000 ', lvwColumnLeft
        .ColumnHeaders.Add , , "Nro.", 1800 ', lvwColumnRight
        .ColumnHeaders.Add , , "Importe", 1600, lvwColumnRight
        .ColumnHeaders.Add , , "Saldo", 1600, lvwColumnRight
    End With

End Sub











Private Sub sumaapagar()

Dim i As Integer

EtiTotal.Caption = 0
txtimporteapagar.Text = 0


For i = 1 To Me.ListView1.ListItems.Count
    If Me.ListView1.ListItems(i).Checked = True Then
        txtimporteapagar.Text = CDbl(txtimporteapagar.Text) + CDbl(ListView1.ListItems(i).ListSubItems(6).Text)
    End If
Next i

Call imputopago
Call TotalesdeOP

If Me.CheckSNganancias.Value = 0 Then
    If CDbl(txtimporteapagar.Text) > 0 Then
        Call GetAcumuladoParaRetenciones
        Call TotalesdeOP
    End If
End If

If retienesn = True Then
    Call reteIIBBOP
    Call TotalesdeOP
    Call NroOrdendeiibb
End If







End Sub








