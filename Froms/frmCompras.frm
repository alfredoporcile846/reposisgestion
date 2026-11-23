VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmCompras 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "C O M P R A S "
   ClientHeight    =   8520
   ClientLeft      =   3915
   ClientTop       =   990
   ClientWidth     =   12045
   Icon            =   "frmCompras.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   8520
   ScaleWidth      =   12045
   Visible         =   0   'False
   Begin VB.CommandButton btnProveedor 
      Caption         =   "Proveedores"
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
      Picture         =   "frmCompras.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   105
      Top             =   7200
      Width           =   1155
   End
   Begin VB.CommandButton cmdeliminar 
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
      Height          =   615
      Left            =   8280
      Picture         =   "frmCompras.frx":1284
      Style           =   1  'Graphical
      TabIndex        =   73
      Top             =   7200
      Width           =   1215
   End
   Begin TabDlg.SSTab Tabs 
      Height          =   6735
      Left            =   120
      TabIndex        =   0
      Top             =   360
      Width           =   11775
      _ExtentX        =   20770
      _ExtentY        =   11880
      _Version        =   393216
      Style           =   1
      TabHeight       =   520
      TabCaption(0)   =   "Datos Generales"
      TabPicture(0)   =   "frmCompras.frx":16C6
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "lblBanco"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Label17"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Label4"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Label18"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Label16"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Label1"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "Label2"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "Label3"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "Label5"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "Label15"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "Label30"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).Control(11)=   "lblcodPROV"
      Tab(0).Control(11).Enabled=   0   'False
      Tab(0).Control(12)=   "lbldescplandecuenta"
      Tab(0).Control(12).Enabled=   0   'False
      Tab(0).Control(13)=   "lbldesccentrodecosto"
      Tab(0).Control(13).Enabled=   0   'False
      Tab(0).Control(14)=   "lbldescimputacionoperativa"
      Tab(0).Control(14).Enabled=   0   'False
      Tab(0).Control(15)=   "lblidplandecta"
      Tab(0).Control(15).Enabled=   0   'False
      Tab(0).Control(16)=   "lblidcentrocosto"
      Tab(0).Control(16).Enabled=   0   'False
      Tab(0).Control(17)=   "LblIDImputacionoperativa"
      Tab(0).Control(17).Enabled=   0   'False
      Tab(0).Control(18)=   "Label12"
      Tab(0).Control(18).Enabled=   0   'False
      Tab(0).Control(19)=   "Label33"
      Tab(0).Control(19).Enabled=   0   'False
      Tab(0).Control(20)=   "Label34"
      Tab(0).Control(20).Enabled=   0   'False
      Tab(0).Control(21)=   "cmbLetra"
      Tab(0).Control(21).Enabled=   0   'False
      Tab(0).Control(22)=   "cmbBco"
      Tab(0).Control(22).Enabled=   0   'False
      Tab(0).Control(23)=   "cmbTipo"
      Tab(0).Control(23).Enabled=   0   'False
      Tab(0).Control(24)=   "txtNroSuc"
      Tab(0).Control(24).Enabled=   0   'False
      Tab(0).Control(25)=   "cmbCondPago"
      Tab(0).Control(25).Enabled=   0   'False
      Tab(0).Control(26)=   "cmbTipoProve"
      Tab(0).Control(26).Enabled=   0   'False
      Tab(0).Control(27)=   "cmbCompbte"
      Tab(0).Control(27).Enabled=   0   'False
      Tab(0).Control(28)=   "txtCuit"
      Tab(0).Control(28).Enabled=   0   'False
      Tab(0).Control(29)=   "txtNro"
      Tab(0).Control(29).Enabled=   0   'False
      Tab(0).Control(30)=   "Frame1"
      Tab(0).Control(30).Enabled=   0   'False
      Tab(0).Control(31)=   "Frame2"
      Tab(0).Control(31).Enabled=   0   'False
      Tab(0).Control(32)=   "Frame3"
      Tab(0).Control(32).Enabled=   0   'False
      Tab(0).Control(33)=   "Frame4"
      Tab(0).Control(33).Enabled=   0   'False
      Tab(0).Control(34)=   "txtfecha"
      Tab(0).Control(34).Enabled=   0   'False
      Tab(0).Control(35)=   "txtimputacion"
      Tab(0).Control(35).Enabled=   0   'False
      Tab(0).Control(36)=   "txtnombrEPROV"
      Tab(0).Control(36).Enabled=   0   'False
      Tab(0).Control(37)=   "Command2"
      Tab(0).Control(37).Enabled=   0   'False
      Tab(0).Control(38)=   "btnplandecuentas"
      Tab(0).Control(38).Enabled=   0   'False
      Tab(0).Control(39)=   "btncentrodecosto"
      Tab(0).Control(39).Enabled=   0   'False
      Tab(0).Control(40)=   "btnImpOInterna"
      Tab(0).Control(40).Enabled=   0   'False
      Tab(0).ControlCount=   41
      TabCaption(1)   =   "Detalle"
      TabPicture(1)   =   "frmCompras.frx":16E2
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Label19"
      Tab(1).Control(1)=   "lblTotalDetalles"
      Tab(1).Control(2)=   "Label38"
      Tab(1).Control(3)=   "Grd"
      Tab(1).Control(4)=   "btnaddmp"
      Tab(1).Control(5)=   "btnaddim"
      Tab(1).Control(6)=   "btnaddprd"
      Tab(1).Control(7)=   "btnborraritem"
      Tab(1).Control(8)=   "btnborrartodos"
      Tab(1).Control(9)=   "txtDetalleBonificacion"
      Tab(1).Control(10)=   "txtCODBarras"
      Tab(1).ControlCount=   11
      TabCaption(2)   =   "Búsqueda"
      TabPicture(2)   =   "frmCompras.frx":16FE
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "txtBusNombre"
      Tab(2).Control(1)=   "txtcodprov"
      Tab(2).Control(2)=   "btnquitarnombre"
      Tab(2).Control(3)=   "btnaddcliente"
      Tab(2).Control(4)=   "txtBusfecha"
      Tab(2).Control(5)=   "btnBuscar"
      Tab(2).Control(6)=   "GrdBusqueda"
      Tab(2).Control(7)=   "txtBusSuc"
      Tab(2).Control(8)=   "cmbBusComp"
      Tab(2).Control(9)=   "txtBusCUIT"
      Tab(2).Control(10)=   "txtBusNumero"
      Tab(2).Control(11)=   "lblResultados"
      Tab(2).Control(12)=   "Label24"
      Tab(2).Control(13)=   "Label23"
      Tab(2).Control(14)=   "Label22"
      Tab(2).Control(15)=   "Label21"
      Tab(2).Control(16)=   "Label20"
      Tab(2).ControlCount=   17
      Begin VB.TextBox txtCODBarras 
         Height          =   315
         Left            =   -74880
         TabIndex        =   114
         Top             =   5520
         Width           =   3255
      End
      Begin VB.TextBox txtDetalleBonificacion 
         Alignment       =   1  'Right Justify
         CausesValidation=   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   480
         Left            =   -68400
         TabIndex        =   112
         Text            =   "0.00"
         Top             =   5880
         Width           =   1215
      End
      Begin VB.CommandButton btnImpOInterna 
         Caption         =   "..."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   6720
         TabIndex        =   95
         Top             =   5040
         Width           =   375
      End
      Begin VB.TextBox txtBusNombre 
         Height          =   315
         Left            =   -72480
         Locked          =   -1  'True
         TabIndex        =   93
         Top             =   720
         Width           =   4215
      End
      Begin VB.TextBox txtcodprov 
         Height          =   315
         Left            =   -73440
         Locked          =   -1  'True
         TabIndex        =   92
         Top             =   720
         Width           =   975
      End
      Begin VB.CommandButton btnquitarnombre 
         Height          =   315
         Left            =   -67920
         Picture         =   "frmCompras.frx":171A
         Style           =   1  'Graphical
         TabIndex        =   91
         Top             =   720
         Width           =   375
      End
      Begin VB.CommandButton btnaddcliente 
         Caption         =   "...."
         Height          =   315
         Left            =   -68280
         TabIndex        =   90
         Top             =   720
         Width           =   375
      End
      Begin VB.CommandButton btnborrartodos 
         Caption         =   "Borrar todo"
         Height          =   375
         Left            =   -72720
         TabIndex        =   89
         Top             =   5040
         Width           =   1095
      End
      Begin VB.CommandButton btnborraritem 
         Caption         =   "Borrar Item"
         Height          =   375
         Left            =   -73800
         TabIndex        =   88
         Top             =   5040
         Width           =   1095
      End
      Begin VB.CommandButton btnaddprd 
         Caption         =   "Productos"
         Height          =   375
         Left            =   -74880
         TabIndex        =   87
         Top             =   5040
         Width           =   1095
      End
      Begin VB.CommandButton btnaddim 
         Caption         =   "Insumos"
         Height          =   375
         Left            =   -60240
         TabIndex        =   86
         Top             =   2520
         Width           =   1095
      End
      Begin VB.CommandButton btnaddmp 
         Caption         =   "Mat. Prima"
         Height          =   375
         Left            =   -60480
         TabIndex        =   85
         Top             =   1560
         Width           =   1095
      End
      Begin VB.CommandButton btncentrodecosto 
         Caption         =   "..."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   6720
         TabIndex        =   84
         Top             =   4680
         Width           =   375
      End
      Begin VB.CommandButton btnplandecuentas 
         Caption         =   "..."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   6720
         TabIndex        =   83
         Top             =   4320
         Width           =   375
      End
      Begin VB.CommandButton Command2 
         Caption         =   "..."
         Height          =   315
         Left            =   7560
         TabIndex        =   80
         Top             =   1440
         Width           =   255
      End
      Begin VB.TextBox txtnombrEPROV 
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
         Left            =   3720
         TabIndex        =   79
         Top             =   1440
         Width           =   3855
      End
      Begin VB.TextBox txtimputacion 
         BackColor       =   &H00FFFFFF&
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
         Left            =   1560
         MaxLength       =   7
         TabIndex        =   72
         Top             =   840
         Width           =   1095
      End
      Begin VB.TextBox txtfecha 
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
         TabIndex        =   70
         Top             =   840
         Width           =   1335
      End
      Begin VB.Frame Frame4 
         Height          =   1150
         Left            =   8760
         TabIndex        =   64
         Top             =   4200
         Width           =   2895
         Begin VB.TextBox txtExento 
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
            Left            =   1320
            TabIndex        =   66
            Top             =   600
            Width           =   1455
         End
         Begin VB.TextBox txtNoGrav 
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
            Left            =   1320
            TabIndex        =   65
            Top             =   240
            Width           =   1455
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "No Grav."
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
            Left            =   405
            TabIndex        =   68
            Top             =   240
            Width           =   900
         End
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Exento"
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
            Left            =   360
            TabIndex        =   67
            Top             =   600
            Width           =   900
         End
      End
      Begin VB.Frame Frame3 
         Height          =   855
         Left            =   120
         TabIndex        =   63
         Top             =   5400
         Width           =   11535
         Begin VB.TextBox txttotal 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0E0FF&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   13.5
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   405
            Left            =   8280
            Locked          =   -1  'True
            TabIndex        =   76
            Top             =   240
            Width           =   3135
         End
         Begin VB.Label Label32 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Total del Comprobante:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   18
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000C0&
            Height          =   435
            Left            =   4080
            TabIndex        =   82
            Top             =   240
            Width           =   4020
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Netos"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1695
         Left            =   120
         TabIndex        =   47
         Top             =   2520
         Width           =   8655
         Begin VB.TextBox txtneto4 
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
            Left            =   7200
            TabIndex        =   108
            Top             =   840
            Width           =   1320
         End
         Begin VB.ComboBox cmbcodiva4 
            Height          =   315
            Left            =   7200
            TabIndex        =   107
            Top             =   480
            Width           =   735
         End
         Begin VB.TextBox Txtiva_4 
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
            Left            =   7200
            Locked          =   -1  'True
            TabIndex        =   106
            Top             =   1200
            Width           =   1320
         End
         Begin VB.TextBox Txtiva_2 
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
            Left            =   2760
            Locked          =   -1  'True
            TabIndex        =   94
            Top             =   1200
            Width           =   1695
         End
         Begin VB.TextBox Txtiva_3 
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
            Left            =   5040
            Locked          =   -1  'True
            TabIndex        =   75
            Top             =   1200
            Width           =   1685
         End
         Begin VB.TextBox Txtiva_1 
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
            Left            =   600
            Locked          =   -1  'True
            TabIndex        =   74
            Top             =   1200
            Width           =   1575
         End
         Begin VB.ComboBox cmbCodIva 
            Height          =   315
            Left            =   600
            TabIndex        =   53
            Top             =   480
            Width           =   1335
         End
         Begin VB.TextBox txtNeto 
            Alignment       =   1  'Right Justify
            CausesValidation=   0   'False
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
            Left            =   600
            TabIndex        =   52
            Top             =   840
            Width           =   1575
         End
         Begin VB.TextBox txtneto2 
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
            Left            =   2760
            TabIndex        =   51
            Top             =   840
            Width           =   1695
         End
         Begin VB.ComboBox cmbcodiva2 
            Height          =   315
            Left            =   2760
            TabIndex        =   50
            Top             =   480
            Width           =   1335
         End
         Begin VB.ComboBox cmbcodiva3 
            Height          =   315
            Left            =   5040
            TabIndex        =   49
            Top             =   480
            Width           =   1335
         End
         Begin VB.TextBox txtneto3 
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
            Left            =   5040
            TabIndex        =   48
            Top             =   840
            Width           =   1685
         End
         Begin VB.Label Label37 
            Alignment       =   1  'Right Justify
            Caption         =   "Neto:"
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
            Left            =   6720
            TabIndex        =   111
            Top             =   840
            Width           =   495
         End
         Begin VB.Label Label36 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Tasa IVA:"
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
            Left            =   7200
            TabIndex        =   110
            Top             =   240
            Width           =   855
         End
         Begin VB.Label Label35 
            Alignment       =   1  'Right Justify
            Caption         =   "IVA"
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
            Left            =   6720
            TabIndex        =   109
            Top             =   1200
            Width           =   375
         End
         Begin VB.Label Label29 
            Caption         =   "IVA"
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
            Left            =   4560
            TabIndex        =   62
            Top             =   1200
            Width           =   495
         End
         Begin VB.Label Label28 
            Caption         =   "IVA"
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
            TabIndex        =   61
            Top             =   1200
            Width           =   375
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "IVA"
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
            Height          =   315
            Left            =   120
            TabIndex        =   60
            Top             =   1200
            Width           =   435
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Neto:"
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
            TabIndex        =   59
            Top             =   840
            Width           =   495
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Tasa  IVA"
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
            TabIndex        =   58
            Top             =   240
            Width           =   975
         End
         Begin VB.Label Label25 
            Caption         =   "Neto:"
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
            TabIndex        =   57
            Top             =   840
            Width           =   495
         End
         Begin VB.Label Label26 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Tasa IVA:"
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
            Left            =   2640
            TabIndex        =   56
            Top             =   240
            Width           =   975
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Tasa IVA:"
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
            Left            =   5040
            TabIndex        =   55
            Top             =   240
            Width           =   855
         End
         Begin VB.Label Label27 
            Caption         =   "Neto:"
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
            Left            =   4560
            TabIndex        =   54
            Top             =   840
            Width           =   495
         End
      End
      Begin VB.Frame Frame1 
         Caption         =   "Percepciones"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1695
         Left            =   8760
         TabIndex        =   42
         Top             =   2520
         Width           =   2895
         Begin VB.TextBox txtganan 
            Alignment       =   1  'Right Justify
            Height          =   285
            Left            =   1320
            TabIndex        =   77
            Top             =   1200
            Width           =   1455
         End
         Begin VB.TextBox txtRetIva 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   1320
            TabIndex        =   44
            Top             =   480
            Width           =   1455
         End
         Begin VB.TextBox txtRetIngBruto 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   1320
            TabIndex        =   43
            Top             =   840
            Width           =   1455
         End
         Begin VB.Label Label31 
            Alignment       =   1  'Right Justify
            Caption         =   "Ganancias"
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
            Left            =   240
            TabIndex        =   78
            Top             =   1200
            Width           =   1005
         End
         Begin VB.Label Label13 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "IVA"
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
            Height          =   315
            Left            =   240
            TabIndex        =   46
            Top             =   480
            Width           =   1005
         End
         Begin VB.Label Label14 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Ingr. Brutos"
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
            Height          =   315
            Left            =   240
            TabIndex        =   45
            Top             =   840
            Width           =   1005
         End
      End
      Begin VB.TextBox txtBusfecha 
         Height          =   315
         Left            =   -74880
         TabIndex        =   41
         Top             =   720
         Width           =   1335
      End
      Begin VB.CommandButton btnBuscar 
         Caption         =   "&Buscar"
         Height          =   615
         Left            =   -66600
         TabIndex        =   39
         Top             =   600
         Width           =   1215
      End
      Begin MSFlexGridLib.MSFlexGrid GrdBusqueda 
         Height          =   4575
         Left            =   -74880
         TabIndex        =   38
         Top             =   1800
         Width           =   11415
         _ExtentX        =   20135
         _ExtentY        =   8070
         _Version        =   393216
         RowHeightMin    =   315
         AllowUserResizing=   1
         Appearance      =   0
      End
      Begin VB.TextBox txtBusSuc 
         Height          =   315
         Left            =   -74880
         TabIndex        =   32
         Top             =   1320
         Width           =   615
      End
      Begin VB.ComboBox cmbBusComp 
         Height          =   315
         Left            =   -72960
         Style           =   2  'Dropdown List
         TabIndex        =   31
         Top             =   1320
         Width           =   2055
      End
      Begin VB.TextBox txtBusCUIT 
         Height          =   315
         Left            =   -70680
         TabIndex        =   30
         Top             =   1320
         Width           =   1455
      End
      Begin VB.TextBox txtBusNumero 
         DataField       =   "NUMERO"
         Height          =   315
         Left            =   -74280
         TabIndex        =   29
         Top             =   1320
         Width           =   1095
      End
      Begin VB.TextBox txtNro 
         Alignment       =   1  'Right Justify
         DataField       =   "NUMERO"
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
         Left            =   8040
         MaxLength       =   8
         TabIndex        =   9
         Top             =   840
         Width           =   1215
      End
      Begin VB.TextBox txtCuit 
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
         Left            =   8040
         TabIndex        =   8
         Top             =   1440
         Width           =   2055
      End
      Begin VB.ComboBox cmbCompbte 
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
         Left            =   5160
         Style           =   2  'Dropdown List
         TabIndex        =   7
         Top             =   840
         Width           =   2175
      End
      Begin VB.ComboBox cmbTipoProve 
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
         TabIndex        =   6
         Top             =   1440
         Width           =   2655
      End
      Begin VB.ComboBox cmbCondPago 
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
         TabIndex        =   5
         Top             =   2040
         Width           =   3855
      End
      Begin VB.TextBox txtNroSuc 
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
         Left            =   7440
         MaxLength       =   4
         TabIndex        =   4
         Top             =   840
         Width           =   615
      End
      Begin VB.ComboBox cmbTipo 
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
         Left            =   3120
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   840
         Width           =   1815
      End
      Begin VB.ComboBox cmbBco 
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
         Left            =   4080
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   2040
         Visible         =   0   'False
         Width           =   4695
      End
      Begin VB.ComboBox cmbLetra 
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
         Left            =   9360
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   840
         Width           =   735
      End
      Begin MSFlexGridLib.MSFlexGrid Grd 
         Height          =   4455
         Left            =   -74880
         TabIndex        =   21
         Top             =   480
         Width           =   11295
         _ExtentX        =   19923
         _ExtentY        =   7858
         _Version        =   393216
         RowHeightMin    =   315
         Appearance      =   0
      End
      Begin VB.Label Label38 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "% Bonif."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   -69600
         TabIndex        =   113
         Top             =   5880
         Width           =   1005
      End
      Begin VB.Label Label34 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Imputación operativa interna:"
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
         TabIndex        =   104
         Top             =   5040
         Width           =   2550
      End
      Begin VB.Label Label33 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Centro de costo:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   120
         TabIndex        =   103
         Top             =   4680
         Width           =   2600
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Plan de Cuenta:"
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
         TabIndex        =   102
         Top             =   4320
         Width           =   1440
      End
      Begin VB.Label LblIDImputacionoperativa 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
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
         Height          =   285
         Left            =   2760
         TabIndex        =   101
         Top             =   5040
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.Label lblidcentrocosto 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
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
         Height          =   285
         Left            =   2760
         TabIndex        =   100
         Top             =   4680
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.Label lblidplandecta 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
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
         Height          =   285
         Left            =   2760
         TabIndex        =   99
         Top             =   4320
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.Label lbldescimputacionoperativa 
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
         Height          =   285
         Left            =   2760
         TabIndex        =   98
         Top             =   5040
         Width           =   3975
      End
      Begin VB.Label lbldesccentrodecosto 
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
         Height          =   285
         Left            =   2760
         TabIndex        =   97
         Top             =   4680
         Width           =   3975
      End
      Begin VB.Label lbldescplandecuenta 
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
         Height          =   285
         Left            =   2760
         TabIndex        =   96
         Top             =   4320
         Width           =   3975
      End
      Begin VB.Label lblcodPROV 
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
         Height          =   360
         Left            =   2880
         TabIndex        =   81
         Top             =   1440
         Width           =   855
      End
      Begin VB.Label Label30 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "M.Imputación"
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
         Height          =   240
         Left            =   1560
         TabIndex        =   71
         Top             =   600
         Width           =   1380
      End
      Begin VB.Label lblResultados 
         Alignment       =   1  'Right Justify
         Caption         =   "..."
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
         Left            =   -68640
         TabIndex        =   40
         Top             =   1440
         Width           =   3855
      End
      Begin VB.Label Label24 
         BackStyle       =   0  'Transparent
         Caption         =   "C.U.I.T"
         Height          =   315
         Left            =   -70680
         TabIndex        =   37
         Top             =   1080
         Width           =   735
      End
      Begin VB.Label Label23 
         BackStyle       =   0  'Transparent
         Caption         =   "Fecha"
         Height          =   315
         Left            =   -74880
         TabIndex        =   36
         Top             =   480
         Width           =   1215
      End
      Begin VB.Label Label22 
         BackStyle       =   0  'Transparent
         Caption         =   "Numero:"
         Height          =   315
         Left            =   -74880
         TabIndex        =   35
         Top             =   1080
         Width           =   1335
      End
      Begin VB.Label Label21 
         BackStyle       =   0  'Transparent
         Caption         =   "Razon Social:"
         Height          =   315
         Left            =   -73440
         TabIndex        =   34
         Top             =   480
         Width           =   1335
      End
      Begin VB.Label Label20 
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo de Comprobante"
         Height          =   315
         Left            =   -72960
         TabIndex        =   33
         Top             =   1080
         Width           =   2055
      End
      Begin VB.Label lblTotalDetalles 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0.00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -66240
         TabIndex        =   23
         Top             =   5880
         Width           =   2655
      End
      Begin VB.Label Label19 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Total"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   -66960
         TabIndex        =   22
         Top             =   5880
         Width           =   615
      End
      Begin VB.Label Label15 
         BackStyle       =   0  'Transparent
         Caption         =   "Letra"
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
         Left            =   9360
         TabIndex        =   19
         Top             =   600
         Width           =   735
      End
      Begin VB.Label Label5 
         BackStyle       =   0  'Transparent
         Caption         =   "Comprobante:"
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
         Left            =   5160
         TabIndex        =   18
         Top             =   600
         Width           =   1695
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Razon Social:"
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
         Left            =   2880
         TabIndex        =   17
         Top             =   1200
         Width           =   1815
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Numero:"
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
         Left            =   7440
         TabIndex        =   16
         Top             =   600
         Width           =   1335
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Fecha"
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
         TabIndex        =   15
         Top             =   600
         Width           =   1215
      End
      Begin VB.Label Label16 
         BackStyle       =   0  'Transparent
         Caption         =   "C.U.I.T"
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
         Left            =   8040
         TabIndex        =   14
         Top             =   1200
         Width           =   735
      End
      Begin VB.Label Label18 
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo Proveedor"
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
         TabIndex        =   13
         Top             =   1200
         Width           =   1935
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "Cond. Pago:"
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
         TabIndex        =   12
         Top             =   1800
         Width           =   1575
      End
      Begin VB.Label Label17 
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo:"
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
         Left            =   3120
         TabIndex        =   11
         Top             =   600
         Width           =   615
      End
      Begin VB.Label lblBanco 
         BackStyle       =   0  'Transparent
         Caption         =   "Banco:"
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
         Left            =   4080
         TabIndex        =   10
         Top             =   1800
         Visible         =   0   'False
         Width           =   915
      End
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00C0FFFF&
      Caption         =   "&Guardar"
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
      Left            =   9480
      Picture         =   "frmCompras.frx":1CA4
      Style           =   1  'Graphical
      TabIndex        =   27
      Top             =   7200
      Width           =   1215
   End
   Begin VB.CommandButton btnSalir 
      Caption         =   "&Salir"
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
      Left            =   10680
      Picture         =   "frmCompras.frx":222E
      Style           =   1  'Graphical
      TabIndex        =   28
      Top             =   7200
      Width           =   1215
   End
   Begin VB.CommandButton btnDelComp 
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
      Height          =   615
      Left            =   7080
      Picture         =   "frmCompras.frx":2570
      Style           =   1  'Graphical
      TabIndex        =   26
      Top             =   7200
      Width           =   1215
   End
   Begin VB.CommandButton btnEditComp 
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
      Height          =   615
      Left            =   5880
      Picture         =   "frmCompras.frx":2F72
      Style           =   1  'Graphical
      TabIndex        =   25
      Top             =   7200
      Width           =   1215
   End
   Begin VB.CommandButton btnNewComp 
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
      Height          =   615
      Left            =   4680
      Picture         =   "frmCompras.frx":34FC
      Style           =   1  'Graphical
      TabIndex        =   24
      Top             =   7200
      Width           =   1215
   End
   Begin VB.Label lblflato 
      Height          =   495
      Left            =   1560
      TabIndex        =   69
      Top             =   7200
      Width           =   855
   End
   Begin VB.Label lblDeleted 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "COMPROBANTE ANULADO"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000C0&
      Height          =   255
      Left            =   0
      TabIndex        =   20
      Top             =   0
      Visible         =   0   'False
      Width           =   11895
   End
   Begin VB.Menu Ptos 
      Caption         =   "Productos"
   End
End
Attribute VB_Name = "frmCompras"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'cantidad de Lineas del grid

Const GRIDLINEAS = 100

Dim conn As New ADODB.Connection



'Dim rsAltaDeDatos As Recordset
'Dim rsDetalle As Recordset
'Dim rsArt As Recordset
'Dim rsstock As Recordset
'Dim Rsbusqueda As DAO.Recordset
'Dim rsProvee As Recordset
'Dim rsProveeGastos  As Recordset



Dim Rsbusqueda As New ADODB.Recordset





Const sfmtNUMBER = "#########0.00"
Const fmtNUMERO = "########0.00"



Dim idcomprobante As Long
Dim XIDprov As Long

Dim nlineagrid As Long
Dim LineaInEdit As Long

Dim lFirstActivate As Boolean



Dim lInEdit As Boolean
Dim lModificacion As Boolean

Private Sub GastoBancario(Id As Long)

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset
Dim sql As String

sql = " DELETE FROM BancosOperaciones WHERE IdOdepago = " & Id
conn.Execute (sql)

'If lModificacion = False Then
    
    If UCase(cmbTipo.Text) = "GASTO BANCARIO" Then
        sql = "select * from BancosOperaciones"
        rs.Open sql, conn, adOpenDynamic, adLockOptimistic
        rs.AddNew
            rs!DepExt = "G"    'Gasto Bancario
            rs!FechaOperacion = Format(Date, "dd/mm/yyyy")
            If cmbBco.Text <> "" Then
                rs!BancoOperacion = GetRightCode(cmbBco.Text)
                rs!BancoCheque = GetRightCode(cmbBco.Text)
            End If
            rs!ImpCheque = 0
            rs!ImpEfectivo = CCur(Me.txttotal.Text)
            rs!IdOdepago = Id
        rs.Update
        rs.Close
    End If

'End If


End Sub

Private Sub btnaddcliente_Click()
    OPIMPRIMIR = "CCBUSPROV"
    frmBUSPROVEEDORES.Show vbModal
    OPIMPRIMIR = ""
End Sub

Private Sub btnaddim_Click()

OPIMPRIMIR = "COMPAS"
frmBUSINSUMOS.Show vbModal
OPIMPRIMIR = ""



End Sub

Private Sub btnaddmp_Click()

OPIMPRIMIR = "COMPAS"
frmBUSMATERIAPRIMA.Show vbModal
OPIMPRIMIR = ""


End Sub

Private Sub btnaddprd_Click()

OPIMPRIMIR = ""


'lblidproveedor

With frmBUSPRODUCTOS
    .lblDestino.Caption = "COMPAS"
    
    .lblidproveedor.Caption = XIDprov
    .lblcodigoproveedor.Caption = lblcodPROV.Caption
    .lblbusproveedor.Caption = txtnombrEPROV.Text
    
    .Show vbModal
End With


End Sub

Private Sub btnborraritem_Click()

Dim strMsg As String
Dim nDesp As Long
Dim nDesp2 As Long


For nDesp = 1 To Grd.Cols - 1
    Grd.TextMatrix(Grd.RowSel, nDesp) = ""
Next
    
For nDesp2 = 1 To Grd.Rows - 1
    If nDesp2 < GRIDLINEAS - 1 Then
        If Grd.TextMatrix(nDesp2, 1) = "" Then
            If Grd.TextMatrix(nDesp2 + 1, 1) <> "" Then
                For nDesp = 1 To Grd.Cols - 1
                    Grd.TextMatrix(nDesp2, nDesp) = Grd.TextMatrix(nDesp2 + 1, nDesp)
                    Grd.TextMatrix(nDesp2 + 1, nDesp) = ""
                Next
            End If
        End If
    End If
Next
Call SumarTotales



End Sub

Private Sub btnborrartodos_Click()

  Dim strMsg As String
    strMsg = "¿Está seguro que desea anular todos lo datos" & Chr(13) & " cargados en el comprobante?"
    If MsgBox(strMsg, vbYesNo + vbQuestion, "Atención") = vbYes Then
        Call InitGrid
        Call SumarTotales
    End If


End Sub

Private Sub btnBuscar_Click()


Dim ssql As String

    MousePointer = vbHourglass

    ssql = ""
    
    If txtBusfecha <> "" Then
        ssql = ssql & IIf(Len(ssql) > 0, " AND ", "")
        ssql = ssql & "Fecha = '" & FechaToAAAAmmdd(txtBusfecha.Text)
    End If
    
    If txtBusNombre <> "" Then
        ssql = ssql & IIf(Len(ssql) > 0, " AND ", "")
        ssql = ssql & " RazonSocial = '" & txtBusNombre & "' "
    End If
    
    If txtBusSuc <> "" Then
        ssql = ssql & IIf(Len(ssql) > 0, " AND ", "")
        ssql = ssql & " NroSuc = '" & txtBusSuc & "'"
    End If
    
    If txtBusNumero <> "" Then
        ssql = ssql & IIf(Len(ssql) > 0, " AND ", "")
        ssql = ssql & " Numero = '" & txtBusNumero & "'"
    End If
    
    If txtBusCUIT <> "" Then
        ssql = ssql & IIf(Len(ssql) > 0, " AND ", "")
        ssql = ssql & " Cuit = '" & txtBusCUIT & "'"
    End If
    
    If cmbBusComp.Text <> "" Then
        ssql = ssql & IIf(Len(ssql) > 0, " AND ", "")
        ssql = ssql & " COMPBTE = '" & cmbBusComp.Text & "'"
    End If
    
   
    If lblflato.BorderStyle = 1 Then
        ssql = ssql & IIf(Len(ssql) > 0, " AND ", "")
        ssql = ssql & " flato = " & 1
    Else
        ssql = ssql & IIf(Len(ssql) > 0, " AND ", "")
        ssql = ssql & " flato = " & 0
    End If
   
    ssql = "SELECT * FROM altas_de_datos WHERE ((Not (  Altas_de_Datos.TIPO = 7 And Not  altas_de_datos.TIPO = 26)) " & IIf(ssql = "", "", " AND " & ssql) & ") order by  FECHA ,  NUMERO "
    
    'MsgBox ssql
    
    
    
    
    Rsbusqueda.Open ssql, conn, adLockOptimistic
    If (Rsbusqueda.BOF And Rsbusqueda.EOF) = False Then
        Call LoadBusqueda
    Else
        GrdBusqueda.Rows = 1
        lblResultados = "Coincidencias : 0"
    End If
    Rsbusqueda.Close
    MousePointer = vbNormal
End Sub

Private Sub LoadBusqueda()
Dim nLinea As Long
nLinea = 1
Rsbusqueda.MoveFirst
With Rsbusqueda
    Do While Not .EOF
        If GrdBusqueda.Rows <= nLinea Then
            GrdBusqueda.Rows = GrdBusqueda.Rows + 100
            DoEvents
        End If
        GrdBusqueda.TextMatrix(nLinea, 0) = Rsbusqueda!Id
        GrdBusqueda.TextMatrix(nLinea, 1) = IIf(IsNull(Rsbusqueda!Fecha), "", Rsbusqueda!Fecha)
        GrdBusqueda.TextMatrix(nLinea, 2) = Rsbusqueda!Compbte
        GrdBusqueda.TextMatrix(nLinea, 3) = Rsbusqueda!NROSUC & "-" & Rsbusqueda!NUMERO
        GrdBusqueda.TextMatrix(nLinea, 4) = IIf(IsNull(Rsbusqueda!RazonSocial), "", Rsbusqueda!RazonSocial)
        GrdBusqueda.TextMatrix(nLinea, 5) = IIf(IsNull(Rsbusqueda!CUIT), "", Rsbusqueda!CUIT)
        GrdBusqueda.TextMatrix(nLinea, 6) = Format(Rsbusqueda!total, fmtIMPORTE2)
        GrdBusqueda.TextMatrix(nLinea, 7) = Rsbusqueda!Id
        nLinea = nLinea + 1
        .MoveNext
    Loop
    GrdBusqueda.Rows = nLinea
    lblResultados = "Coincidencias : " & nLinea - 1
End With

End Sub

Private Sub btncentrodecosto_Click()


Formcentrodecosto.lblestadodestino.Caption = "ING_COMPRAS"
Formcentrodecosto.Show vbModal



End Sub

Private Sub btnDelComp_Click()
Dim sMsg As String
Dim sql As String
If idcomprobante > 0 Then
    sMsg = "Esta seguro que desea dar de baja este comprobante ?"
    If MsgBox(sMsg, vbYesNo + vbQuestion + vbDefaultButton2, "Atención") = vbYes Then
        'Elimino el comprobante
        
        sql = " UPDATE  altas_de_datos  SET altas_de_datos.NETO = 0, Altas_de_Datos.NETO2 = 0, Altas_de_Datos.NETO3 = 0, Altas_de_Datos.IVA21 = 0,  " & _
              " Altas_de_Datos.IVA105 = 0, Altas_de_Datos.Iva27 = 0, Altas_de_Datos.NOGRAVADO = 0, Altas_de_Datos.EXENTO = 0, Altas_de_Datos.RETENIVA = 0, " & _
              " Altas_de_Datos.RETENIBR = 0, Altas_de_Datos.RETGANAN = 0, Altas_de_Datos.TOTAL = 0, Altas_de_Datos.IMPRECI = 0, Altas_de_Datos.EFECTIVO = 0, " & _
              " Altas_de_Datos.CHEQUES = 0, Altas_de_Datos.Anulado = 1, Altas_de_Datos.Rg2784 = 0, Altas_de_Datos.ChequesPropios = 0, Altas_de_Datos.ChequesTerceros = 0, " & _
              " Altas_de_Datos.coefIIBB = 0, Altas_de_Datos.NetoIIBB = 0, Altas_de_Datos.Tgacumulado = 0, Altas_de_Datos.tgactual = 0, Altas_de_Datos.tgretenido = 0 " & _
              " WHERE  Altas_de_Datos.ID = " & idcomprobante
        
        conn.Execute (sql)
        
        'Db.Execute "UPDATE ArtxFact_Comp SET Eliminado=true WHERE IdHeader=" & id
        'Elimino el stock
        'Db.Execute "UPDATE Stock SET Eliminado=true WHERE IdHeader=" & id
        
        
        sql = "delete from stock where idheader=" & idcomprobante
        conn.Execute (sql)
        
        sql = "delete from artxfact_comp where idheader=" & idcomprobante
        conn.Execute (sql)
        
        sql = "Delete * From BancosOperaciones WHERE IdOdepago=" & idcomprobante
        conn.Execute (sql)

        
        
        
        Call Limpio
        Call EnableEdit(False)

        
        
        
        
        MsgBox "Comprobante  Anulado  ", vbInformation, "Aviso"
    End If
End If
End Sub

Private Sub btnEditComp_Click()
    If idcomprobante > 0 Then
        EnableEdit True
        lModificacion = True
    End If
End Sub

Private Sub btnGuardar_Click()
Dim sMsg As String
    
    sMsg = ""
    If txtNro.Text = "" Then
        sMsg = sMsg & Chr(13) & "- Numero de comprobante"
    End If
    
    
    If txtfecha.Text = "" Then
        sMsg = sMsg & Chr(13) & "- Fecha "
    End If
    
    If txtimputacion.Text = "" Then
        sMsg = sMsg & Chr(13) & "- Mes de Imputación "
    End If
    
    
    If IsDate(txtfecha.Text) = False Then
        sMsg = sMsg & Chr(13) & "- Fecha incorrecta "
    End If
    
    
    If Me.txtnombrEPROV.Text = "" Then
        sMsg = sMsg & Chr(13) & "- Razón Social del Proveedor"
    End If
    
    If cmbCompbte.Text = "" Then
        sMsg = sMsg & Chr(13) & "- Tipo de comprobante"
    End If
    
    If cmbTipoProve.Text = "" Then
        sMsg = sMsg & Chr(13) & "- Tipo de Proveedor"
    End If
    
    If cmbTipo.Text = "" Then
        sMsg = sMsg & Chr(13) & "- Tipo de Operacion"
    End If
    
    If Me.txttotal.Text = "" Then
        sMsg = sMsg & Chr(13) & "- Total"
    End If
    
    If Me.lblcodPROV.Caption = "" Then
        lblcodPROV.Caption = 0
    End If
    
    
    If lModificacion = False Then
        If yacargado Then
            sMsg = sMsg & Chr(13) & "- El comprobante ya esta cargado"
        End If
    End If
    
     
     If sMsg <> "" Then
        sMsg = "Faltan los siguiente datos para poder guardar el comprobante" & sMsg
        MsgBox sMsg, vbOKOnly + vbExclamation, kATENCION
    Else
        Call GraboComprobante
       
    End If
End Sub


Private Sub btnGuardar_KeyPress(KeyAscii As Integer)
 Me.btnGuardar.BackColor = &H8000000F
End Sub

Private Sub btnImpOInterna_Click()

Formcentrooperativo.lblestadodestino.Caption = "ING_COMPRAS"
Formcentrooperativo.Show vbModal



End Sub

Private Sub btnNewComp_Click()
    
    Call Limpio
    
    cmbCodIva.Text = "21%"
    cmbcodiva2.Text = "10.5%"
    cmbcodiva3.Text = "27%"
    cmbcodiva4.Text = "2.5%"
    
    cmbCodIva.Enabled = False
    cmbcodiva2.Enabled = False
    cmbcodiva3.Enabled = False
    cmbcodiva4.Enabled = False
    
    
    lblDeleted.Visible = False
    
    Call EnableEdit(True)
    
    
    lModificacion = False
    txtfecha = "" 'Format(Date, "dd/mm/yyyy")
    txtfecha.SetFocus
    
    Me.Tabs.Tab = 0

End Sub

Private Sub CargarGridArt()

Dim sql As String

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim nLinea As Long
Call ClearGrid(Grd)

sql = "SELECT * FROM ArtxFact_Comp WHERE idHeader=" & GrdBusqueda.TextMatrix(GrdBusqueda.Row, 0) & " ORDER BY id "

rs.Open sql, conn, adLockOptimistic

With rs
    If (.BOF And .EOF) = False Then
         
         nLinea = 1
         While Not .EOF
            Grd.TextMatrix(nLinea, 0) = IIf(IsNull(!Idart), 0, !Idart)
            Grd.TextMatrix(nLinea, 1) = !Codigoart
            Grd.TextMatrix(nLinea, 2) = !Cantidad
            Grd.TextMatrix(nLinea, 3) = !Descripcion
            
            Grd.TextMatrix(nLinea, 4) = Format(!PU, fmtNUMERO)
            
            Grd.TextMatrix(nLinea, 5) = Format(!bonif, fmtNUMERO)
            Grd.TextMatrix(nLinea, 6) = Format(!Importe, fmtIMPORTE2)
            Grd.TextMatrix(nLinea, 7) = GrdBusqueda.TextMatrix(GrdBusqueda.Row, 0)
            
            
            
            nLinea = nLinea + 1
            .MoveNext
         Wend
    End If
End With

rs.Close

Call SumarGrid
End Sub



Private Sub btnplandecuentas_Click()

frmContaPlanCtas.lblestadodestino.Caption = "ING_COMPRAS"
frmContaPlanCtas.Show vbModal




End Sub

Private Sub btnProveedor_Click()
    frmProveedores.Show vbModal
End Sub

Private Sub btnquitarnombre_Click()

txtBusfecha.Text = ""
txtcodprov.Text = ""
txtBusNombre.Text = ""
txtBusSuc.Text = ""
txtBusNumero.Text = ""
txtBusCUIT.Text = ""

cmbBusComp.Clear
LoadComboTipoCompmod cmbBusComp




End Sub

Private Sub BtnSalir_Click()
    If lInEdit Then
        Call Limpio
        Call EnableEdit(False)
        
    Else
        Unload Me
    End If
End Sub

Private Sub cmbBco_Click()

Me.lblcodPROV.Caption = "0"

txtnombrEPROV.Text = GetRightCode2(Me.cmbBco.Text)




End Sub

Private Sub cmbBco_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
  Me.Txtiva_1.SetFocus
  
  Me.cmbCompbte.BackColor = &HFFFFFF
  Me.cmbLetra.BackColor = &HC0FFC0
  Me.cmbLetra.SetFocus
  
  
 End If
End Sub

Private Sub cmbCodIva_Click()
Call Recalculo(txtNeto, cmbCodIva)
End Sub


Private Sub cmbcodiva2_Click()
Call Recalculo(txtneto2, cmbcodiva2)
End Sub

Private Sub cmbcodiva3_Click()
Call Recalculo(txtneto3, cmbcodiva3)
End Sub


Private Sub cmbcodiva4_Click()

Call Recalculo(txtneto4, cmbcodiva4)

End Sub

Private Sub cmbCompbte_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
  Me.cmbCompbte.BackColor = &HFFFFFF
  Me.txtNroSuc.BackColor = &HC0FFC0
  Me.txtNroSuc.SetFocus
 End If
End Sub

Private Sub cmbCondPago_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
  Me.cmbCondPago.BackColor = &HFFFFFF
  Me.txtNeto.BackColor = &HC0FFC0
  Me.txtNeto.SetFocus
  
  
 End If
End Sub

Private Sub cmbLetra_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
  
  
  Me.cmbLetra.BackColor = &HFFFFFF
  Me.cmbTipoProve.BackColor = &HC0FFC0
  
  Me.cmbTipoProve.SetFocus
  
  
 
  
 End If
End Sub



Private Sub cmbtipo_Click()
Dim lVer As Boolean
If cmbTipo.ListIndex > -1 Then
    lVer = True = (RTrim(UCase(cmbTipo.Text)) = RTrim(UCase("Gasto bancario")))
    lblBanco.Visible = lVer
    cmbBco.Visible = lVer
    If lVer = True Then
        Me.cmbCompbte.Text = "Extracto"
        Me.cmbLetra.Text = "-"
        Me.cmbTipoProve.Text = "3 - Banco"
        Me.cmbCondPago.Text = "0 - CONTADO"
        txtNroSuc.Text = "0000"
        txtNro.Text = "00000000"
            
    Else
        LoadComboTipoCompmod cmbCompbte
        LoadComboTipoproveedores cmbTipoProve
        LoadComboCondPagoProv cmbCondPago
        LoadComboLetra cmbLetra
    End If
    
    


End If
End Sub

Private Sub cmbTipo_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
  Me.cmbTipo.BackColor = &HFFFFFF
  Me.cmbCompbte.SetFocus
  Me.cmbCompbte.BackColor = &HC0FFC0
 End If
End Sub

Private Sub cmbTipoProve_Click()
If cmbTipoProve.ListIndex > -1 Then


End If

End Sub






Private Sub cmbTipoProve_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        cmbTipoProve.BackColor = &HFFFFFF
        Command2.SetFocus
        
        
    
    End If
End Sub

Private Sub cmdeliminar_Click()
Dim sql As String
If idcomprobante > 0 Then
    
    sql = "delete from Altas_de_Datos where id=" & idcomprobante
    conn.Execute (sql)
    sql = "delete from stock where idheader=" & idcomprobante
    conn.Execute (sql)
    sql = "delete from artxfact_comp where idheader=" & idcomprobante
    conn.Execute (sql)
    sql = "Delete * From BancosOperaciones WHERE IdOdepago=" & idcomprobante
    conn.Execute (sql)
    MsgBox "Comprobante eliminado exitosamente", vbInformation, "Aviso"
    
    Call Limpio
    Call EnableEdit(False)
End If
End Sub




Private Sub Command2_Click()


OPIMPRIMIR = "COMPAS"
frmBUSPROVEEDORES.Show vbModal
OPIMPRIMIR = ""


cmbCondPago.SetFocus


End Sub



Private Sub Form_Activate()
    If lFirstActivate Then
        lFirstActivate = False
    End If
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

Call tabuladoresssss

lFirstActivate = True
    
    
    
    'Set rsProvee = Db.OpenRecordset("OrdenProve", dbOpenDynaset)
    'Set rsProveeGastos = Db.OpenRecordset("OrdenProvGastos", dbOpenDynaset)
    'Set rsAltaDeDatos = Db.OpenRecordset("compras", dbOpenDynaset)
      
    'Llenado de combos.
    
    
    
    Set Rsbusqueda = New ADODB.Recordset

    
    
    LoadComboTipoCompmod cmbCompbte
    LoadComboTipoCompmod cmbBusComp
    LoadComboTipoproveedores cmbTipoProve
    LoadComboTipoCompra cmbTipo
    LoadComboCondPagoProv cmbCondPago
    LoadComboLetra cmbLetra
    
    LoadComboBancos cmbBco
    
    cmbCodIva.Text = "21%"
    cmbcodiva2.Text = "10.5%"
    cmbcodiva3.Text = "27%"
    cmbcodiva4.Text = "2.5%"
    
    cmbCodIva.Enabled = False
    cmbcodiva2.Enabled = False
    cmbcodiva3.Enabled = False
    cmbcodiva4.Enabled = False
    
    
    
    InitGrid
    InitGridBusqueda
    Tabs.Tab = 0
    nlineagrid = 1
    idcomprobante = 0
    Call EnableEdit(False)
    
    
    Call tabuladoresssss

    Call PieDeFormulario(Me)
End Sub


Private Sub Form_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)
lblflato.Caption = ""
End Sub



Private Sub Form_Unload(Cancel As Integer)
    On Error Resume Next
    conn.Close

End Sub

Private Sub stock(Id As Long)

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim sql As String
Dim i As Integer

sql = " DELETE FROM Stock WHERE Idheader = " & Id
conn.Execute (sql)

sql = "select * from stock"
rs.Open sql, conn, adOpenDynamic, adLockOptimistic

With rs
     For i = 1 To Grd.Rows - 1
        If Grd.TextMatrix(i, 3) <> "" Then
            .AddNew
            !IdHeader = Id
            !Fecha = Format((txtfecha.Text), "dd/mm/yyyy")
            !Tipo = comptipoX(cmbCompbte.Text)
            !NroCpbte = txtNro.Text
            !CodCli = Me.lblcodPROV.Caption
            !Cliente = Me.txtnombrEPROV.Text
            !CodArt = Grd.TextMatrix(i, 1)
            !CodBarras = "1"
            !Descripcion = Grd.TextMatrix(i, 3)
            !Cantidad = Grd.TextMatrix(i, 2)
            !idarticulo = Grd.TextMatrix(i, 0)
            !EOS = IIf(comptipoX(cmbCompbte.Text) = 3, "S", "E")
            !FLATO = lblflato.BorderStyle
            !Anulado = 0
            
            
            .Update
        End If
    Next i
End With

rs.Close


End Sub

Private Sub ArtXFact(Id As Long)






        ' .TextMatrix(0, 0) = ""
        '.TextMatrix(0, 1) = "Código"
        '.TextMatrix(0, 2) = "Cant"
        '.TextMatrix(0, 3) = "Detalle"
        '.TextMatrix(0, 4) = "Unitario"
        '.TextMatrix(0, 5) = "Bonif"
        '.TextMatrix(0, 6) = "Sub Total"
        '.TextMatrix(0, 7) = "IdLinea"







Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim sql As String
Dim nLinea As Integer

sql = " DELETE FROM ArtxFact_Comp  WHERE Idheader = " & Id
conn.Execute (sql)

sql = "select * from Artxfact_comp"
rs.Open sql, conn, adOpenDynamic, adLockOptimistic

With rs
    For nLinea = 1 To Grd.Rows - 1
        If Grd.TextMatrix(nLinea, 3) <> "" Then
            .AddNew
            !IdHeader = Id
            !Fecha = Format((txtfecha.Text), "dd/mm/yyyy")
            !NROSUC = txtNroSuc.Text
            !nrocompbte = txtNro.Text
            !letra = cmbLetra.Text
            !Idart = Grd.TextMatrix(nLinea, 0)
            !Codigoart = Grd.TextMatrix(nLinea, 1)
            !Descripcion = Grd.TextMatrix(nLinea, 3)
            !Cantidad = Grd.TextMatrix(nLinea, 2)
            !PU = Grd.TextMatrix(nLinea, 4)
            !bonif = Grd.TextMatrix(nLinea, 5)
            !Importe = Grd.TextMatrix(nLinea, 6)
            !Tipo = comptipoX(cmbCompbte.Text)
            !CodProv = Me.lblcodPROV.Caption
            
            
            .Update
        End If
    Next
End With
rs.Close


End Sub

Private Sub GraboComprobante()

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

'MousePointer = vbHourglass

Dim sql As String
Dim idAltaDeDatos As Long
Dim Tipo As String

idAltaDeDatos = 0

If Not ComprobanteExistente() Then
    
' =====================================================
' Grabado del comprobante de compra por SP: sp_ingreso_compras
' (alta o modificacion en altas_de_datos)
' El numero lo trae el comprobante del proveedor; el SP no renumera.
' Devuelve @IdComprobante para continuar con GastoBancario,
' stock, ArtXFact, etc.
' =====================================================
Dim cmd As New ADODB.Command

With cmd

    Set .ActiveConnection = conn

    .CommandType = adCmdStoredProc
    .CommandText = "sp_ingreso_compras"

    ' ===== El orden de los parametros DEBE ser el mismo que el del SP =====
    .Parameters.Append .CreateParameter("@Fecha", adDate, adParamInput, , CDate(Me.txtfecha.Text))
    .Parameters.Append .CreateParameter("@Imputacion", adVarChar, adParamInput, 50, Me.txtimputacion.Text)
    .Parameters.Append .CreateParameter("@NroSuc", adVarChar, adParamInput, 50, Me.txtNroSuc.Text)
    .Parameters.Append .CreateParameter("@Numero", adVarChar, adParamInput, 50, Me.txtNro.Text)
    .Parameters.Append .CreateParameter("@IdProv", adInteger, adParamInput, , XIDprov)
    .Parameters.Append .CreateParameter("@Codigo", adInteger, adParamInput, , Val(Me.lblcodPROV.Caption))
    .Parameters.Append .CreateParameter("@RazonSocial", adVarChar, adParamInput, 100, Me.txtnombrEPROV.Text)
    .Parameters.Append .CreateParameter("@Letra", adVarChar, adParamInput, 50, Me.cmbLetra.Text)
    .Parameters.Append .CreateParameter("@Cuit", adVarChar, adParamInput, 50, Me.txtCuit.Text)
    .Parameters.Append .CreateParameter("@Tipo", adSmallInt, adParamInput, , comptipoX(Me.cmbCompbte.Text))
    .Parameters.Append .CreateParameter("@Compbte", adVarChar, adParamInput, 50, Me.cmbCompbte.Text)
    .Parameters.Append .CreateParameter("@TipoProve", adVarChar, adParamInput, 50, Me.cmbTipoProve.Text)
    .Parameters.Append .CreateParameter("@GoC", adVarChar, adParamInput, 50, Me.cmbTipo.Text)
    .Parameters.Append .CreateParameter("@CondPago", adVarChar, adParamInput, 50, Me.cmbCondPago.Text)
    .Parameters.Append .CreateParameter("@Neto", adDouble, adParamInput, , Val(Me.txtNeto.Text))
    .Parameters.Append .CreateParameter("@Neto2", adDouble, adParamInput, , Val(Me.txtneto2.Text))
    .Parameters.Append .CreateParameter("@Neto3", adDouble, adParamInput, , Val(Me.txtneto3.Text))
    .Parameters.Append .CreateParameter("@Neto4", adDouble, adParamInput, , Val(Me.txtneto4.Text))
    .Parameters.Append .CreateParameter("@NoGravado", adDouble, adParamInput, , Val(Me.txtNoGrav.Text))
    .Parameters.Append .CreateParameter("@Banco", adVarChar, adParamInput, 50, Me.cmbBco.Text)
    .Parameters.Append .CreateParameter("@Exento", adDouble, adParamInput, , Val(Me.txtExento.Text))
    .Parameters.Append .CreateParameter("@RetenIva", adDouble, adParamInput, , Val(Me.txtRetIva.Text))
    .Parameters.Append .CreateParameter("@RetenIbr", adDouble, adParamInput, , Val(Me.txtRetIngBruto.Text))
    .Parameters.Append .CreateParameter("@RetGanan", adDouble, adParamInput, , Val(Me.txtganan.Text))
    .Parameters.Append .CreateParameter("@Iva21", adDouble, adParamInput, , Val(Me.Txtiva_1.Text))
    .Parameters.Append .CreateParameter("@Iva105", adDouble, adParamInput, , Val(Me.Txtiva_2.Text))
    .Parameters.Append .CreateParameter("@Iva27", adDouble, adParamInput, , Val(Me.Txtiva_3.Text))
    .Parameters.Append .CreateParameter("@Iva25", adDouble, adParamInput, , Val(Me.Txtiva_4.Text))
    .Parameters.Append .CreateParameter("@Total", adDouble, adParamInput, , CCur(Me.txttotal.Text))
    .Parameters.Append .CreateParameter("@Flato", adInteger, adParamInput, , IIf(Me.lblflato.BorderStyle = 0, 0, 1))
    .Parameters.Append .CreateParameter("@IdPcta", adInteger, adParamInput, , Val(lblidplandecta.Caption))
    .Parameters.Append .CreateParameter("@IdCentroDecosto", adInteger, adParamInput, , Val(lblidcentrocosto.Caption))
    .Parameters.Append .CreateParameter("@IdCentroOperativo", adInteger, adParamInput, , Val(LblIDImputacionoperativa.Caption))
    .Parameters.Append .CreateParameter("@DescBonif", adDouble, adParamInput, , CDbl(Me.txtDetalleBonificacion.Text))
    .Parameters.Append .CreateParameter("@ModifId", adInteger, adParamInput, , IIf(lModificacion, idcomprobante, 0))
    .Parameters.Append .CreateParameter("@IdComprobante", adInteger, adParamOutput)

    .Execute , , adExecuteNoRecords

    idAltaDeDatos = .Parameters("@IdComprobante").Value

End With
    
    
    Call GastoBancario(idAltaDeDatos)
    Call stock(idAltaDeDatos)
    Call ArtXFact(idAltaDeDatos)
    Call EnableEdit(False)
    Call Limpio
End If

End Sub

Private Function ComprobanteExistente()

Dim rsTemp As New ADODB.Recordset
Set rsTemp = New ADODB.Recordset

Dim ssql As String
Dim codigoprov As String

If lModificacion = False Then
    codigoprov = txtnombrEPROV.Text
    ComprobanteExistente = False
    ssql = "SELECT * FROM altas_de_datos WHERE Numero= '" & txtNro.Text & "'"
    ssql = ssql & " AND RazonSocial = '" & codigoprov & "' and nrosuc = '" & txtNroSuc.Text & "'    "               ' and Id <> " & rsAltaDeDatos!id
    rsTemp.Open ssql, conn, adOpenDynamic, adLockOptimistic
    If (rsTemp.BOF And rsTemp.EOF) = False Then
        MsgBox "El comprobante ya está  grabado!!!", vbOKOnly + vbExclamation, kATENCION
        ComprobanteExistente = True
    End If
    rsTemp.Close
End If


End Function



Private Sub Grd_DblClick()
    
    
    
    
    If lInEdit = True Then
    
        OPIMPRIMIR = ""
    
        With frmCANTIDADXINGRESOCOMP
            .lblDestino.Caption = "COMPCARGAMANUAL"
            Aux1 = Me.Grd.RowSel
            .Show vbModal
        End With
    

    End If

End Sub

Private Sub grdbusqueda_DblClick()
If GrdBusqueda.Rows > 1 Then
    Call Cargardatos
    Call EnableEdit(False)
    Tabs.Tab = 0
End If
End Sub

Private Sub lblflato_Click()


If lblflato.BorderStyle = 0 Then
    lblflato.BorderStyle = 1
    Me.BackColor = &H80&
    
Else
    
    Me.BackColor = &H8000000F
    
    lblflato.BorderStyle = 0
End If


End Sub

Private Sub lblflato_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)
lblflato.Caption = "*"
End Sub


Private Sub Ptos_Click()


frmABMFICHADEPRODUCTOS.Show vbModal





End Sub

Private Sub Tabs_Click(PreviousTab As Integer)
If Tabs.Tab = 1 And Grd.TextMatrix(1, 1) = "" And lInEdit = True Then
    

ElseIf Tabs.Tab = 2 Then
    btnBuscar_Click
End If

End Sub



Private Sub txtBusfecha_KeyPress(KeyAscii As Integer)
    KeyAscii = fmtFecha(txtBusfecha, KeyAscii)
End Sub










Private Sub txtBusNumero_LostFocus()

If txtBusNumero.Text <> "" Then
    txtBusNumero.Text = Format(txtBusNumero.Text, "00000000")
End If

End Sub

Private Sub txtBusSuc_LostFocus()

If txtBusSuc.Text <> "" Then
    txtBusSuc.Text = Format(txtBusSuc.Text, "0000")
End If


End Sub

Private Sub txtCODBarras_KeyPress(KeyAscii As Integer)

'30151100000000

If KeyAscii = 13 Then
    Call CargoCBarras(Me.txtCODBarras.Text)
    txtCODBarras.Text = ""
    
End If






End Sub

Private Sub txtcuit_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
  
  
  Me.txtCuit.BackColor = &HFFFFFF
  Me.cmbCondPago.BackColor = &HC0FFC0
  Me.cmbCondPago.SetFocus
 End If
End Sub




Private Sub Recalculo(neto As TextBox, Combo As ComboBox)

If Combo <> "" Then
    
    If Left(Combo, Len(Combo.Text) - 1) = 21 Then
        Txtiva_1.Text = Format(Val(neto) * (0.01 * Left(Combo, Len(Combo) - 1)), fmtNUMERO)
    End If

    If Left(Combo, Len(Combo) - 1) = 10.5 Then
        Txtiva_2.Text = Format(Val(neto) * (0.01 * Left(Combo, Len(Combo) - 1)), fmtNUMERO)
    End If

    If Left(Combo, Len(Combo) - 1) = 27 Then
        Txtiva_3.Text = Format(Val(neto) * (0.01 * Left(Combo, Len(Combo) - 1)), fmtNUMERO)
    End If
    
    
    If Left(Combo, Len(Combo) - 1) = 2.5 Then
        Txtiva_4.Text = Format(Val(neto) * (0.01 * Left(Combo, Len(Combo) - 1)), fmtNUMERO)
    End If

    AutoCalcular

End If

End Sub






Private Sub txtDetalleBonificacion_Change()


With txtDetalleBonificacion
    If IsNumeric(.Text) Then
        'Call RecalculoTotalDetalle(CDbl(.Text))
        
        
        Call SumarTotales
        
    Else
        
        MsgBox "Error de dato"
        Exit Sub
    
    End If

End With



End Sub

Private Sub txtDetalleBonificacion_GotFocus()

With txtDetalleBonificacion
    
    .SelStart = 0
    .SelLength = Len(.Text)

End With



End Sub

Private Sub txtDetalleBonificacion_KeyPress(KeyAscii As Integer)


If InStr("0123456789,+-." & Chr(8), Chr(KeyAscii)) = 0 Then KeyAscii = 0





End Sub

Private Sub txtExento_GotFocus()


txtExento.SelStart = 0
txtExento.SelLength = Len(txtExento.Text)






End Sub

Private Sub txtExento_KeyPress(KeyAscii As Integer)

If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then

ElseIf KeyAscii = 13 Then

Else
    KeyAscii = 0
End If


End Sub

Private Sub txtFecha_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    'txtfecha.Text = Format(Date, "dd/mm/yyyy")
    Me.txtimputacion.BackColor = &HC0FFC0
    txtimputacion.SetFocus
Else
    KeyAscii = fmtFecha(txtfecha, KeyAscii)
End If
End Sub

Private Sub txtfecha_LostFocus()
If IsDate(txtfecha.Text) Then
    txtimputacion.Text = Format(Month(txtfecha.Text), "00") & "/" & Format(Year(txtfecha.Text), "00")
End If
End Sub


Private Sub txtganan_GotFocus()

txtganan.SelStart = 0
txtganan.SelLength = Len(txtganan.Text)




End Sub

Private Sub txtganan_KeyPress(KeyAscii As Integer)

If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then

ElseIf KeyAscii = 13 Then

Else
    KeyAscii = 0
End If


End Sub





Private Sub txtimputacion_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
  Me.cmbTipo.SetFocus
  Me.txtimputacion.BackColor = &HFFFFFF
  Me.cmbTipo.BackColor = &HC0FFC0
 End If
End Sub

Private Sub txtimputacion_LostFocus()


If IsDate(txtimputacion.Text) = False Then
    MsgBox "Error de Dato"
    Me.txtimputacion.SetFocus
    Exit Sub
Else
    txtimputacion.Text = Format(Me.txtimputacion.Text, "MM/YYYY")
End If


End Sub

Private Sub Txtiva_1_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
  Me.Txtiva_1.BackColor = &HFFFFFF
  Me.txttotal.BackColor = &HC0FFC0
  Me.txttotal.SetFocus
 End If
End Sub


Private Sub txtNeto_GotFocus()

    txtNeto.SelStart = 0
    txtNeto.SelLength = Len(txtNeto.Text)


End Sub

Private Sub txtNeto_KeyPress(KeyAscii As Integer)
 
If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then

ElseIf KeyAscii = 13 Then

Else
    KeyAscii = 0
End If






'If InStr("0123456789" & Chr(8), Chr(KeyAscii)) = 0 Then KeyAscii = 0



'If KeyAscii = 13 Then
'    Me.Txtiva_1.SetFocus
'    Me.txtNeto.BackColor = &HFFFFFF
'    Me.Txtiva_1.BackColor = &HC0FFC0
'    Me.Txtiva_1.SetFocus
'End If


End Sub



Private Sub txtneto2_GotFocus()

    txtneto2.SelStart = 0
    txtneto2.SelLength = Len(txtneto2.Text)


End Sub

Private Sub txtneto2_KeyPress(KeyAscii As Integer)

'If KeyAscii = 13 Then
'Me.Txtiva_2.SetFocus
'Me.cmbCompbte.BackColor = &HFFFFFF
'Me.cmbLetra.BackColor = &HC0FFC0
'Me.cmbLetra.SetFocus
'End If
 
 
If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then

ElseIf KeyAscii = 13 Then

Else
    KeyAscii = 0
End If

 
 



End Sub


Private Sub txtneto3_GotFocus()

txtneto3.SelStart = 0
txtneto3.SelLength = Len(txtneto3.Text)



End Sub

Private Sub txtneto3_KeyPress(KeyAscii As Integer)

If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then

ElseIf KeyAscii = 13 Then

Else
    KeyAscii = 0
End If


End Sub


Private Sub txtneto4_Change()


If IsNumeric(Me.txtneto4.Text) Then
    Call Recalculo(txtneto4, cmbcodiva4)

Else
    MsgBox "Error de dato"
    Exit Sub

End If



End Sub

Private Sub txtneto4_GotFocus()

txtneto4.SelStart = 0
txtneto4.SelLength = Len(txtneto4.Text)


End Sub

Private Sub txtneto4_KeyPress(KeyAscii As Integer)

If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then

ElseIf KeyAscii = 13 Then

Else
    KeyAscii = 0
End If

End Sub

Private Sub txtneto4_LostFocus()

If IsNumeric(Me.txtneto4.Text) = False Then
    MsgBox "Error de dato"
    txtneto4.SetFocus
End If



End Sub

Private Sub txtNoGrav_GotFocus()


txtNoGrav.SelStart = 0
txtNoGrav.SelLength = Len(txtNoGrav.Text)





End Sub

Private Sub txtNoGrav_KeyPress(KeyAscii As Integer)

If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then

ElseIf KeyAscii = 13 Then

Else
    KeyAscii = 0
End If


End Sub

Private Sub txtNro_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
  
  Me.txtNro.BackColor = &HFFFFFF
  Me.cmbLetra.BackColor = &HC0FFC0
  Me.cmbLetra.SetFocus
 End If
End Sub

Private Sub txtNro_LostFocus()
    If txtNro.Text <> "" Then
        txtNro.Text = Format(txtNro.Text, "00000000")
    End If
End Sub


Private Sub txtNroSuc_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
  
  Me.txtNroSuc.BackColor = &HFFFFFF
  Me.txtNro.BackColor = &HC0FFC0
  Me.txtNro.SetFocus
 End If
End Sub


Private Sub txtRetIngBruto_GotFocus()

txtRetIngBruto.SelStart = 0
txtRetIngBruto.SelLength = Len(txtRetIngBruto.Text)


End Sub

Private Sub txtRetIngBruto_KeyPress(KeyAscii As Integer)

If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then

ElseIf KeyAscii = 13 Then

Else
    KeyAscii = 0
End If


End Sub



Private Sub AutoCalcular()
    Dim saldo As Currency

    saldo = 0

    If txtNeto.Text <> "" Then
        saldo = saldo + Val(Str(txtNeto.Text))
    End If
    If txtneto2.Text <> "" Then
        saldo = saldo + Val(Str(txtneto2.Text))
    End If
    
    If txtneto3.Text <> "" Then
        saldo = saldo + Val(Str(txtneto3.Text))
    End If
    
    If txtneto4.Text <> "" Then
        saldo = saldo + Val(Str(txtneto4.Text))
    End If
    
    
    
    If txtNoGrav.Text <> "" Then
        saldo = saldo + Val(Str(txtNoGrav.Text))
    End If
    If txtExento.Text <> "" Then
        saldo = saldo + Val(Str(txtExento.Text))
    End If
    If txtRetIva.Text <> "" Then
        saldo = saldo + Val(Str(txtRetIva.Text))
    End If
    If txtRetIngBruto.Text <> "" Then
        saldo = saldo + Val(Str(txtRetIngBruto.Text))
    End If
     If Me.txtganan.Text <> "" Then
        saldo = saldo + Val(Str(Me.txtganan.Text))
    End If
    If Me.Txtiva_1.Text <> "" Then
        saldo = saldo + Val(Str(Me.Txtiva_1.Text))
    End If
    If Me.Txtiva_2.Text <> "" Then
        saldo = saldo + Val(Str(Me.Txtiva_2.Text))
    End If
    
    If Me.Txtiva_3.Text <> "" Then
        saldo = saldo + Val(Str(Me.Txtiva_3.Text))
    End If
    
    If Me.Txtiva_4.Text <> "" Then
        saldo = saldo + Val(Str(Me.Txtiva_4.Text))
    End If
    
    
    
    Me.txttotal.Text = Format(saldo, fmtNUMERO)
End Sub

Private Sub txtNroSuc_LostFocus()
    If txtNroSuc.Text <> "" Then
        txtNroSuc.Text = Format(txtNroSuc.Text, "0000")
    End If
End Sub

Private Sub InitGrid()
Dim nDesp As Long

    With Grd
        .Clear
        .Cols = 8
        .Rows = GRIDLINEAS + 1
        
        
        .TextMatrix(0, 0) = ""
        .TextMatrix(0, 1) = "Código"
        .TextMatrix(0, 2) = "Cant"
        .TextMatrix(0, 3) = "Detalle"
        .TextMatrix(0, 4) = "Unitario"
        .TextMatrix(0, 5) = "Bonif"
        .TextMatrix(0, 6) = "Sub Total"
        .TextMatrix(0, 7) = "IdLinea"
        
        
        
        
        .ColWidth(0) = 100
        .ColWidth(1) = 1600
        .ColWidth(2) = 500
        .ColWidth(3) = 4300
        .ColWidth(4) = 1000
        .ColWidth(5) = 1000
        .ColWidth(6) = 1000
        .ColWidth(7) = 1
        
        'For nDesp = 1 To .Rows - 1
        '    .TextMatrix(nDesp, 0) = nDesp
        'Next
         
        .ColAlignment(1) = 1
        .ColAlignment(3) = 1
         
         
    End With
End Sub

Private Sub InitGridBusqueda()
Dim nDesp As Long

    With GrdBusqueda
        .Clear
        .Cols = 8
        .Rows = 1
        
        .TextMatrix(0, 0) = "#"
        .TextMatrix(0, 1) = "Fecha"
        .TextMatrix(0, 2) = "Comprobante"
        .TextMatrix(0, 3) = "Nº Compbte"
        .TextMatrix(0, 4) = "Proveedor"
        .TextMatrix(0, 5) = "CUIT"
        .TextMatrix(0, 6) = "Total"
        .TextMatrix(0, 7) = ""
        
        .ColWidth(0) = 500
        .ColWidth(1) = 1000
        .ColWidth(2) = 1300
        .ColWidth(3) = 1300
        .ColWidth(4) = 3300
        .ColWidth(5) = 1400
        .ColWidth(6) = 1300
        .ColWidth(7) = 1
       
    End With
End Sub






Private Sub Cargardatos()


Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset


Dim ssql As String

ssql = "select * from altas_de_datos where id=" & GrdBusqueda.TextMatrix(GrdBusqueda.Row, 0)
rs.Open ssql, conn, adLockOptimistic

If (rs.BOF And rs.EOF) = False Then
    With Me
        'FICHA DATOS GENERALES
        
        .txtfecha.Text = rs!Fecha
        idcomprobante = GrdBusqueda.TextMatrix(GrdBusqueda.Row, 0)
        .txtimputacion.Text = IIf(IsNull(rs!imputacion), "", rs!imputacion)
        
        If Not IsNull(rs!GoC) Then
        
        .cmbTipo = rs!GoC
        
        End If
        
        .cmbCompbte = rs!Compbte
        .txtNroSuc.Text = IIf(IsNull(rs!NROSUC), "", rs!NROSUC)
        .txtNro.Text = rs!NUMERO
        
        If Not Len(Trim$(rs!letra)) = 0 Then
            .cmbLetra = IIf(IsNull(rs!letra), "", rs!letra)
        End If
        
        .cmbTipoProve = rs!tipoprove
        
        XIDprov = rs!IDprov
        lblcodPROV.Caption = rs!Codigo
        txtnombrEPROV.Text = rs!RazonSocial
        
        
        
        '.cmbRazSoc = rs!RazonSocial & " - " & rs!CODIGO
        
        .txtCuit.Text = IIf(IsNull(rs!CUIT), "", rs!CUIT)
        
        If Not Len(Trim$(rs!CondPago)) = 0 Then
            .cmbCondPago = IIf(IsNull(rs!CondPago), "", rs!CondPago)
        End If
        '.cmbProvin = IIf(IsNull(rs!PROVINCIA), "", rs!PROVINCIA)
        
        
        If Not Len(Trim$(rs!Banco)) = 0 Then
            .cmbBco.Text = rs!Banco
        End If
        
        .txtNeto.Text = IIf(rs!neto = "", 0, rs!neto)
        .txtneto2.Text = IIf(rs!neto2 = "", 0, rs!neto2)
        .txtneto3.Text = IIf(rs!neto3 = "", 0, rs!neto3)
        
        .txtneto4.Text = IIf(rs!NETO4 = "", 0, rs!NETO4)
        
        .Txtiva_1.Text = rs("Iva21")
        .Txtiva_2.Text = rs("iva105")
        .Txtiva_3.Text = rs("iva27")
        .Txtiva_4.Text = rs("iva25") ' iVA 2.5
        .txttotal.Text = rs("total")
        .txtNoGrav.Text = rs!NOGRAVADO
        .txtExento.Text = rs!EXENTO
        .txtRetIva.Text = rs!reteniva
        .txtganan.Text = rs!RETGANAN
        .txtRetIngBruto.Text = rs!retenibr
        
        
        
        
        
        
        txtDetalleBonificacion.Text = rs!Descuento
        
        lblidplandecta.Caption = rs!Idpcta
        lbldescplandecuenta.Caption = cargaPcta(lblidplandecta.Caption)
        lblidcentrocosto.Caption = rs!IdCentrodeCosto
        lbldesccentrodecosto.Caption = cargacentrodecosto(lblidcentrocosto.Caption)
        LblIDImputacionoperativa.Caption = rs!IdCentroOperativo
        lbldescimputacionoperativa.Caption = cargacentroOperativo(LblIDImputacionoperativa.Caption)
        
        
        
        
        
        
        
        
        'If rs!eliminado = True Then
        '    lblDeleted.Visible = True
        'Else
        '    lblDeleted.Visible = False
        'End If
      
      End With
End If
        
        
'Set rs = Nothing
ssql = ""

rs.Close

Call CargarGridArt



End Sub

Private Sub SumarGrid()
    
    Dim nDesp As Long
    Dim nImporte As Currency
    
    nImporte = 0
    
    For nDesp = 1 To Grd.Rows - 1
        
        If IsNumeric(Grd.TextMatrix(nDesp, 6)) Then
            nImporte = nImporte + CDbl(Grd.TextMatrix(nDesp, 6))
        End If
    
    Next
    
    lblTotalDetalles.Caption = nImporte

    
    If IsNumeric(Me.txtDetalleBonificacion.Text) Then
        lblTotalDetalles.Caption = CDbl(lblTotalDetalles.Caption) - (CDbl(lblTotalDetalles.Caption) * (CDbl(Me.txtDetalleBonificacion.Text) / 100))
    End If
    
    
    lblTotalDetalles.Caption = Format(lblTotalDetalles.Caption, fmtIMPORTE2)


End Sub

Private Function GetTipo(nTipo)
Dim nDesp As Long

    With cmbTipoProve
        GetTipo = ""
        For nDesp = 0 To .ListCount - 1
            If Val(Left(.List(nDesp), 1)) = nTipo Then
                GetTipo = .List(nDesp)
                Exit For
            End If
        Next
    End With
    
End Function

Private Function GetTipoComprobante(nTipo)
Dim nDesp As Long

    With cmbCompbte
        GetTipoComprobante = ""
        For nDesp = 0 To .ListCount - 1
            If Val(Left(.List(nDesp), 1)) = nTipo Then
                GetTipoComprobante = .List(nDesp)
                Exit For
            End If
        Next
    End With
    
End Function


Private Function GetCodIVA(Tipo)
Dim nDesp As Long

    GetCodIVA = ""
    With cmbCodIva
        For nDesp = 0 To .ListCount - 1
            If GetLeftCode(.List(nDesp)) = Tipo Then
                GetCodIVA = .List(nDesp)
                Exit For
            End If
        Next
    End With
    
End Function

Private Sub txtRetIva_GotFocus()

txtRetIva.SelStart = 0
txtRetIva.SelLength = Len(txtRetIva.Text)



End Sub

Private Sub txtRetIva_KeyPress(KeyAscii As Integer)

If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then

ElseIf KeyAscii = 13 Then

Else
    KeyAscii = 0
End If


End Sub

Private Sub txttotal_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
   Me.txttotal.BackColor = &HFFFFFF
   Me.btnGuardar.BackColor = &HC0FFC0
   Me.btnGuardar.SetFocus
  End If
   
End Sub







Private Sub EnableEdit(lEdit As Boolean)
    lInEdit = lEdit
    
    txtfecha.Enabled = lEdit
    txtimputacion.Enabled = lEdit
    txtNroSuc.Enabled = lEdit
    txtNro.Enabled = lEdit
    txtCuit.Enabled = lEdit
    txtNeto.Enabled = lEdit
    txtneto2.Enabled = lEdit
    txtneto3.Enabled = lEdit
    txtneto4.Enabled = lEdit
    
    
    
    txtNoGrav.Enabled = lEdit
    txtExento.Enabled = lEdit
    txtRetIva.Enabled = lEdit
    txtRetIngBruto.Enabled = lEdit
    txtganan.Enabled = lEdit
    Txtiva_1.Enabled = lEdit
    Txtiva_2.Enabled = lEdit
    Txtiva_3.Enabled = lEdit
    
    Txtiva_4.Enabled = lEdit
    
    Me.lblcodPROV.Enabled = lEdit
    Me.txtnombrEPROV.Enabled = lEdit
    
    Txtiva_1.Enabled = lEdit
    Txtiva_2.Enabled = lEdit
    Txtiva_3.Enabled = lEdit
    Txtiva_4.Enabled = lEdit
    
    btnborraritem.Enabled = lEdit
    btnaddmp.Enabled = lEdit
    btnaddim.Enabled = lEdit
    btnaddprd.Enabled = lEdit
    btnborrartodos.Enabled = lEdit
   
    cmbTipo.Enabled = lEdit
    cmbCompbte.Enabled = lEdit
    cmbLetra.Enabled = lEdit
    cmbTipoProve.Enabled = lEdit
    
    cmbCondPago.Enabled = lEdit
    'cmbProvin.Enabled = lEdit
    cmbBco.Enabled = lEdit
    
    
    
    lblDeleted.Enabled = lEdit
    
    'Grd.Enabled = lEdit
    
    btnNewComp.Enabled = Not lEdit
    btnSalir.Caption = IIf(lEdit, "Cancelar", "Salir")
    btnGuardar.Enabled = lEdit
    
    
    btnplandecuentas.Enabled = lEdit
    btncentrodecosto.Enabled = lEdit
    btnImpOInterna.Enabled = lEdit
    
    
    
    
    
    
    
    
    
    Tabs.TabVisible(2) = Not lEdit
    
    If idcomprobante > 0 Then
        btnEditComp.Enabled = Not lEdit
        btnDelComp.Enabled = Not lEdit
        cmdeliminar.Enabled = Not lEdit
    Else
        
        btnEditComp.Enabled = False
        btnDelComp.Enabled = False
        cmdeliminar.Enabled = False
    End If

    If lEdit Then
        txtfecha.SetFocus
    Else
    
    End If
End Sub

Private Sub Limpio()
    txtfecha.Text = Format(Date, "dd/mm/yyyy")
    txtimputacion.Text = ""
    txtNroSuc = ""
    txtNro = ""
    txtCuit = ""
    
    
    
     
    
    txtNeto = "0.00"
    txtneto2 = "0.00"
    txtneto3 = "0.00"
    txtneto4 = "0.00"
    
    txtNoGrav = "0.00"
    txtExento = "0.00"
    txtRetIva = "0.00"
    txtRetIngBruto = "0.00"
    txtganan.Text = "0.00"
    
    Txtiva_1.Text = "0.00"
    Txtiva_2.Text = "0.00"
    Txtiva_3.Text = "0.00"
    Txtiva_4.Text = "0.00"
    txttotal.Text = "0.00"
  
    
    
    lblidplandecta.Caption = 0
    lblidcentrocosto.Caption = 0
    LblIDImputacionoperativa.Caption = 0
    
    lbldescplandecuenta.Caption = ""
    lbldesccentrodecosto.Caption = ""
    lbldescimputacionoperativa.Caption = ""
    
    
    lblDeleted.Visible = False
    lblTotalDetalles.Caption = "0.00"
    idcomprobante = 0
    XIDprov = 0
    
    
    
    
    Me.txtfecha.Text = ""
    
    
    
    LoadComboTipoCompmod cmbCompbte
    
    LoadComboTipoproveedores cmbTipoProve
    LoadComboTipoCompra cmbTipo
    
    LoadComboCondPagoProv cmbCondPago
    LoadComboLetra cmbLetra
    LoadComboBancos cmbBco
    
    
    lblBanco.Visible = False
    cmbBco.Visible = False
    
    
    'cmbTipo.Clear
    'cmbCompbte.Clear
    'cmbLetra.Clear
    'cmbTipoProve.Clear
    'cmbCondPago.Clear
    'cmbBco.Clear
    
    
    lblcodPROV.Caption = ""
    txtnombrEPROV.Text = ""
    
    
    
    txtDetalleBonificacion.Text = "0.00"
    
    lblTotalDetalles.Caption = "0.00"
    
    
    
    txtCODBarras.Text = ""
    
    
    
    
    
    
    
    
    Call ClearGrid(Grd)
    
    
    


End Sub













Public Sub LoadComboCondPagoProv(Cmb As ComboBox)


'Dim rs As New ADODB.Recordset
'Set rs = New ADODB.Recordset
'sql = "SELECT Vendedor.Codigo, Vendedor.Nombre From Vendedor WHERE  Vendedor.Codigo = " & nro
'rs.Open sql, Conn, adLockOptimistic

Dim sql As String

Dim sRs As New ADODB.Recordset
Set sRs = New ADODB.Recordset

sql = " SELECT * FROM CondPagoProv ORDER BY  Codigo ,  Descripcion "

sRs.Open sql, conn, adLockOptimistic

'Do While Not rs.EOF

Cmb.Clear

If (sRs.BOF And sRs.EOF) = False Then
    
    sRs.MoveFirst
    Do While Not sRs.EOF
        Cmb.AddItem sRs.Fields!Codigo & " - " & sRs.Fields!Descripcion
        sRs.MoveNext
    Loop

End If

sRs.Close



End Sub





Private Sub LoadComboBancos(Cmb As ComboBox)
    
Dim sql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset
 
sql = "SELECT Codigo, Descripcion FROM Bancos ORDER BY Codigo "
rs.Open sql, conn, adLockOptimistic

With rs
    Cmb.Clear
    If (.BOF And .EOF) = False Then
        .MoveFirst
        Do While Not .EOF
            Cmb.AddItem !Codigo & " - " & !Descripcion
            .MoveNext
        Loop
    End If
End With
rs.Close

End Sub








Public Function CARGOPROVEEDOR(nrocliente As Long)
    Dim sql As String
    Dim rs As New ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    sql = " SELECT  * From Proveedores WHERE  Id = " & nrocliente
    
    rs.Open sql, conn, adLockOptimistic
    
    If (rs.BOF And rs.EOF) = False Then
        If Not IsNull(rs.Fields("RazonSoc").Value) Then
            
            Me.lblcodPROV.Caption = rs.Fields("Codigo").Value
            Me.txtnombrEPROV.Text = rs.Fields("RazonSoc").Value
            XIDprov = rs.Fields("Id").Value
            
            If IsNull(rs.Fields("CUIT").Value) = False Then
                txtCuit.Text = rs.Fields("CUIT").Value
            End If
        
        End If
    End If
    rs.Close


End Function



Public Function Nrofilalibre() As Integer
Dim i As Integer
    For i = 1 To Me.Grd.Rows - 1
        If Len(Trim$(Grd.TextMatrix(i, 1))) = 0 Then
            Nrofilalibre = i
            Exit For
        End If
    Next i
End Function





Public Sub SumarTotales()

Dim nDesp As Long
Dim nMax As Long
Dim curTot As Double

Dim xbonf As Double

MousePointer = vbHourglass
nMax = Grd.Rows - 1






        ' .TextMatrix(0, 0) = ""
        '.TextMatrix(0, 1) = "Código"
        '.TextMatrix(0, 2) = "Cant"
        '.TextMatrix(0, 3) = "Detalle"
        '.TextMatrix(0, 4) = "Unitario"
        '.TextMatrix(0, 5) = "Bonif"
        '.TextMatrix(0, 6) = "Sub Total"
        '.TextMatrix(0, 7) = "IdLinea"




For nDesp = 1 To nMax
    If Len(Trim$(Grd.TextMatrix(nDesp, 6))) > 0 Then
        curTot = curTot + CDbl(Grd.TextMatrix(nDesp, 6))
    End If
Next nDesp


If IsNumeric(Me.txtDetalleBonificacion.Text) Then
    xbonf = CDbl(Me.txtDetalleBonificacion.Text) / 100
    curTot = curTot - (curTot * xbonf)
End If



Me.lblTotalDetalles.Caption = curTot
Me.lblTotalDetalles.Caption = Format(lblTotalDetalles.Caption, fmtIMPORTE2)


MousePointer = vbNormal

End Sub








Private Function FechaToMMDDAAAA(Fecha) As String
    FechaToMMDDAAAA = "#" & Format(Month(Fecha), "00") & "/" & Format(Day(Fecha), "00") & "/" & Format(Year(Fecha), "0000") & "#"
End Function



Private Function FechaToAAAAmmdd(Fecha) As String
    FechaToAAAAmmdd = "'" & Format(Year(Fecha), "0000") & Format(Month(Fecha), "00") & Format(Day(Fecha), "00") & "'"
End Function








Private Sub LoadComboTipoCompmod(Cmb As ComboBox)
    With Cmb
        .Clear
        .AddItem "Factura"
        .AddItem "N.Débito"
        .AddItem "N.Crédito"
        .AddItem "Ticket"
        .AddItem "Lote Ticket"
        .AddItem "Extracto"
        .AddItem "Recibo"
    End With
End Sub




Private Function comptipoX(xtipo As String) As Integer
    Select Case xtipo
        Case "Factura"
            comptipoX = 1
        
        Case "N.Débito"
            comptipoX = 2
        
        Case "N.Crédito"
            comptipoX = 3
        
        Case "Ticket"
            comptipoX = 4
        
        Case "Lote Ticket"
            comptipoX = 5
    End Select

End Function



Public Function PROVEOPPARABUSQ(nrocliente As Long)
    
    Dim sql As String
    Dim rs As New ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    
    sql = " SELECT Proveedores.Id, Proveedores.Codigo, Proveedores.RazonSoc " & _
          " From Proveedores WHERE  Proveedores.Id = " & nrocliente
    
    rs.Open sql, conn, adLockOptimistic
    
    If (rs.BOF And rs.EOF) = False Then
        If Not IsNull(rs.Fields("RazonSoc").Value) Then
            Me.txtcodprov.Text = rs!Codigo
            txtBusNombre.Text = rs!RazonSoc
        End If
    End If
    rs.Close

End Function





Private Sub txtNeto_Change()

If IsNumeric(Me.txtNeto.Text) Then
    Call Recalculo(txtNeto, cmbCodIva)
Else
    MsgBox "Error de dato"
    Exit Sub
End If

End Sub



Private Sub txtNeto_LostFocus()


If IsNumeric(Me.txtNeto.Text) = False Then
    MsgBox "Error de dato"
    txtNeto.SetFocus
    
End If

End Sub




Private Sub txtneto2_Change()


If IsNumeric(Me.txtneto2.Text) Then
    Call Recalculo(txtneto2, cmbcodiva2)
Else
    MsgBox "Error de dato"
    Exit Sub
End If




End Sub



Private Sub txtneto2_LostFocus()



If IsNumeric(Me.txtneto2.Text) = False Then
    MsgBox "Error de dato"
    txtneto2.SetFocus
    
End If


End Sub









Private Sub txtneto3_Change()


If IsNumeric(Me.txtneto3.Text) Then
    Call Recalculo(txtneto3, cmbcodiva3)

Else
    MsgBox "Error de dato"
    Exit Sub

End If



End Sub


Private Sub txtneto3_LostFocus()

If IsNumeric(Me.txtneto3.Text) = False Then
    MsgBox "Error de dato"
    txtneto3.SetFocus
End If


End Sub



Private Sub txtRetIva_Change()

If IsNumeric(txtRetIva.Text) Then
    Call AutoCalcular
Else
    MsgBox "Error de dato"
    Exit Sub
End If

    
    
End Sub



Private Sub txtRetIva_LostFocus()

If IsNumeric(Me.txtRetIva.Text) = False Then
    MsgBox "Error de dato"
    txtRetIva.SetFocus
    
End If



End Sub





Private Sub txtRetIngBruto_Change()

    If IsNumeric(Me.txtRetIngBruto.Text) Then
        Call AutoCalcular
    Else
        MsgBox "Error de dato"
        Exit Sub
    End If


End Sub




Private Sub txtRetIngBruto_LostFocus()



If IsNumeric(Me.txtRetIngBruto.Text) = False Then
    MsgBox "Error de dato"
    txtRetIngBruto.SetFocus
End If



End Sub







Private Sub txtganan_Change()

'Me.txtganan.Text = ""
'AutoCalcular

If IsNumeric(Me.txtganan.Text) Then
    Call AutoCalcular
Else
    MsgBox "Error de dato"
    Exit Sub
End If



End Sub



Private Sub txtganan_LostFocus()


If IsNumeric(Me.txtganan.Text) = False Then
    MsgBox "Error de dato"
    txtganan.SetFocus
End If


End Sub




Private Sub txtNoGrav_Change()

'    Me.txttotal.Text = ""
'    AutoCalcular
    
    
If IsNumeric(Me.txtNoGrav.Text) Then
    Call AutoCalcular
Else
    MsgBox "Error de dato"
    Exit Sub
End If

    
    
End Sub





Private Sub txtNoGrav_LostFocus()

If IsNumeric(Me.txtNoGrav.Text) = False Then
    MsgBox "Error de dato"
    txtNoGrav.SetFocus
End If


End Sub





Private Sub txtExento_Change()



If IsNumeric(Me.txtExento.Text) Then
    Call AutoCalcular
Else
    MsgBox "Error de dato"
    Exit Sub
End If


End Sub





Private Sub txtExento_LostFocus()


If IsNumeric(Me.txtExento.Text) = False Then
    MsgBox "Error de dato"
    txtExento.SetFocus
End If



End Sub















Private Function cargaPcta(n As Long) As String

Dim rs As New ADODB.Recordset

rs.Open " SELECT CONT_Plan_Ctas.id, CONT_Plan_Ctas.CodCta, CONT_Plan_Ctas.Descripcion, CONT_Plan_Ctas.Rub_Cta, CONT_Plan_Ctas.Tipo, CONT_Plan_Ctas.Monetario " & _
        " From CONT_Plan_Ctas WHERE  CONT_Plan_Ctas.id  =" & n, conn, adLockOptimistic

If (rs.BOF And rs.EOF) = False Then
    cargaPcta = rs.Fields!CodCta & " - " & rs.Fields!Descripcion
End If

rs.Close

End Function









Private Function cargacentrodecosto(n As Long) As String

Dim rs As New ADODB.Recordset


rs.Open " SELECT centrodecosto.Id, centrodecosto.Descripcion " & _
        " From centrodecosto WHERE   centrodecosto.Id  =" & n, conn, adLockOptimistic

If (rs.BOF And rs.EOF) = False Then
    cargacentrodecosto = rs.Fields!Descripcion
End If

rs.Close

End Function



Private Function cargacentroOperativo(n As Long) As String

Dim rs As New ADODB.Recordset

rs.Open " SELECT centrooperativo.Id, centrooperativo.Descripcion " & _
        "From centrooperativo WHERE  centrooperativo.Id =" & n, conn, adLockOptimistic

If (rs.BOF And rs.EOF) = False Then
    cargacentroOperativo = rs.Fields!Descripcion
End If

rs.Close

End Function




Private Function yacargado() As Boolean
    
   yacargado = False
   
   Dim sql As String
   Dim rs As New ADODB.Recordset
   Set rs = New ADODB.Recordset
    
    sql = " SELECT Idprov, NROSUC, NUMERO, TIPO " & _
          " From altas_de_datos " & _
          " WHERE Idprov = " & XIDprov & " AND NROSUC = '" & Me.txtNroSuc.Text & "' AND  NUMERO = '" & txtNro.Text & "' AND  TIPO = 1  "
    
    
    
    
    
    rs.Open sql, conn, adLockOptimistic
    If (rs.BOF And rs.EOF) = False Then
        yacargado = True
    End If
    rs.Close
    
    


End Function







Private Sub tabuladoresssss()
    
    txtfecha.TabIndex = 1
    txtimputacion.TabIndex = 2
    cmbTipo.TabIndex = 3
    cmbCompbte.TabIndex = 4
    txtNroSuc.TabIndex = 5
    txtNro.TabIndex = 6
    cmbLetra.TabIndex = 7
    cmbTipoProve.TabIndex = 8
    Command2.TabIndex = 9
    txtCuit.TabIndex = 10
    cmbCondPago.TabIndex = 11
    cmbBco.TabIndex = 12
    txtNeto.TabIndex = 13
    txtneto2.TabIndex = 14
    txtneto3.TabIndex = 15
    txtneto4.TabIndex = 16
    btnplandecuentas.TabIndex = 17
    btncentrodecosto.TabIndex = 18
    btnImpOInterna.TabIndex = 19
    txtRetIva.TabIndex = 20
    txtRetIngBruto.TabIndex = 21
    txtganan.TabIndex = 22
    txtNoGrav.TabIndex = 23
    txtExento.TabIndex = 24
    btnGuardar.TabIndex = 25

End Sub















Private Sub RecalculoTotalDetalle(B As Double)

   
B = B / 100
   
   
lblTotalDetalles.Caption = CDbl(lblTotalDetalles.Caption) - (CDbl(lblTotalDetalles.Caption) * B)






End Sub




















Private Function CargoCBarras(Barra As String)
    
    Dim sql As String
    Dim rs As New ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    sql = "  SELECT * From Productos WHERE (((Productos.CBarras)= '" & Barra & "'))"
    
    rs.Open sql, conn, adLockOptimistic
    If (rs.BOF And rs.EOF) = False Then
        With frmCANTIDADXINGRESOCOMP
            .lblDestino.Caption = "COMPAS"
            Call .mostrardatosproducto(rs.Fields!Id)
            .Show vbModal
        End With
    
    
    Else
        MsgBox "codigo no ingresado", vbInformation, "Atencion"
        
        
        
        
    End If
    
    
    rs.Close
    
    


End Function
























