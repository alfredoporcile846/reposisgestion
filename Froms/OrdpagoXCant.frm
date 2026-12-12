VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmordpago 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Ordenes de Pago"
   ClientHeight    =   9105
   ClientLeft      =   3930
   ClientTop       =   2370
   ClientWidth     =   11400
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
   Icon            =   "OrdpagoXCant.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   9105
   ScaleWidth      =   11400
   Visible         =   0   'False
   Begin VB.CommandButton cmdreimprimo 
      Caption         =   "Reeimprimir"
      Height          =   435
      Left            =   7920
      TabIndex        =   55
      Top             =   8520
      Width           =   1575
   End
   Begin VB.CommandButton cmdsalir 
      Cancel          =   -1  'True
      Caption         =   "Salir"
      Height          =   435
      Left            =   9600
      TabIndex        =   53
      Top             =   8520
      Width           =   1575
   End
   Begin VB.CommandButton cmdnuevo 
      Caption         =   "Nuevo"
      Height          =   435
      Left            =   4560
      TabIndex        =   0
      Top             =   8520
      Width           =   1575
   End
   Begin VB.CommandButton cmdeliminar 
      Caption         =   "Eliminar OP"
      Height          =   435
      Left            =   6240
      TabIndex        =   52
      Top             =   8520
      Width           =   1575
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   8175
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   11055
      _ExtentX        =   19500
      _ExtentY        =   14420
      _Version        =   393216
      Style           =   1
      Tab             =   1
      TabHeight       =   520
      TabCaption(0)   =   "Orden de Pago"
      TabPicture(0)   =   "OrdpagoXCant.frx":0442
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "BtnModifNetos"
      Tab(0).Control(1)=   "txtImpuestoOnogravados"
      Tab(0).Control(2)=   "cmbiva"
      Tab(0).Control(3)=   "btncompensaciones"
      Tab(0).Control(4)=   "txtnrofacturaadelanto"
      Tab(0).Control(5)=   "txtnrosucadelanto"
      Tab(0).Control(6)=   "txtnetoadelanto"
      Tab(0).Control(7)=   "txttotalapagarop"
      Tab(0).Control(8)=   "BtnSiguiente"
      Tab(0).Control(9)=   "BtnConsCheqcartera"
      Tab(0).Control(10)=   "txtimporteapagar"
      Tab(0).Control(11)=   "btnaplicar"
      Tab(0).Control(12)=   "Command2"
      Tab(0).Control(13)=   "cmdborraritem"
      Tab(0).Control(14)=   "Frame1"
      Tab(0).Control(15)=   "Frame2"
      Tab(0).Control(16)=   "gridrecibo"
      Tab(0).Control(17)=   "Listcompbte"
      Tab(0).Control(18)=   "lblsumanetosIIBB"
      Tab(0).Control(19)=   "Label26"
      Tab(0).Control(20)=   "Label25"
      Tab(0).Control(21)=   "Label24"
      Tab(0).Control(22)=   "Label23"
      Tab(0).Control(23)=   "Label17"
      Tab(0).Control(24)=   "Label3"
      Tab(0).Control(25)=   "EtiTotal"
      Tab(0).ControlCount=   26
      TabCaption(1)   =   "Detalle"
      TabPicture(1)   =   "OrdpagoXCant.frx":045E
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
      Tab(1).Control(11)=   "Label22"
      Tab(1).Control(11).Enabled=   0   'False
      Tab(1).Control(12)=   "lblbanco"
      Tab(1).Control(12).Enabled=   0   'False
      Tab(1).Control(13)=   "idctabanco"
      Tab(1).Control(13).Enabled=   0   'False
      Tab(1).Control(14)=   "idbanco"
      Tab(1).Control(14).Enabled=   0   'False
      Tab(1).Control(15)=   "lblnombbanco"
      Tab(1).Control(15).Enabled=   0   'False
      Tab(1).Control(16)=   "lblpagodemas"
      Tab(1).Control(16).Enabled=   0   'False
      Tab(1).Control(17)=   "Label33"
      Tab(1).Control(17).Enabled=   0   'False
      Tab(1).Control(18)=   "GridCheques"
      Tab(1).Control(18).Enabled=   0   'False
      Tab(1).Control(19)=   "cmdborrarcheque"
      Tab(1).Control(19).Enabled=   0   'False
      Tab(1).Control(20)=   "cmdcargarcheque"
      Tab(1).Control(20).Enabled=   0   'False
      Tab(1).Control(21)=   "Frame3"
      Tab(1).Control(21).Enabled=   0   'False
      Tab(1).Control(22)=   "Frame7"
      Tab(1).Control(22).Enabled=   0   'False
      Tab(1).Control(23)=   "btnguardar"
      Tab(1).Control(23).Enabled=   0   'False
      Tab(1).Control(24)=   "BtnBanco"
      Tab(1).Control(24).Enabled=   0   'False
      Tab(1).Control(25)=   "btnpagodemas"
      Tab(1).Control(25).Enabled=   0   'False
      Tab(1).ControlCount=   26
      TabCaption(2)   =   "Búsqueda de Ordenes de Pago"
      TabPicture(2)   =   "OrdpagoXCant.frx":047A
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "Frame5"
      Tab(2).Control(1)=   "btnBuscar"
      Tab(2).Control(2)=   "Frame4"
      Tab(2).Control(3)=   "lblresultados"
      Tab(2).ControlCount=   4
      Begin VB.CommandButton BtnModifNetos 
         Caption         =   "Modif de Neto"
         Height          =   495
         Left            =   -74880
         Picture         =   "OrdpagoXCant.frx":0496
         Style           =   1  'Graphical
         TabIndex        =   110
         Top             =   6840
         Width           =   1935
      End
      Begin VB.CommandButton btnpagodemas 
         Caption         =   "Pago a cta. "
         Height          =   375
         Left            =   4200
         TabIndex        =   106
         ToolTipText     =   "Pago a cuenta de próxima factura........."
         Top             =   4320
         Visible         =   0   'False
         Width           =   1575
      End
      Begin VB.TextBox txtImpuestoOnogravados 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   -69600
         TabIndex        =   105
         Text            =   "0.00"
         Top             =   3000
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.ComboBox cmbiva 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         ItemData        =   "OrdpagoXCant.frx":0A20
         Left            =   -70800
         List            =   "OrdpagoXCant.frx":0A22
         Style           =   2  'Dropdown List
         TabIndex        =   103
         Top             =   3000
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.CommandButton btncompensaciones 
         Caption         =   "Compensaciones"
         Height          =   495
         Left            =   -72960
         Picture         =   "OrdpagoXCant.frx":0A24
         Style           =   1  'Graphical
         TabIndex        =   102
         Top             =   6360
         Width           =   1935
      End
      Begin VB.TextBox txtnrofacturaadelanto 
         Height          =   360
         Left            =   -74160
         TabIndex        =   100
         Top             =   2400
         Visible         =   0   'False
         Width           =   2415
      End
      Begin VB.TextBox txtnrosucadelanto 
         Alignment       =   1  'Right Justify
         Height          =   360
         Left            =   -74880
         TabIndex        =   99
         Text            =   "0000"
         Top             =   2400
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.TextBox txtnetoadelanto 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   -72840
         TabIndex        =   97
         Text            =   "0.00"
         Top             =   3000
         Visible         =   0   'False
         Width           =   1935
      End
      Begin VB.TextBox txttotalapagarop 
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
         Height          =   480
         Left            =   -67200
         Locked          =   -1  'True
         TabIndex        =   95
         Text            =   "0.00"
         Top             =   6600
         Width           =   3015
      End
      Begin VB.CommandButton BtnSiguiente 
         Caption         =   "&Siguiente >>"
         Enabled         =   0   'False
         Height          =   495
         Left            =   -65760
         TabIndex        =   94
         Top             =   7200
         Width           =   1575
      End
      Begin VB.CommandButton BtnConsCheqcartera 
         Caption         =   "&Consulta de cheques"
         Height          =   495
         Left            =   -74880
         TabIndex        =   89
         Top             =   6360
         Width           =   1935
      End
      Begin VB.CommandButton BtnBanco 
         Caption         =   "Banco"
         Height          =   375
         Left            =   5880
         TabIndex        =   86
         Top             =   4320
         Width           =   1575
      End
      Begin VB.CommandButton btnguardar 
         BackColor       =   &H00C0E0FF&
         Caption         =   "Grabar/Imprimir"
         Height          =   435
         Left            =   8520
         Style           =   1  'Graphical
         TabIndex        =   80
         Top             =   7440
         Width           =   2295
      End
      Begin VB.TextBox txtimporteapagar 
         Alignment       =   1  'Right Justify
         Enabled         =   0   'False
         Height          =   315
         Left            =   -74880
         TabIndex        =   75
         Text            =   "0.00"
         Top             =   3000
         Visible         =   0   'False
         Width           =   1935
      End
      Begin VB.CommandButton btnaplicar 
         Caption         =   "&Aplicar el pago a los comprobantes"
         Enabled         =   0   'False
         Height          =   480
         Left            =   -67080
         TabIndex        =   74
         Top             =   2280
         Visible         =   0   'False
         Width           =   2895
      End
      Begin VB.CommandButton Command2 
         Caption         =   "&Agregar Comprobante"
         Height          =   435
         Left            =   -72600
         TabIndex        =   73
         Top             =   7680
         Visible         =   0   'False
         Width           =   2055
      End
      Begin VB.Frame Frame7 
         Height          =   1695
         Left            =   120
         TabIndex        =   63
         Top             =   6360
         Width           =   5175
         Begin VB.Label lblgantotalretenido 
            Alignment       =   1  'Right Justify
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   3000
            TabIndex        =   71
            Top             =   1320
            Width           =   1935
         End
         Begin VB.Label lblgantotalretacumulado 
            Alignment       =   1  'Right Justify
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   3000
            TabIndex        =   70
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
            TabIndex        =   69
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
            TabIndex        =   68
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
            TabIndex        =   67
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
            TabIndex        =   66
            Top             =   240
            Width           =   2900
         End
         Begin VB.Label lblgantotalacumulado 
            Alignment       =   1  'Right Justify
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   3000
            TabIndex        =   65
            Top             =   240
            Width           =   1935
         End
         Begin VB.Label lblgantotalactual 
            Alignment       =   1  'Right Justify
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   3000
            TabIndex        =   64
            Top             =   600
            Width           =   1935
         End
      End
      Begin VB.Frame Frame3 
         Height          =   855
         Left            =   7200
         TabIndex        =   60
         Top             =   5880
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
            TabIndex        =   62
            Top             =   480
            Width           =   1695
         End
         Begin VB.Label Label21 
            Caption         =   "Ret. IIBB:"
            ForeColor       =   &H000000FF&
            Height          =   255
            Left            =   120
            TabIndex        =   61
            Top             =   120
            Width           =   915
         End
      End
      Begin VB.CommandButton cmdborraritem 
         Caption         =   "&Quitar Comprobante"
         Height          =   435
         Left            =   -74760
         TabIndex        =   54
         Top             =   7680
         Visible         =   0   'False
         Width           =   2055
      End
      Begin VB.Frame Frame5 
         Height          =   5415
         Left            =   -74880
         TabIndex        =   40
         Top             =   1800
         Width           =   10815
         Begin MSFlexGridLib.MSFlexGrid grdbusqueda 
            Height          =   4935
            Left            =   120
            TabIndex        =   41
            Top             =   240
            Width           =   10575
            _ExtentX        =   18653
            _ExtentY        =   8705
            _Version        =   393216
         End
      End
      Begin VB.CommandButton btnBuscar 
         Caption         =   "Buscar"
         Height          =   825
         Left            =   -65280
         Picture         =   "OrdpagoXCant.frx":0FAE
         Style           =   1  'Graphical
         TabIndex        =   39
         Top             =   840
         Width           =   1020
      End
      Begin VB.Frame Frame4 
         Height          =   1215
         Left            =   -74880
         TabIndex        =   33
         Top             =   600
         Width           =   9375
         Begin VB.CommandButton btnquitarnombre 
            Height          =   315
            Left            =   6960
            Picture         =   "OrdpagoXCant.frx":15AB
            Style           =   1  'Graphical
            TabIndex        =   59
            Top             =   720
            Width           =   375
         End
         Begin VB.CommandButton Command1 
            Caption         =   "..."
            Height          =   315
            Left            =   6720
            TabIndex        =   57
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
            TabIndex        =   56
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
            TabIndex        =   35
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
            TabIndex        =   34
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
            TabIndex        =   58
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
            TabIndex        =   38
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
            TabIndex        =   37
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
            TabIndex        =   36
            Top             =   240
            Width           =   855
         End
      End
      Begin VB.CommandButton cmdcargarcheque 
         Caption         =   "Cargar Cheque"
         Height          =   375
         Left            =   7560
         TabIndex        =   32
         Top             =   4320
         Width           =   1575
      End
      Begin VB.CommandButton cmdborrarcheque 
         Caption         =   "Eliminar Cheque"
         Height          =   375
         Left            =   9240
         TabIndex        =   29
         Top             =   4320
         Width           =   1575
      End
      Begin VB.Frame Frame1 
         Height          =   615
         Left            =   -74880
         TabIndex        =   10
         Top             =   360
         Width           =   10695
         Begin VB.TextBox txtnroretiibb 
            Alignment       =   1  'Right Justify
            Height          =   360
            Left            =   4440
            TabIndex        =   78
            Top             =   150
            Width           =   1695
         End
         Begin VB.TextBox textfecha 
            Alignment       =   1  'Right Justify
            Height          =   360
            Left            =   960
            TabIndex        =   12
            Top             =   150
            Width           =   1575
         End
         Begin VB.TextBox textnrorden 
            Alignment       =   1  'Right Justify
            Height          =   360
            Left            =   8760
            TabIndex        =   11
            Top             =   150
            Width           =   1815
         End
         Begin VB.Label Label19 
            Alignment       =   1  'Right Justify
            Caption         =   "Nro.Ret.IIBB:"
            Height          =   240
            Left            =   2880
            TabIndex        =   79
            Top             =   195
            Width           =   1515
         End
         Begin VB.Label Label2 
            Caption         =   "Fecha:"
            Height          =   240
            Left            =   120
            TabIndex        =   14
            Top             =   200
            Width           =   855
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            Caption         =   "Nro. de Orden de Pago:"
            Height          =   240
            Left            =   6360
            TabIndex        =   13
            Top             =   195
            Width           =   2235
         End
      End
      Begin VB.Frame Frame2 
         Height          =   1215
         Left            =   -74880
         TabIndex        =   3
         Top             =   960
         Width           =   10695
         Begin VB.CheckBox Checkadelanto 
            Caption         =   "Adelanto"
            Height          =   255
            Left            =   2760
            TabIndex        =   85
            Top             =   840
            Width           =   1215
         End
         Begin VB.CheckBox CheckSNganancias 
            Caption         =   "Aplicar si no retiene sobre impuesto a las ganancias"
            Height          =   255
            Left            =   4200
            TabIndex        =   81
            Top             =   840
            Width           =   5535
         End
         Begin VB.TextBox txtnombrEPROV 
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
            Left            =   3600
            TabIndex        =   50
            Top             =   360
            Width           =   5895
         End
         Begin VB.CommandButton btnaddprov 
            Caption         =   "..."
            Height          =   315
            Left            =   9480
            TabIndex        =   49
            Top             =   360
            Width           =   375
         End
         Begin VB.TextBox Txtcreditototal 
            Height          =   375
            Left            =   6720
            TabIndex        =   44
            Text            =   "0"
            Top             =   2760
            Visible         =   0   'False
            Width           =   1335
         End
         Begin VB.Frame Frame6 
            Height          =   375
            Left            =   8880
            TabIndex        =   46
            Top             =   2160
            Width           =   735
            Begin VB.Label Label18 
               BackColor       =   &H000000FF&
               Caption         =   "Total Créditos a compensar:"
               Height          =   255
               Left            =   3000
               TabIndex        =   48
               Top             =   360
               Visible         =   0   'False
               Width           =   1575
            End
            Begin VB.Label Label16 
               BackColor       =   &H0000C000&
               Caption         =   "Tenía a favor"
               Height          =   255
               Left            =   480
               TabIndex        =   47
               Top             =   120
               Visible         =   0   'False
               Width           =   1335
            End
         End
         Begin VB.CheckBox chkadelanto 
            Caption         =   "Adelanto"
            Height          =   255
            Left            =   240
            TabIndex        =   31
            Top             =   2280
            Width           =   1215
         End
         Begin VB.ComboBox Combofact 
            Height          =   315
            Left            =   5640
            TabIndex        =   6
            Tag             =   "id"
            Top             =   2280
            Width           =   2895
         End
         Begin VB.TextBox textacobrar 
            Height          =   285
            Left            =   4200
            TabIndex        =   5
            Top             =   2280
            Visible         =   0   'False
            Width           =   1095
         End
         Begin VB.ComboBox combotipoprov 
            Height          =   360
            Left            =   240
            Style           =   2  'Dropdown List
            TabIndex        =   4
            Top             =   360
            Width           =   2415
         End
         Begin VB.Label lblcuitprov 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            Height          =   375
            Left            =   240
            TabIndex        =   84
            Top             =   720
            Width           =   2415
         End
         Begin VB.Label Label20 
            Caption         =   "CUIT:"
            Height          =   240
            Left            =   7200
            TabIndex        =   83
            Top             =   120
            Visible         =   0   'False
            Width           =   1095
         End
         Begin VB.Label lblcodPROV 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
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
            Left            =   2760
            TabIndex        =   51
            Top             =   360
            Width           =   855
         End
         Begin VB.Label lblcreditos 
            Caption         =   "0"
            Height          =   255
            Left            =   1440
            TabIndex        =   45
            Top             =   2280
            Visible         =   0   'False
            Width           =   975
         End
         Begin VB.Label lblimporteapagar 
            BorderStyle     =   1  'Fixed Single
            Caption         =   "0"
            Height          =   375
            Left            =   1920
            TabIndex        =   43
            Top             =   2160
            Width           =   1215
         End
         Begin VB.Label Label4 
            Caption         =   "A pagar:"
            Height          =   255
            Left            =   3360
            TabIndex        =   30
            Top             =   2280
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label12 
            Caption         =   "Tipo de Proveedor:"
            Height          =   240
            Left            =   240
            TabIndex        =   9
            Top             =   120
            Width           =   1815
         End
         Begin VB.Label Label10 
            Caption         =   "Proveedor:"
            Height          =   240
            Left            =   2760
            TabIndex        =   8
            Top             =   120
            Width           =   975
         End
         Begin VB.Label Label8 
            Caption         =   "Facturas, N. de Débito,N.Crédito :"
            Height          =   240
            Left            =   5640
            TabIndex        =   7
            Top             =   2040
            Width           =   2895
         End
      End
      Begin MSFlexGridLib.MSFlexGrid gridrecibo 
         Height          =   495
         Left            =   -72480
         TabIndex        =   2
         Top             =   4560
         Visible         =   0   'False
         Width           =   4815
         _ExtentX        =   8493
         _ExtentY        =   873
         _Version        =   393216
         Cols            =   7
         BackColorBkg    =   12632256
      End
      Begin MSFlexGridLib.MSFlexGrid GridCheques 
         Height          =   3855
         Left            =   120
         TabIndex        =   18
         Top             =   360
         Width           =   10695
         _ExtentX        =   18865
         _ExtentY        =   6800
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
      Begin MSComctlLib.ListView Listcompbte 
         Height          =   3015
         Left            =   -74880
         TabIndex        =   93
         Top             =   3360
         Width           =   10695
         _ExtentX        =   18865
         _ExtentY        =   5318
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
      Begin VB.Label lblsumanetosIIBB 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0"
         Height          =   255
         Left            =   -67440
         TabIndex        =   109
         Top             =   7680
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.Label Label33 
         Caption         =   "Pago a cta."
         Height          =   345
         Left            =   7440
         TabIndex        =   108
         Top             =   4800
         Width           =   1215
      End
      Begin VB.Label lblpagodemas 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Height          =   345
         Left            =   8760
         TabIndex        =   107
         Top             =   4800
         Width           =   2055
      End
      Begin VB.Label Label26 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Impuestos o conceptos no gravados"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   -69600
         TabIndex        =   104
         Top             =   2760
         Visible         =   0   'False
         Width           =   3090
      End
      Begin VB.Label Label25 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Nro. comprobante"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   -74880
         TabIndex        =   101
         Top             =   2160
         Visible         =   0   'False
         Width           =   1530
      End
      Begin VB.Label Label24 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Neto:"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   -72840
         TabIndex        =   98
         Top             =   2760
         Visible         =   0   'False
         Width           =   480
      End
      Begin VB.Label Label23 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total a Pagar:"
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
         Left            =   -70080
         TabIndex        =   96
         Top             =   6600
         Width           =   2460
      End
      Begin VB.Label lblnombbanco 
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   3120
         TabIndex        =   92
         Top             =   4800
         Width           =   4215
      End
      Begin VB.Label idbanco 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   7680
         TabIndex        =   91
         Top             =   8280
         Visible         =   0   'False
         Width           =   855
      End
      Begin VB.Label idctabanco 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   6600
         TabIndex        =   90
         Top             =   8280
         Visible         =   0   'False
         Width           =   855
      End
      Begin VB.Label lblbanco 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   1200
         TabIndex        =   88
         Top             =   4800
         Width           =   1815
      End
      Begin VB.Label Label22 
         Caption         =   "Banco Debito"
         Height          =   600
         Left            =   120
         TabIndex        =   87
         Top             =   4680
         Width           =   840
      End
      Begin VB.Label Label17 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Total a Pagar:"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   -74880
         TabIndex        =   76
         Top             =   2760
         Visible         =   0   'False
         Width           =   1230
      End
      Begin VB.Label Label31 
         Caption         =   "Ret. de Ganancias"
         ForeColor       =   &H000000C0&
         Height          =   255
         Left            =   120
         TabIndex        =   72
         Top             =   6120
         Width           =   3015
      End
      Begin VB.Label lblresultados 
         BorderStyle     =   1  'Fixed Single
         Height          =   375
         Left            =   -74880
         TabIndex        =   42
         Top             =   7320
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
         Left            =   5400
         TabIndex        =   28
         Top             =   6840
         Width           =   1695
      End
      Begin VB.Label Label13 
         Caption         =   "Efectivo:"
         Height          =   240
         Left            =   135
         TabIndex        =   27
         Top             =   4320
         Width           =   960
      End
      Begin VB.Label Label7 
         Caption         =   "Cheques:"
         Height          =   360
         Left            =   135
         TabIndex        =   26
         Top             =   5280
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
         Left            =   7200
         TabIndex        =   25
         Top             =   6840
         Width           =   3615
      End
      Begin VB.Label lblEfectivo 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   1200
         TabIndex        =   24
         Top             =   4320
         Width           =   1815
      End
      Begin VB.Label lblcheques 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   1200
         TabIndex        =   23
         Top             =   5280
         Width           =   1815
      End
      Begin VB.Label lblpropios 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Height          =   345
         Left            =   4080
         TabIndex        =   22
         Top             =   5640
         Width           =   2055
      End
      Begin VB.Label Label9 
         Caption         =   "Propios"
         Height          =   345
         Left            =   3120
         TabIndex        =   21
         Top             =   5640
         Width           =   855
      End
      Begin VB.Label lblterceros 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Height          =   345
         Left            =   1200
         TabIndex        =   20
         Top             =   5640
         Width           =   1815
      End
      Begin VB.Label Label11 
         Caption         =   "Terceros:"
         Height          =   345
         Left            =   120
         TabIndex        =   19
         Top             =   5640
         Width           =   975
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         Caption         =   "Suma total a pagar"
         ForeColor       =   &H000000FF&
         Height          =   375
         Left            =   -74280
         TabIndex        =   16
         Top             =   9120
         Width           =   2175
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
         Left            =   -70560
         TabIndex        =   15
         Top             =   7200
         Visible         =   0   'False
         Width           =   2775
      End
   End
   Begin VB.Label lblFlato 
      Height          =   495
      Left            =   120
      TabIndex        =   17
      Top             =   8400
      Width           =   1575
   End
End
Attribute VB_Name = "frmordpago"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private debitoGasto As Boolean
Private fechaDebito As Date
Private referenciaDebito As String
Private observacionDebito As String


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


Dim indice As Integer


Dim nNetoActuales As Double


Dim NetoModif As Boolean

























Private Sub LimpioControles()

textnrorden.Text = ""
textFecha.Text = ""

Me.txtnroretiibb.Text = ""



lblcodPROV.Caption = ""
txtnombrEPROV.Text = ""

Me.lblcuitprov.Caption = ""

Combofact.Text = ""
chkadelanto.Value = 0
TextACobrar.Text = ""
EtiTotal.Caption = Format(0, fmtNro)

'Call ClearGridrow0(gridrecibo)

lblEfectivo.Caption = Format(0, fmtNro)
lblCheques.Caption = Format(0, fmtNro)
lbltotal.Caption = Format(0, fmtNro)

lblbanco.Caption = Format(0, fmtNro)
lblnombbanco.Caption = ""
debitoGasto = False
fechaDebito = 0
referenciaDebito = ""
observacionDebito = ""
lblsumanetosIIBB.Caption = Format(0, fmtNro)
gridcheques.Rows = 1
lblterceros.Caption = Format(0, fmtNro)
lblpropios.Caption = Format(0, fmtNro)

Me.lblpagodemas.Caption = Format(0, fmtNro)


'lblbaseiibb.Caption = Format(0, fmtNro)

lbliibb.Caption = Format(0, fmtNro)
lblgantotalacumulado.Caption = Format(0, fmtNro)
lblgantotalactual.Caption = Format(0, fmtNro)
lblgantotalretacumulado.Caption = Format(0, fmtNro)
lblgantotalretenido.Caption = Format(0, fmtNro)
lbltotal.Caption = Format(0, fmtNro)

Lblvalortasaiibb.Caption = Format(0, fmtNro)



txttotalapagarop.Text = Format(0, fmtNro)


Me.txtImpuestoOnogravados.Text = Format(0, fmtNro)

txtimporteapagar.Text = Format(0, fmtNro)
Me.txtnetoadelanto.Text = Format(0, fmtNro)

Me.txtnrofacturaadelanto.Text = ""
Me.txtnrosucadelanto.Text = "0000"




Me.Checkadelanto.Value = 0


IDprov = 0


combotipoprov.Clear
combotipoprov.AddItem "1 - Principal"
combotipoprov.AddItem "2 - Acreedores Vs"


Call GrillaComprobantes

'Call ConfListcompbte

Listcompbte.ListItems.Clear

Call ComboIva


End Sub













Private Sub btnaddprov_Click()
    If Len(combotipoprov.Text) > 0 Then
        
        OPIMPRIMIR = "ORPAGO"
        frmBUSPROVEEDORES.Show vbModal
        OPIMPRIMIR = ""
        
        
        
        
        If Me.Checkadelanto.Value = 0 Then
            
           If Me.lblflato.BorderStyle = 0 Then
                If tieneparacompensar(IDprov) Then
                    MsgBox "Atencion compense saldos antes de hacer la  O.P. ", vbInformation, "Atencion"
                    Frame1.Enabled = False
                    Frame2.Enabled = False
                    Exit Sub
                End If
            End If
        
        End If
        
        
        Frame1.Enabled = False
        Frame2.Enabled = False
        
        If Me.Checkadelanto.Value = 0 Then
            'Call Detalleimputable
            Call cargafcpagototallist
            Call maximoapagar
        End If
        
        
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
    
    If IsNumeric(Me.txtimporteapagar) = False Then
        MsgBox "Error de tipo de dato", vbInformation, "ATENCION"
        Exit Sub
    End If
    
    If Me.Checkadelanto.Value = 0 Then
        Call imputopago
        cmdborraritem.Enabled = False
        BtnConsCheqcartera.Enabled = False
    Else
        
        If validoadelanto Then
            MsgBox "Error de datos necesarios para realizar el pago en concepto de adelanto", vbInformation, "Atencion"
            Exit Sub
        End If
        
        Me.SSTab1.TabVisible(1) = True
        Me.SSTab1.TabEnabled(1) = True
        
        Call enableadelantoSN(False)
        
        
        nNetoActuales = CDbl(Me.txtnetoadelanto.Text)
        
        
        Me.SSTab1.Tab = 1
        
    
    End If
    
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

Private Sub BtnBanco_Click()

frmPAGOXDEBITOBANCO.Show vbModal

Call TotalesdeOP

If CDbl(Me.lblEfectivo.Caption) < 0 Then
    Me.lblpagodemas.Caption = lblpagodemas + (Me.lblEfectivo.Caption * -1)
    Me.lblpagodemas.Caption = Format(Me.lblpagodemas.Caption, fmtIMPORTE2)
    Me.lblEfectivo.Caption = Format(0, fmtIMPORTE2)
End If
    
Call TotalesdeOP



End Sub

Private Sub btnBuscar_Click()
    Call busquedadeODPAGO
End Sub

Private Sub btncompensaciones_Click()

With frmimputacionesproveedores
    .lblDestino.Caption = "ODP"
    .lblidproveedor.Caption = IDprov
    .Show vbModal

End With

End Sub

Private Sub BtnConsCheqcartera_Click()

frmRPTTRABAJOCONCHEQUES22.Show vbModal



End Sub

Private Sub btnGuardar_Click()
On Error GoTo ErrorGuardar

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
    If textFecha.Text = "" Then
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

Exit Sub
ErrorGuardar:
    MsgBox Err.Description, vbExclamation, "No se completo la orden de pago"
End Sub




Private Sub BtnModifNetos_Click()


NetoModif = False




'On Error Resume Next

On Error GoTo HayError


If Listcompbte.ListItems(Listcompbte.SelectedItem.Index).SubItems(8) > 0 Then
    
    FormModificarNetosPAGOS.txtingcomi.Text = Listcompbte.ListItems(Listcompbte.SelectedItem.Index).SubItems(8)
    FormModificarNetosPAGOS.Show vbModal

End If

HayError:
Exit Sub



End Sub

Private Sub btnpagodemas_Click()


If IsNumeric(Me.lblEfectivo.Caption) Then
    If CDbl(lblEfectivo.Caption) < 0 Then
        frmINGPAGODEMASOP.Show vbModal
    Else
        MsgBox "operacion no permitida si efectivo es positivo"
        Exit Sub
    End If

End If




If Me.CheckSNganancias.Value = 0 Then
    Call GetAcumuladoParaRetenciones
    Call TotalesdeOP
Else
    Call TotalesdeOP
End If
    
If retienesn = True Then
    Call reteIIBBOP
    Call TotalesdeOP
    Call NroOrdendeiibb
End If



End Sub

Private Sub btnquitarnombre_Click()

txtbuscofecha.Text = ""
txtbuscoop.Text = ""
lblclaveproveedorbus.Caption = ""
txtproveddorbus.Text = ""

End Sub

Private Sub BtnSiguiente_Click()

SSTab1.Tab = 1


End Sub

Private Sub cmbiva_Click()

Call autocalculoadto

End Sub

Private Sub combotipoprov_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
    KeyAscii = 0
    btnaddprov.SetFocus
    
End If
  
  


End Sub

Private Sub Command1_Click()
    
    OPIMPRIMIR = "ORPAGOBUS"
    frmBUSPROVEEDORES.Show vbModal
    OPIMPRIMIR = ""

End Sub



Private Sub Command2_Click()

FRMCOMPAORDENESDEPAGO.Show vbModal

End Sub







Private Sub Checkadelanto_Click()

If Me.Checkadelanto.Value = 0 Then
    
    'btnaplicar.Visible = False
    'txtimporteapagar.Visible = False
    'Label17.Visible = False
    
    'Label24.Visible = False
    'Label25.Visible = False
    'txtnetoadelanto.Visible = False
    'txtnrosucadelanto.Visible = False
    'txtnrofacturaadelanto.Visible = False
    
    Call muestroadelantoSN(False)
    
    
    btnaplicar.Caption = "Aplicar el pago a los comprobantes"
Else
    
    'btnaplicar.Visible = True
    'txtimporteapagar.Visible = True
    'Label17.Visible = True
    
    'Label24.Visible = True
    'Label25.Visible = True
    'txtnetoadelanto.Visible = True
    'txtnrosucadelanto.Visible = True
    'txtnrofacturaadelanto.Visible = True
    
    
    Call muestroadelantoSN(True)
    
    
    
    
    
    
    
    
    
    
    
    
    btnaplicar.Caption = "Aplicar adelanto"

End If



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


If gridcheques.Rows > 1 Then

For nDesp = 1 To gridcheques.Cols - 1
    gridcheques.TextMatrix(gridcheques.RowSel, nDesp) = ""
Next
    
For nDesp2 = 1 To gridcheques.Rows - 1
    If nDesp2 < gridcheques.Rows - 1 Then
        If gridcheques.TextMatrix(nDesp2, 1) = "" Then
            If gridcheques.TextMatrix(nDesp2 + 1, 1) <> "" Then
                For nDesp = 1 To gridcheques.Cols - 1
                    gridcheques.TextMatrix(nDesp2, nDesp) = gridcheques.TextMatrix(nDesp2 + 1, nDesp)
                    gridcheques.TextMatrix(nDesp2 + 1, nDesp) = ""
                Next
            End If
        End If
    End If
Next


gridcheques.Rows = gridcheques.Rows - 1

End If

gridcheques.Highlight = flexHighlightNever



Call TotalesdeOP


End Sub

Private Sub cmdborraritem_Click()
If gridrecibo.Rows > 2 Then
    gridrecibo.RemoveItem (gridrecibo.RowSel)
    Call maximoapagar

    
    'filas = filas - 1
    'gridrecibo.Rows = gridrecibo.Rows + 1
   
    'Call TotalRC
    'Call SumarTotalesOP

End If
End Sub

Private Sub cmdcargarcheque_Click()
    
    With frmordpagocheques
        .lblflato.BorderStyle = lblflato.BorderStyle
        .Show vbModal
    End With
    
    
    Call TotalesdeOP
    
    If CDbl(Me.lblEfectivo.Caption) < 0 Then
        Me.lblpagodemas.Caption = lblpagodemas + (Me.lblEfectivo.Caption * -1)
        Me.lblpagodemas.Caption = Format(Me.lblpagodemas.Caption, fmtIMPORTE2)
        Me.lblEfectivo.Caption = Format(0, fmtIMPORTE2)
    End If
    
    Call TotalesdeOP
    
    
End Sub


Private Sub cmdeliminar_Click()
Dim transaccion As Boolean
Dim mensaje As String
On Error GoTo ErrorAnular
Dim sql As String
If Id > 0 Then
    conn.BeginTrans
    transaccion = True
    Call LiberoChequesUsados
    
    sql = "Delete from comprobantesXOp where idop=" & Id
    conn.Execute (sql)
    
    sql = "delete from chequexreciprov where idop=" & Id
    conn.Execute (sql)
    
    sql = "delete from operacionesbancarias where idop=" & Id
    conn.Execute (sql)

    sql = " UPDATE altas_de_datos SET altas_de_datos.NETO = 0, altas_de_datos.TOTAL = 0, altas_de_datos.RETENIVA = 0, altas_de_datos.RETENIBR = 0, altas_de_datos.RETGANAN = 0, altas_de_datos.IMPRECI = 0, altas_de_datos.EFECTIVO = 0, altas_de_datos.CHEQUES = 0, altas_de_datos.Anulado = 1 , altas_de_datos.Rg2784 = 0, altas_de_datos.ChequesTerceros = 0, altas_de_datos.ChequesPropios = 0, altas_de_datos.coefIIBB = 0, altas_de_datos.NetoIIBB = 0, altas_de_datos.Tgacumulado = 0, altas_de_datos.tgactual = 0, altas_de_datos.tgretenido = 0 " & _
          " WHERE  altas_de_datos.ID = " & Id
    
    conn.Execute (sql)
    
    conn.CommitTrans
    transaccion = False
    MsgBox " La orden de pago se ha eliminado exitosamente", vbInformation, "Aviso"
    
    Call LimpioControles
End If
Exit Sub
ErrorAnular:
    mensaje = Err.Description
    On Error Resume Next
    If transaccion Then conn.RollbackTrans
    MsgBox mensaje, vbExclamation, "No se completo la anulacion"
End Sub

Private Sub LiberoChequesUsados()

Dim sql As String
Dim i As Integer

For i = 1 To gridcheques.Rows - 1
    If gridcheques.TextMatrix(i, 6) = "Terceros" Then
        sql = "update chequexreci set utilizado='" & "N" & "' where id=" & CLng(gridcheques.TextMatrix(i, 0))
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

textFecha.Text = Date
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

Private Sub cmdsalir_Click()
If lInEdit Then
    Call LimpioControles
    Id = 0
    Call EnableEdit(False)
    BtnSiguiente.Enabled = False
    
    
    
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
    


If lblflato.BorderStyle = 1 Then
    sql = " SELECT * From Nrofact WHERE  Nrofact.Tipo=150 AND FLATO = 1  "

Else
    sql = "select nrofact from nrofact where tipo=150  AND FLATO = 0   "
End If
 
rs.Open sql, conn, adLockOptimistic

If (rs.BOF And rs.EOF) = False Then
    textnrorden.Text = Format(rs!Nrofact, "00000000")
End If

rs.Close


End Sub



Private Sub GrillaComprobantes()
    '------------------
    'Ancho de columnas.
    '------------------
    
    gridrecibo.Font.Size = 10
    
    gridrecibo.Cols = 10
    gridrecibo.Rows = 1
    gridrecibo.ColWidth(0) = 300
    gridrecibo.ColWidth(1) = 1300
    gridrecibo.ColWidth(2) = 1000
    gridrecibo.ColWidth(3) = 2000
    gridrecibo.ColWidth(4) = 0
    gridrecibo.ColWidth(5) = 1300
    gridrecibo.ColWidth(6) = 1300
    gridrecibo.ColWidth(7) = 1300
    gridrecibo.ColWidth(8) = 0
    gridrecibo.ColWidth(9) = 1800
    
    '-------------------
    'Nombre de columnas.
    '-------------------
    gridrecibo.Row = 0

    gridrecibo.Col = 0
    gridrecibo.Text = ""
    
    gridrecibo.Col = 1
    gridrecibo.Text = "Fecha"

    gridrecibo.Col = 2
    gridrecibo.Text = "Doc."
    
    gridrecibo.Col = 3
    gridrecibo.Text = "Numero"

    gridrecibo.Col = 4
    gridrecibo.Text = "Proveedor"

    gridrecibo.Col = 5
    gridrecibo.Text = "Importe"


    gridrecibo.Col = 6
    gridrecibo.Text = "Deuda"

    gridrecibo.Col = 7
    gridrecibo.Text = "A pagar"
    
    
    gridrecibo.Col = 8
    gridrecibo.Text = ""
    
    
    
    gridrecibo.Col = 9
    gridrecibo.Text = "Suma Netos"
    
    
    gridrecibo.ColAlignment(5) = 7
    gridrecibo.ColAlignment(6) = 7
    gridrecibo.ColAlignment(7) = 7
    
    gridrecibo.ColAlignment(9) = 7
    
    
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
With gridcheques
    .Font.Size = 10
    .Cols = 11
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
    
    .ColWidth(9) = 0
    .ColWidth(10) = 0
    
    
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


    If Principal.lblflato.BorderStyle = 0 Then
        Me.BackColor = &H8000000F
        conn.ConnectionString = Connect
    Else
        Me.BackColor = &H80&
        conn.ConnectionString = Connect
    End If
    conn.Open


'Dim rs As New ADODB.Recordset
'Set rs = New ADODB.Recordset

Call CenterWin(Me)

Call GrillaComprobantes
Call GrillaCheques
Call GrillaBusqueda
Call ConfListcompbte

'Call CargoSoloProveedores

combotipoprov.Clear
combotipoprov.AddItem "1 - Principal"
combotipoprov.AddItem "2 - Acreedores Vs"

filas = 1
saldo = 0

EtiTotal.Caption = "0.00"
lblEfectivo.Caption = "0.00"
lblCheques.Caption = "0.00"
lbltotal.Caption = "0.00"
lblterceros.Caption = "0.00"
lblpropios.Caption = "0.00"
Me.lblbanco.Caption = "0.00"
Me.lblpagodemas.Caption = "0.00"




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








Private Sub lblflato_Click()



If lblflato.BorderStyle = 0 Then
    lblflato.BorderStyle = 1
    Me.BackColor = &H80&
    
    Id = 0
    Call LimpioControles
    Call NroOrden
    Me.txtnroretiibb.Text = "00000000"
    textFecha.Text = Date
    lModificacion = False
    Me.SSTab1.Tab = 0

    
    
Else
    
    Me.BackColor = &H8000000F
    
    lblflato.BorderStyle = 0

    
    Id = 0
    Call LimpioControles
    Call NroOrden
    Me.txtnroretiibb.Text = "00000000"
    textFecha.Text = Date
    lModificacion = False
    Me.SSTab1.Tab = 0
    
    

End If

End Sub

Private Sub Listcompbte_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)


'If Me.Listcompbte.ColumnHeaders.Item.Index = 2 Then
    'MsgBox ColumnHeader
'End If



End Sub

Private Sub Listcompbte_DblClick()


'If Me.Listcompbte.ColumnHeaders.Item.Text = "Pagado" Then

'MsgBox Me.Listcompbte.ListItems(2).l.eistSubItems(2)

'End If


'Listcompbte.ListItems(0).SubItems(6) = Format(.ListItems(filas).SubItems(6), fmtIMPORTE2)


'MsgBox Listcompbte.ListItems(  Listcompbte.SelectedItem.Index).SubItems(8)


  '.ColumnHeaders.Add , , "Deuda", 1400, lvwColumnRight
  '      .ColumnHeaders.Add , , "Pagado", 1400, lvwColumnRight
  '      .ColumnHeaders.Add , , "Suma Netos", 1400, lvwColumnRight




'If Me.Listcompbte.ColumnHeaders.Item.Index = 2 Then
    'MsgBox ColumnHeader
'End If





If Me.Listcompbte.ListItems(Listcompbte.SelectedItem.Index).Checked = True Then
    With frmINGPAGODEMASOP
        .lblDestino.Caption = "INGPAGOManual"
        .txtvalortasa.Text = Format(Listcompbte.ListItems(Listcompbte.SelectedItem.Index).SubItems(7), fmtIMPORTE2)
        .Show vbModal
    End With
    Call marcaFCOP
    Call TotalesdeOP
End If





End Sub

Private Sub Listcompbte_ItemCheck(ByVal Item As MSComctlLib.ListItem)


Call marcaFCOP
Call TotalesdeOP
    


If Me.lblflato.BorderStyle = 0 Then

    If Me.CheckSNganancias.Value = 0 Then
        Call GetAcumuladoParaRetenciones
        Call TotalesdeOP
    End If
    
    If retienesn = True Then
        Call reteIIBBOP
        Call TotalesdeOP
        Call NroOrdendeiibb
    End If
    
End If


Me.SSTab1.TabVisible(1) = True
Me.SSTab1.TabEnabled(1) = True
txtimporteapagar.Enabled = False




End Sub


Private Sub textFecha_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
  textFecha.Text = Format(Now, "dd/mm/yyyy")
Else
    KeyAscii = fmtFecha(textFecha, KeyAscii)
End If
End Sub

Private Sub GrabarOP()
 
Dim transaccion As Boolean
Dim numeroError As Long, mensaje As String
On Error GoTo ErrorGuardar
Dim i As Integer
Dim Id As Long
Dim total, Tot As Currency
Dim ModifId As Long
Dim CoefIIBB As Double
Dim NetoIIBB As Double

Dim cmd As New ADODB.Command


' El formulario solo da de alta (lModificacion nunca llega a True);
' si en el futuro se habilita edicion, setear ModifId = Id de la OP
' cargada. El legacy (GrabarOP_OLD) pretendia editar pero dejaba la
' variable Id en 0: ver cabecera de este sub.
ModifId = 0


' ////////////////////////////////////////////////////////////////
For i = 1 To gridrecibo.Rows - 1
    If gridrecibo.TextMatrix(i, 2) <> "" Then
        total = total + CCur(gridrecibo.TextMatrix(i, 7))
    End If
Next


If CDbl(Me.txtimporteapagar.Text) > 0 Then

    ' Coeficiente IIBB: usa el calculado contra frmCALCULOIIBB si es
    ' mayor a 0; si no la tasa general (igual al legacy).
    If IsNumeric(frmCALCULOIIBB.txtcoeficienteiibb.Text) And CDbl(frmCALCULOIIBB.txtcoeficienteiibb.Text) > 0 Then
        CoefIIBB = CDbl(frmCALCULOIIBB.txtcoeficienteiibb.Text)
    Else
        CoefIIBB = CDbl(Lblvalortasaiibb.Caption)
    End If

    If IsNumeric(frmCALCULOIIBB.txtnetosiibb.Text) And CDbl(frmCALCULOIIBB.txtnetosiibb.Text) > 0 Then
        NetoIIBB = CDbl(frmCALCULOIIBB.txtnetosiibb.Text)
    Else
        NetoIIBB = CDbl(lblsumanetosIIBB.Caption)
    End If

    ' ===========================================================
    ' Grabado de la cabecera de la Orden de Pago via SP
    ' (altas_de_datos Tipo=7; devuelve el Id para el resto)
    ' El Numero es textnrorden (contador Nrofact tipo 150+Flato);
    ' ProximoNroCompbte sigue incrementando en VB despues de grabar.
    ' ===========================================================
    conn.BeginTrans
    transaccion = True
    With cmd
        Set .ActiveConnection = conn
        .CommandType = adCmdStoredProc
        .CommandText = "sp_ingreso_ordpago"
        .Parameters.Append .CreateParameter("@Flato", adInteger, adParamInput, , lblflato.BorderStyle)
        .Parameters.Append .CreateParameter("@Fecha", adDate, adParamInput, , CDate(Me.textFecha.Text))
        .Parameters.Append .CreateParameter("@Numero", adVarChar, adParamInput, 50, Me.textnrorden.Text)
        .Parameters.Append .CreateParameter("@NumeroIIBB", adVarChar, adParamInput, 50, Me.txtnroretiibb.Text)
        .Parameters.Append .CreateParameter("@Adelanto", adInteger, adParamInput, , Me.Checkadelanto.Value)
        .Parameters.Append .CreateParameter("@NroSucAdelanto", adVarChar, adParamInput, 50, Me.txtnrosucadelanto.Text)
        .Parameters.Append .CreateParameter("@NroFactAdelanto", adVarChar, adParamInput, 50, Me.txtnrofacturaadelanto.Text)
        .Parameters.Append .CreateParameter("@ImpuestosoNGAto", adDouble, adParamInput, , NumSeguro(Me.txtImpuestoOnogravados.Text))
        .Parameters.Append .CreateParameter("@TipoProve", adVarChar, adParamInput, 50, Me.combotipoprov.Text)
        .Parameters.Append .CreateParameter("@Codigo", adInteger, adParamInput, , Val(Me.lblcodPROV.Caption))
        .Parameters.Append .CreateParameter("@IdProv", adInteger, adParamInput, , IDprov)
        .Parameters.Append .CreateParameter("@RazonSocial", adVarChar, adParamInput, 100, Me.txtnombrEPROV.Text)
        .Parameters.Append .CreateParameter("@Total", adDouble, adParamInput, , CDbl(Me.lbltotal.Caption))
        .Parameters.Append .CreateParameter("@Cuit", adVarChar, adParamInput, 50, Me.lblcuitprov.Caption)
        .Parameters.Append .CreateParameter("@Efectivo", adDouble, adParamInput, , CDbl(Me.lblEfectivo.Caption))
        .Parameters.Append .CreateParameter("@Cheques", adDouble, adParamInput, , CDbl(Me.lblCheques.Caption))
        .Parameters.Append .CreateParameter("@ChequesPropios", adCurrency, adParamInput, , CDbl(Me.lblpropios.Caption))
        .Parameters.Append .CreateParameter("@ChequesTerceros", adCurrency, adParamInput, , CDbl(Me.lblterceros.Caption))
        .Parameters.Append .CreateParameter("@RetenIbr", adDouble, adParamInput, , CDbl(Me.lbliibb.Caption))
        .Parameters.Append .CreateParameter("@Rg2784", adDouble, adParamInput, , CDbl(Me.lblgantotalretenido.Caption))
        .Parameters.Append .CreateParameter("@EntBanco", adDouble, adParamInput, , CDbl(Me.lblbanco.Caption))
        .Parameters.Append .CreateParameter("@PDMas", adDouble, adParamInput, , CDbl(Me.lblpagodemas.Caption))
        .Parameters.Append .CreateParameter("@CoefIIBB", adDouble, adParamInput, , CoefIIBB)
        .Parameters.Append .CreateParameter("@NetoIIBB", adDouble, adParamInput, , NetoIIBB)
        .Parameters.Append .CreateParameter("@TgAcumulado", adDouble, adParamInput, , CDbl(Me.lblgantotalacumulado.Caption))
        .Parameters.Append .CreateParameter("@TgActual", adDouble, adParamInput, , CDbl(Me.lblgantotalactual.Caption))
        .Parameters.Append .CreateParameter("@TgRetenido", adDouble, adParamInput, , CDbl(Me.lblgantotalretacumulado.Caption))
        .Parameters.Append .CreateParameter("@ModifId", adInteger, adParamInput, , ModifId)
        .Parameters.Append .CreateParameter("@IdOrden", adInteger, adParamOutput)

        .Execute

        Id = .Parameters("@IdOrden").Value
    End With
    Set cmd = Nothing


    Call ComprobantesXOPListFC(Id)

    Call Grabocheques(Id)
    Call OperacionesBancarias(Id)
    Call ActualizoSaldoComprobantes


    If CLng(idbanco.Caption) > 0 Then
        If debitoGasto Then
            RegistrarDebitoGasto Id
        Else
            OPbancoOP Id
        End If
    End If


    Call ProximoNroCompbte

    If NumSeguro(Me.txtnroretiibb.Text) > 0 Then
        Call ProximoNroIIBB
    End If

    conn.CommitTrans
    transaccion = False
End If

Exit Sub
ErrorGuardar:
    numeroError = Err.Number
    mensaje = Err.Description
    On Error Resume Next
    If transaccion Then conn.RollbackTrans
    On Error GoTo 0
    Err.Raise numeroError, "GrabarOP", mensaje
End Sub


Private Function NumSeguro(ByVal v As Variant) As Double
    NumSeguro = 0
    If IsNumeric(v) Then NumSeguro = CDbl(v)
End Function
Private Sub ComprobantesXOP(Id As Long)

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim sql As String
Dim i As Integer



If lModificacion = True Then
    sql = "delete from comprobantesxOP where idop=" & Id
    conn.Execute (sql)
    sql = "select * from comprobantesxOP  "
    rs.Open sql, conn, adOpenDynamic, adLockOptimistic
Else
    sql = "select * from comprobantesxOP "
    rs.Open sql, conn, adOpenDynamic, adLockOptimistic
End If




For i = 1 To gridrecibo.Rows - 1
    If gridrecibo.TextMatrix(i, 2) <> "" Then
        If CDbl(gridrecibo.TextMatrix(i, 7)) > 0 Then
            rs.AddNew
            rs!idop = Id
            rs!Idproveedor = IDprov
            rs!Idcompbte = gridrecibo.TextMatrix(i, 0)
            rs!fecha = gridrecibo.TextMatrix(i, 1)
            rs!TipoComp = gridrecibo.TextMatrix(i, 2)
            rs!nrocompbte = gridrecibo.TextMatrix(i, 3)
            rs!Proveedor = gridrecibo.TextMatrix(i, 4)
            rs!Importe = gridrecibo.TextMatrix(i, 5)
            rs!pagado = gridrecibo.TextMatrix(i, 7)
            rs!Tipo = gridrecibo.TextMatrix(i, 8)
            rs!nroop = textnrorden.Text
            rs.Update
        End If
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
    '            sql = "select impreci from altas_de_datos where id=" & gridrecibo.TextMatrix(i, 0)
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


If lblflato.BorderStyle = 1 Then
    sql = " SELECT * From Nrofact WHERE  Nrofact.Tipo=150 AND FLATO = 1   "
Else
    sql = "select nrofact from nrofact where tipo=150  AND FLATO = 0   "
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
Dim cmdCheque As ADODB.Command
Dim afectadas As Variant


Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset



If lModificacion = True Then
    sql = "delete from chequexreciprov where idop=" & Id
    conn.Execute (sql)
    sql = "select * from chequexreciprov  "
    rs.Open sql, conn, adOpenDynamic, adLockOptimistic
Else
    sql = "select * from chequexreciprov "
    rs.Open sql, conn, adOpenDynamic, adLockOptimistic
End If



For i = 1 To gridcheques.Rows - 1
    rs.AddNew
        'rs!idcheque = Numcheque
        rs!idcheque = IIf(gridcheques.TextMatrix(i, 0) <> "", gridcheques.TextMatrix(i, 0), 0)
        rs!idop = Id
        idcheque = rs!idcheque
        rs!Tipo = gridcheques.TextMatrix(i, 6)
        rs!fecha = gridcheques.TextMatrix(i, 1)
        rs!FechaPagDif = gridcheques.TextMatrix(i, 2)
        rs!NroCheque = gridcheques.TextMatrix(i, 3)
        rs!Banco = gridcheques.TextMatrix(i, 4)
        rs!Importe = CCur(gridcheques.TextMatrix(i, 5))
        rs!NroOrdPago = textnrorden.Text
        rs!Proveedor = Me.txtnombrEPROV.Text
        rs!flato = lblflato.BorderStyle
        rs!ctabria = gridcheques.TextMatrix(i, 8)
        rs!Idproveedor = IDprov

    rs.Update
    
    If gridcheques.TextMatrix(i, 6) = "Terceros" Then
        Set cmdCheque = New ADODB.Command
        With cmdCheque
            Set .ActiveConnection = conn
            .CommandType = adCmdText
            .CommandText = "UPDATE ChequexReci SET Utilizado='S', AQuien=?, FechaSalida=? " & _
                "WHERE ID=? AND Utilizado='N' AND Rechazado=0 AND flato=? AND Importe=?"
            .Parameters.Append .CreateParameter("Destino", adVarWChar, adParamInput, 50, Me.txtnombrEPROV.Text)
            .Parameters.Append .CreateParameter("Fecha", adDate, adParamInput, , CDate(textFecha.Text))
            .Parameters.Append .CreateParameter("IdCheque", adInteger, adParamInput, , idcheque)
            .Parameters.Append .CreateParameter("Flato", adInteger, adParamInput, , lblflato.BorderStyle)
            .Parameters.Append .CreateParameter("Importe", adCurrency, adParamInput, , CCur(gridcheques.TextMatrix(i, 5)))
            .Execute afectadas, , adExecuteNoRecords
        End With
        If CLng(afectadas) <> 1 Then
            Err.Raise vbObjectError + 2100, "Grabocheques", "El cheque ya no esta disponible o sus datos cambiaron."
        End If
    End If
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

For i = 1 To gridcheques.Rows - 1
    If gridcheques.TextMatrix(i, 6) = "Propio" Then
        sql = "select * from operacionesbancarias"
        rs.Open sql, conn, adOpenDynamic, adLockOptimistic
        rs.AddNew
            rs!DepExt = "OP"
            rs!idop = Id
            rs!FechaOperacion = gridcheques.TextMatrix(i, 2)
            rs!BancoOperacion = gridcheques.TextMatrix(i, 4)
            rs!nroboleta = textnrorden.Text
            rs!NroCheque = gridcheques.TextMatrix(i, 3)
            rs!FechaCheque = gridcheques.TextMatrix(i, 1)
            rs!FechaPagDif = gridcheques.TextMatrix(i, 2)
            rs!BancoCheque = gridcheques.TextMatrix(i, 4)
            rs!ImpCheque = gridcheques.TextMatrix(i, 5)
            rs!cuenta = gridcheques.TextMatrix(i, 8)
            rs!ImpEfectivo = 0
            rs!IDbco = gridcheques.TextMatrix(i, 9)
            rs!IDcta = gridcheques.TextMatrix(i, 10)
        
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

With Me.gridcheques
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


If CDbl(lblpagodemas.Caption) > 0 Then
    saldo = saldo + CDbl(Me.lblpagodemas.Caption)
End If


lblEfectivo.Caption = Format(saldo, fmtNro)

lblCheques.Caption = Format(cheq, fmtNro)
lblterceros.Caption = Format(cheqT, fmtNro)
lblpropios.Caption = Format(cheqP, fmtNro)
lblbanco.Caption = Format(lblbanco.Caption, fmtNro)

If Checkadelanto.Value = 1 And Me.btnGuardar.Enabled = False Then
    lblEfectivo.Caption = Format(0, fmtNro)
    lbltotal.Caption = Format(0, fmtNro)
Else
    lblEfectivo.Caption = Format(CDbl(lblEfectivo.Caption) - CDbl(lblCheques.Caption) - CDbl(lbliibb.Caption) - CDbl(lblgantotalretenido.Caption) - CDbl(Me.lblbanco.Caption), fmtNro)
    lbltotal.Caption = Format(CDbl(lblEfectivo.Caption) + CDbl(lblCheques.Caption) + CDbl(Me.lblbanco.Caption) + CDbl(lbliibb.Caption) + CDbl(lblgantotalretenido.Caption), fmtNro)
    
End If






'EtiTotal.Caption = Format(saldo, fmtNro)




End Sub



Private Sub EnableEdit(lEdit As Boolean)
lInEdit = lEdit

textnrorden.Enabled = lEdit
Me.txtnroretiibb.Enabled = lEdit
textFecha.Enabled = lEdit

btnaplicar.Enabled = lEdit


cmbIVA.Enabled = lEdit


txtImpuestoOnogravados.Enabled = lEdit
txtnrosucadelanto.Enabled = lEdit
txtnrofacturaadelanto.Enabled = lEdit
txtnetoadelanto.Enabled = lEdit
Listcompbte.Enabled = lEdit

Frame2.Enabled = lEdit
gridrecibo.Enabled = lEdit
cmdborraritem.Enabled = lEdit

Me.BtnConsCheqcartera.Enabled = lEdit


cmdcargarcheque.Enabled = lEdit
btnaplicaiibb.Enabled = lEdit

Me.BtnBanco.Enabled = lEdit

Me.btnpagodemas.Enabled = lEdit


'GridCheques.Enabled = lEdit

cmdborrarcheque.Enabled = lEdit
btnGuardar.Enabled = lEdit

Me.BtnModifNetos.Enabled = lEdit


btncompensaciones.Enabled = lEdit




Me.SSTab1.TabVisible(2) = Not lEdit
Me.SSTab1.TabVisible(1) = Not lEdit

If Id > 0 Then
    cmdeliminar.Enabled = Not lEdit
    cmdreimprimo.Enabled = Not lEdit
Else
    cmdeliminar.Enabled = False
    cmdreimprimo.Enabled = False
End If
cmdnuevo.Enabled = Not lEdit
cmdsalir.Caption = IIf(lEdit, "Cancelar", "Salir")
btnGuardar.Enabled = lEdit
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

sql = "select * from altas_de_datos where id=" & grdbusqueda.TextMatrix(grdbusqueda.Row, 0)

rs.Open sql, conn, adLockOptimistic

If (rs.BOF And rs.EOF) = False Then
    Id = rs!Id
    
    textnrorden.Text = rs!Numero
    
    If Not IsNull(rs!NUMEROIIBB) Then
        Me.txtnroretiibb.Text = rs!NUMEROIIBB
    End If
    
    
    If rs!adelanto = True Then
        Call muestroadelantoSN(True)
        Me.Checkadelanto.Value = 1
        Me.txtimporteapagar.Text = rs!total
        Me.txtnetoadelanto.Text = rs!tgactual
        Me.txtnrosucadelanto.Text = rs!NroSucAdelanto
        Me.txtnrofacturaadelanto.Text = rs!NroFactAdelanto
        Me.txtImpuestoOnogravados.Text = rs!ImpuestosoNGAto
        
        
    Else
        
        Call muestroadelantoSN(False)
        Me.Checkadelanto.Value = 0
        Me.txtimporteapagar.Text = "0.00"
        Me.txtnetoadelanto.Text = "0.00"
        Me.txtnrosucadelanto.Text = "0000"
        Me.txtnrofacturaadelanto.Text = ""
    
    End If
    
    
    textFecha.Text = rs!fecha
    combotipoprov.Text = rs!tipoprove
    Me.txtnombrEPROV.Text = rs!RazonSocial
    Me.lblcodPROV.Caption = rs!Codigo
    
    
    'EtiTotal.Caption = Format(Rs!total, fmtIMPORTE2)
    
    
    lblEfectivo.Caption = Format(rs!efectivo, fmtIMPORTE2)
    lblCheques.Caption = Format(rs!cheques, fmtIMPORTE2)
    lbltotal.Caption = Format(rs!total, fmtIMPORTE2)
    idop = grdbusqueda.TextMatrix(grdbusqueda.Row, 0)
    lblterceros.Caption = Format(rs!chequesterceros, fmtIMPORTE2)
    lblpropios.Caption = Format(rs!chequespropios, fmtIMPORTE2)
    Me.lblbanco.Caption = Format(rs!EntBanco, fmtIMPORTE2)
    
    lblpagodemas.Caption = Format(rs!PDMas, fmtIMPORTE2)
    
    
    lblflato.BorderStyle = rs!flato
    
    
    Me.lblcuitprov.Caption = IIf(IsNull(rs!CUIT) = False, rs!CUIT, "")
    
    
    lblgantotalacumulado.Caption = rs!Tgacumulado
    lblgantotalactual.Caption = rs!tgactual
    lblgantotalretacumulado.Caption = rs!tgretenido
    lblgantotalretenido.Caption = rs!Rg2784
    
    
    lbliibb.Caption = rs!retenibr
    frmCALCULOIIBB.txtnetosiibb.Text = rs!NetoIIBB
    frmCALCULOIIBB.txtcoeficienteiibb.Text = rs!CoefIIBB
    
    
    IDprov = rs.Fields!IDprov
    
        
        
        



End If
rs.Close

sql = "select * from comprobantesxop where idop=" & grdbusqueda.TextMatrix(grdbusqueda.Row, 0)
rs.Open sql, conn, adLockOptimistic
If (rs.BOF And rs.EOF) = False Then
    rs.MoveFirst
    filas = 1
    Do While Not rs.EOF
        
        'gridrecibo.AddItem "" & vbTab & ""
        'gridrecibo.TextMatrix(filas, 0) = Rs!IDCompbte
        'gridrecibo.TextMatrix(filas, 1) = Rs!Fecha
        'gridrecibo.TextMatrix(filas, 2) = Rs!TipoComp
        'gridrecibo.TextMatrix(filas, 3) = Rs!NroCompbte
        ''gridrecibo.TextMatrix(filas, 4) = Rs!Proveedor
        'gridrecibo.TextMatrix(filas, 5) = Format(Rs!Importe, fmtIMPORTE2)
        'gridrecibo.TextMatrix(filas, 7) = Format(Rs!pagado, fmtIMPORTE2)
        
        
        With Listcompbte
            .ListItems.Add
            .ListItems(filas).SubItems(1) = rs.Fields!Idcompbte
            .ListItems(filas).SubItems(2) = rs.Fields!fecha
            .ListItems(filas).SubItems(3) = rs!TipoComp
            .ListItems(filas).SubItems(4) = rs!nrocompbte
            
            .ListItems(filas).SubItems(5) = Format(rs!Importe, fmtIMPORTE2)
            .ListItems(filas).SubItems(7) = Format(rs!pagado, fmtIMPORTE2)
            
            
            .ListItems(filas).SubItems(6) = rs!Importe - rs!pagado
            
            .ListItems(filas).SubItems(6) = Format(.ListItems(filas).SubItems(6), fmtIMPORTE2)
            
            
            
            '.ListItems(filas).SubItems(7) = Format(0, fmtIMPORTE2)
            '.ListItems(filas).SubItems(8) = Format(Rs.Fields!sumnetos, fmtIMPORTE2)
        End With
            
        rs.MoveNext
        filas = filas + 1
    Loop
End If
rs.Close


sql = "select * from chequexreciprov where idop=" & grdbusqueda.TextMatrix(grdbusqueda.Row, 0)
rs.Open sql, conn, adLockOptimistic
If (rs.BOF And rs.EOF) = False Then
    rs.MoveFirst
    filas = 1
    Do While Not rs.EOF
        gridcheques.AddItem "" & vbTab & ""
        gridcheques.TextMatrix(filas, 0) = rs!idcheque
        gridcheques.TextMatrix(filas, 1) = rs!fecha
        gridcheques.TextMatrix(filas, 2) = rs!FechaPagDif
        gridcheques.TextMatrix(filas, 3) = rs!NroCheque
        gridcheques.TextMatrix(filas, 4) = rs!Banco
        gridcheques.TextMatrix(filas, 5) = Format(rs!Importe, fmtIMPORTE2)
        gridcheques.TextMatrix(filas, 6) = rs!Tipo
        gridcheques.TextMatrix(filas, 8) = IIf(IsNull(rs!ctabria), "", rs!ctabria)
        rs.MoveNext
        filas = filas + 1
    Loop
End If
rs.Close


sql = " SELECT OperacionesBancarias.id, OperacionesBancarias.idop, OperacionesBancarias.DepExt, OperacionesBancarias.ImpEfectivo, OperacionesBancarias.IDbco, OperacionesBancarias.IDcta, Bancos.Descripcion, CuentasBancarias.NumeroDeCuenta " & _
       " FROM (OperacionesBancarias INNER JOIN Bancos ON OperacionesBancarias.IDbco = Bancos.Codigo) INNER JOIN CuentasBancarias ON OperacionesBancarias.IDcta = CuentasBancarias.Codigo " & _
       " WHERE (((OperacionesBancarias.idop)= " & grdbusqueda.TextMatrix(grdbusqueda.Row, 0) & " ) AND ((OperacionesBancarias.DepExt)='OP') AND ((OperacionesBancarias.ImpEfectivo)>0)) "


rs.Open sql, conn, adLockOptimistic
If (rs.BOF And rs.EOF) = False Then
    
    idbanco.Caption = rs!IDbco
    idctabanco.Caption = rs!IDcta
    lblnombbanco.Caption = rs!descripcion & " - " & rs!NumeroDeCuenta
    lblbanco.Caption = rs!ImpEfectivo
    
    lblbanco.Caption = Format(Me.lblbanco.Caption, fmtIMPORTE2)
    
    
    
End If
rs.Close



sql = ""
filas = 0

Me.gridrecibo.Enabled = True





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

Private Sub txtimporteapagar_Change()


Call autocalculoadto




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
        'txtnetoadelanto.SetFocus
        
        btnaplicar.SetFocus
        
    Else
        KeyAscii = 0
    End If
 
 



End Sub

Private Sub txtimporteapagar_LostFocus()
 
If IsNumeric(Me.txtimporteapagar.Text) = False Then
    MsgBox "Error de dato"
    txtimporteapagar.SetFocus
Else
    txtimporteapagar.Text = Format(txtimporteapagar.Text, fmtIMPORTE2)
End If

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
            
            If rs.Fields("RETGANSN").Value = True Then
                Me.CheckSNganancias.Value = 0
            Else
                Me.CheckSNganancias.Value = 1
            End If
            
            
            IDprov = rs.Fields("Id").Value
            If Principal.lblflato.BorderStyle = 0 Then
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

Dim acumulado As Double
Dim saldo As Double
Dim saldoAcredor As Double

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim sql As String
Dim comprobante As String

Dim OPSN As Boolean


OPSN = False

saldo = 0
acumulado = 0
saldoAcredor = 0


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
            With Me.gridrecibo
                .Rows = .Rows + 1
                .TextMatrix(.Rows - 1, 0) = 0
                .TextMatrix(.Rows - 1, 1) = rs.Fields!Fechamod
                .TextMatrix(.Rows - 1, 2) = "Saldo Inicial"
                .TextMatrix(.Rows - 1, 3) = "000000"
                .TextMatrix(.Rows - 1, 5) = Format(rs.Fields!saldo, fmtNro)
                
                .TextMatrix(.Rows - 1, 6) = rs.Fields!saldo - rs.Fields!SumaDePagado
                .TextMatrix(.Rows - 1, 6) = Format(.TextMatrix(.Rows - 1, 6), fmtNro)
                
                .TextMatrix(.Rows - 1, 7) = Format(0, fmtNro)
                .TextMatrix(.Rows - 1, 8) = Format(0, fmtNro)
            End With
        End If
        rs.Close
    End If
    
    If OPSN = False Then
        sql = " SELECT SaldosIni.Id, SaldosIni.CP, SaldosIni.Idcp, SaldosIni.cod, SaldosIni.tipo, SaldosIni.fechaalta, SaldosIni.fechamod, SaldosIni.saldo " & _
                " From SaldosIni WHERE (((SaldosIni.CP)='P') AND ((SaldosIni.Idcp)= " & IDprov & " ))   "
        rs.Open sql, conn, adLockOptimistic
        If (rs.EOF And rs.BOF) = False Then
            If rs.Fields!Tipo = "D" Then
                With Me.gridrecibo
                    .Rows = .Rows + 1
                    .TextMatrix(.Rows - 1, 0) = rs.Fields!Id
                    .TextMatrix(.Rows - 1, 1) = rs.Fields!Fechamod
                    .TextMatrix(.Rows - 1, 2) = "Saldo Inicial"
                    .TextMatrix(.Rows - 1, 3) = "000000"
                    .TextMatrix(.Rows - 1, 5) = CDbl(rs.Fields!saldo)
                    .TextMatrix(.Rows - 1, 5) = Format(.TextMatrix(.Rows - 1, 5), fmtNro)
                    .TextMatrix(.Rows - 1, 6) = Format(0, fmtNro)
                    .TextMatrix(.Rows - 1, 7) = Format(0, fmtNro)
                    .TextMatrix(.Rows - 1, 8) = Format(0, fmtNro)
                End With
            End If
        End If
        rs.Close
    End If

    
    'sql = " SELECT ComprobantesXOP.Idcompbte, altas_de_datos.FECHA, altas_de_datos.Idprov, altas_de_datos.TOTAL, Sum(ComprobantesXOP.Pagado) AS SumaDePagado, ComprobantesXOP.TipoComp, altas_de_datos.TIPO, altas_de_datos.NROSUC, altas_de_datos.NUMERO, altas_de_datos.ID " & _
          " FROM altas_de_datos LEFT JOIN ComprobantesXOP ON altas_de_datos.ID = ComprobantesXOP.Idcompbte " & _
          " GROUP BY ComprobantesXOP.Idcompbte, altas_de_datos.FECHA, altas_de_datos.Idprov, altas_de_datos.TOTAL, ComprobantesXOP.TipoComp, altas_de_datos.TIPO, altas_de_datos.NROSUC, altas_de_datos.NUMERO, altas_de_datos.ID " & _
          " Having (((altas_de_datos.IDprov) = " & IDprov & " ) And ((Sum(ComprobantesXOP.Pagado)) Is Null Or (Sum(ComprobantesXOP.Pagado)) < Sum(altas_de_datos.[total])) And ((altas_de_datos.Tipo) = 1 Or (altas_de_datos.Tipo) = 2  )) " & _
          " ORDER BY altas_de_datos.FECHA "
            
            '" Having (((altas_de_datos.IDprov) = " & Idproveedor & " ) And ((Sum(ComprobantesXOP.Pagado)) Is Null Or (Sum(ComprobantesXOP.Pagado)) < Sum(altas_de_datos.[total])) And ((altas_de_datos.Tipo) = 1 Or (altas_de_datos.Tipo) = 2 Or (altas_de_datos.Tipo) = 3)) " & _

    
    
    'sql = " SELECT ComprobantesXOP.Idcompbte, altas_de_datos.FECHA, altas_de_datos.Idprov, altas_de_datos.TOTAL, Sum(ComprobantesXOP.Pagado) AS SumaDePagado, ComprobantesXOP.TipoComp, altas_de_datos.TIPO, altas_de_datos.NROSUC, altas_de_datos.NUMERO, altas_de_datos.ID " & _
          " FROM altas_de_datos LEFT JOIN ComprobantesXOP ON altas_de_datos.ID = ComprobantesXOP.Idcompbte " & _
          " GROUP BY ComprobantesXOP.Idcompbte, altas_de_datos.FECHA, altas_de_datos.Idprov, altas_de_datos.TOTAL, ComprobantesXOP.TipoComp, altas_de_datos.TIPO, altas_de_datos.NROSUC, altas_de_datos.NUMERO, altas_de_datos.ID " & _
          " Having (((altas_de_datos.IDprov) =   " & IDprov & " ) And ((Sum(ComprobantesXOP.pagado)) Is Null Or (Sum(ComprobantesXOP.pagado)) < altas_de_datos.[total]) And ((altas_de_datos.Tipo) = 1 Or (altas_de_datos.Tipo) = 2)) " & _
          " ORDER BY altas_de_datos.FECHA "
    
    
    
    
    
    
    sql = " SELECT ComprobantesXOP.Idcompbte, altas_de_datos.FECHA, altas_de_datos.Idprov, altas_de_datos.TOTAL, Sum(ComprobantesXOP.Pagado) AS SumaDePagado, ComprobantesXOP.TipoComp, altas_de_datos.TIPO, altas_de_datos.NROSUC, altas_de_datos.NUMERO, altas_de_datos.ID, altas_de_datos.NETO, altas_de_datos.NETO2, altas_de_datos.NETO3, [Altas de Datos.neto  ]+[Altas de Datos.neto2  ]+[Altas de Datos.neto3  ] AS Sumnetos " & _
          " FROM altas_de_datos LEFT JOIN ComprobantesXOP ON altas_de_datos.ID = ComprobantesXOP.Idcompbte " & _
          " GROUP BY ComprobantesXOP.Idcompbte, altas_de_datos.FECHA, altas_de_datos.Idprov, altas_de_datos.TOTAL, ComprobantesXOP.TipoComp, altas_de_datos.TIPO, altas_de_datos.NROSUC, altas_de_datos.NUMERO, altas_de_datos.ID, altas_de_datos.NETO, altas_de_datos.NETO2, altas_de_datos.NETO3 " & _
          " Having (((altas_de_datos.IDprov) =   " & IDprov & " ) And ((Sum(ComprobantesXOP.pagado)) Is Null Or (Sum(ComprobantesXOP.pagado)) < altas_de_datos.[total]) And ((altas_de_datos.Tipo) = 1 Or (altas_de_datos.Tipo) = 2)) " & _
          " ORDER BY altas_de_datos.FECHA "
    
    
    rs.Open sql, conn, adLockOptimistic
    
    If (rs.BOF And rs.EOF) = False Then
        With gridrecibo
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
                .Rows = .Rows + 1
                
                .TextMatrix(.Rows - 1, 0) = rs!Id
                .TextMatrix(.Rows - 1, 1) = rs!fecha
                .TextMatrix(.Rows - 1, 2) = comprobante
                .TextMatrix(.Rows - 1, 3) = rs!NroSuc & " - " & rs!Numero
                .TextMatrix(.Rows - 1, 5) = rs.Fields!total
                .TextMatrix(.Rows - 1, 5) = Format(.TextMatrix(.Rows - 1, 5), fmtNro)
                If IsNumeric(rs.Fields!SumaDePagado) Then
                    saldo = rs.Fields!SumaDePagado
                Else
                    saldo = 0
                End If
                .TextMatrix(.Rows - 1, 6) = rs.Fields!total - saldo
                .TextMatrix(.Rows - 1, 6) = Format(.TextMatrix(.Rows - 1, 6), fmtNro)
                .TextMatrix(.Rows - 1, 7) = 0
                .TextMatrix(.Rows - 1, 7) = Format(.TextMatrix(.Rows - 1, 7), fmtNro)
                .TextMatrix(.Rows - 1, 8) = Format(0, fmtNro)
                
                .TextMatrix(.Rows - 1, 9) = rs.Fields!sumnetos
                .TextMatrix(.Rows - 1, 9) = Format(.TextMatrix(.Rows - 1, 9), fmtNro)
                
                
                rs.MoveNext
            Loop
        End With
    End If
    rs.Close


End Sub











Private Sub busquedadeODPAGO()

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim ssql As String

MousePointer = vbHourglass
ssql = ""


grdbusqueda.Rows = 1
If txtbuscofecha <> "" Then
    ssql = ssql & " AND "           ' IIf(Len(ssql) > 0, " AND ", " AND ")
    ssql = ssql & " Fecha =# " & Format(txtbuscofecha.Text, "mm/dd/yyyy") & "#"
End If
    
If Me.txtproveddorbus.Text <> "" Then
    ssql = ssql & " AND "                     'IIf(Len(ssql) > 0, " AND ", "")
    ssql = ssql & " RAZONSOCIAL = '" & Me.txtproveddorbus.Text & "'"
End If
    
If txtbuscoop <> "" Then
    ssql = ssql & " AND "         '    IIf(Len(ssql) > 0, " AND ", "")
    ssql = ssql & " numero ='" & Trim(txtbuscoop.Text) & "'"
End If


ssql = ssql & " AND "
ssql = ssql & " flato = " & Me.lblflato.BorderStyle



ssql = "select * from altas_de_datos where tipo=7 " & IIf(ssql <> "", ssql, "") & _
       " order by fecha,numero "




rs.Open ssql, conn, adLockOptimistic

With rs
    If (.BOF And .EOF) = False Then
        .MoveFirst
        Do While Not .EOF
            grdbusqueda.Rows = grdbusqueda.Rows + 1
            grdbusqueda.TextMatrix(grdbusqueda.Rows - 1, 0) = !Id
            grdbusqueda.TextMatrix(grdbusqueda.Rows - 1, 1) = !fecha
            
            If !Anulado = True Then
                grdbusqueda.TextMatrix(grdbusqueda.Rows - 1, 2) = !RazonSocial & " - Anulado - "
                grdbusqueda.TextMatrix(grdbusqueda.Rows - 1, 3) = !Numero
                grdbusqueda.TextMatrix(grdbusqueda.Rows - 1, 4) = Format(0, fmtIMPORTE2)
            Else
                grdbusqueda.TextMatrix(grdbusqueda.Rows - 1, 2) = !RazonSocial
                grdbusqueda.TextMatrix(grdbusqueda.Rows - 1, 3) = !Numero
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

Dim Fila As Integer

Dim tx As Double

Dim ttal As Double


ttal = 0

If IsNumeric(Me.txtimporteapagar.Text) = True Then
    tx = CDbl(Me.txtimporteapagar.Text)
    With Me.gridrecibo
        Fila = 0
        For Fila = 1 To .Rows - 1
            If IsNumeric(.TextMatrix(Fila, 6)) = True Then
                        
                ttal = ttal + CDbl(.TextMatrix(Fila, 6))
                
                
                If CDbl(.TextMatrix(Fila, 6)) >= tx Then
                    .TextMatrix(Fila, 7) = tx
                    .Row = Fila
                    .Col = 7
                    .CellAlignment = 7
                    .TextMatrix(Fila, 7) = Format(.TextMatrix(Fila, 7), fmtNro)
                    tx = 0
                Else
                    .TextMatrix(Fila, 7) = .TextMatrix(Fila, 6)
                    tx = tx - CDbl(.TextMatrix(Fila, 7))
                    .Row = Fila
                    .Col = 7
                    .CellAlignment = 7
                    .TextMatrix(Fila, 7) = Format(.TextMatrix(Fila, 7), fmtNro)
                End If
            End If
        Next Fila
    End With
    
    'If CDbl(Me.txtimporteapagar.Text) > ttal Then
    '    MsgBox "El total a pagar es mayor a la deuda", vbInformation, "ATENCION"
    '    Exit Sub
    'End If
    
    'Call SumarTotales
    Me.SSTab1.TabVisible(1) = True
    Me.SSTab1.TabEnabled(1) = True
    txtimporteapagar.Enabled = False
    
End If
    

MousePointer = vbNormal

End Sub











Private Sub GetAcumuladoParaRetenciones()

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim sql As String
Dim nAno, nMes As Long
Dim nNeto As Currency
Dim nRg2784 As Currency
Dim nMontoARetenerAhora As Currency

    'Calculo en base a las ordenes de pagos emitidas en el periodo
    'de la orden de pago en curso la retenciones que se hicieron
    
    
    'If CDbl(Me.lblpagodemas.Caption) > 0 Then
    '    nNetoActuales = nNetoActuales + CDbl(Me.lblpagodemas.Caption)
    'End If
    
    
    nAno = Year(Me.textFecha.Text)
    nMes = Month(Me.textFecha.Text)
    nNeto = 0
    nRg2784 = 0
        
    'sql = " SELECT Year([FECHA]) AS Expr1 , altas_de_datos.Idprov, Sum(altas_de_datos.TOTAL) AS SumaDeTOTAL, altas_de_datos.TIPO, Month([FECHA]) AS Expr2, Sum(altas_de_datos.Rg2784) AS SumaDeRg2784 " & _
            " From altas_de_datos " & _
            " GROUP BY Year([FECHA]), altas_de_datos.Idprov, altas_de_datos.TIPO, Month([FECHA]) " & _
            " HAVING (((Year([FECHA]))= " & nAno & " ) AND ((altas_de_datos.TIPO)=7)   AND ((altas_de_datos.Idprov)= " & IDprov & " )    AND ((Month([FECHA]))= " & nMes & "  )) "
    
    
    
    
    
    
    
    
    sql = " SELECT Year([FECHA]) AS Expr1, altas_de_datos.Idprov, altas_de_datos.TIPO, Month([FECHA]) AS Expr2, Sum(altas_de_datos.Rg2784) AS SumaDeRg2784, Sum(altas_de_datos.tgactual) AS SumaDetgactual " & _
          " From altas_de_datos " & _
          " GROUP BY Year([FECHA]), altas_de_datos.Idprov, altas_de_datos.TIPO, Month([FECHA]) " & _
          " HAVING (((Year([FECHA]))= " & nAno & "  ) AND ((altas_de_datos.Idprov)= " & IDprov & " ) AND ((altas_de_datos.TIPO)=7) AND ((Month([FECHA]))= " & nMes & " )) "

    
    
    rs.Open sql, conn, adLockOptimistic
    
    If (rs.BOF And rs.EOF) = False Then
        
        'nNeto = Rs!SumaDeTotal / 1.21
        
        nNeto = rs!SumaDetgactual
        
        
        nRg2784 = rs!SumaDeRg2784
        nMontoARetenerAhora = RetProf2784(nNeto + nNetoActuales) - nRg2784
    Else
        
        nNeto = 0
        nRg2784 = 0
        
        nMontoARetenerAhora = RetProf2784(nNeto + nNetoActuales) - nRg2784
        
        
    End If
    rs.Close
    
    lblgantotalacumulado.Caption = Format(nNeto, fmtNro)
    lblgantotalactual.Caption = Format(nNetoActuales, fmtNro)
    lblgantotalretacumulado.Caption = Format(nRg2784, fmtNro)
    lblgantotalretenido.Caption = Format(nMontoARetenerAhora, fmtNro)
    
    ' suma los netos les reta los 12000 el resultado lo multiplico por 0.02
    ' a eso le resto lo ya retenido
    
    'If CDbl(Me.lblpagodemas.Caption) > 0 And CDbl(Me.lblEfectivo.Caption) < 0 Then
    '    Me.lblpagodemas.Caption = Format(CDbl(Me.lblpagodemas.Caption) - CDbl(Me.lblEfectivo.Caption), fmtIMPORTE2)
    '    Me.lblEfectivo.Caption = Format(0, fmtIMPORTE2)
    'End If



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

If SubTot > 100000 Then          ' 12000 Then
    CURvAL = SubTot - 100000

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
    
    Dim Proveedor, Domic, CUIT, aux, CodProv As String
    Dim ImpFc, ImpCance As Double
    
    Dim salxcomp As Double
    Dim deudor As Double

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
    Printer.Print " Nombre de la empresa ";

    Printer.CurrentX = 15
    Printer.Print "Orden de Pago Nº:  " & Me.textnrorden.Text

    Printer.CurrentY = 1.5
    Printer.CurrentX = 1
    Printer.Print " Direccion";

    Printer.CurrentX = 15
    Printer.Print "Fecha:  " & Me.textFecha.Text

   
    Printer.CurrentX = 1
    Printer.Print Repite("=", 88)


    ' ver tipo de proveedor
    sql = " SELECT  * From Proveedores WHERE  Id = " & IDprov
    
    
    rs.Open sql, conn, adLockOptimistic
    If (rs.BOF And rs.EOF) = False Then
        If Not IsNull(rs!CUIT) Then
            CUIT = rs!CUIT
        End If
        
        If Not IsNull(rs!CUIT) Then
            CUIT = rs!CUIT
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
    Printer.Print "Impte. Cancelado"

    'Printer.CurrentX = 15.5
    'Printer.Print "Saldo"

    Printer.CurrentX = 1
    Printer.Print Repite("- ", 88)

    salxcomp = 0
    
    
    For x = 1 To Me.Listcompbte.ListItems.Count
        If CDbl(Listcompbte.ListItems(x).SubItems(7)) > 0 Then
            Printer.CurrentX = 1
            Printer.Print Listcompbte.ListItems(x).SubItems(2);
            
            Printer.CurrentX = 3.5
            Printer.Print Listcompbte.ListItems(x).SubItems(3) & " " & Listcompbte.ListItems(x).SubItems(4);
            
            aux = Right("00,000.00", Len(Format(Listcompbte.ListItems(x).SubItems(5), "#,##0.00")))
            Printer.CurrentX = 7 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
            Printer.Print Format(Listcompbte.ListItems(x).SubItems(5), "#,##0.00");
            
            aux = Right("00,000.00", Len(Format(Listcompbte.ListItems(x).SubItems(7), "#,##0.00")))
            Printer.CurrentX = 11.5 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
            Printer.Print Format(Listcompbte.ListItems(x).SubItems(7), "#,##0.00")
        End If
    
    Next x

    
    
    If Me.Checkadelanto.Value = 1 Then
        Printer.CurrentX = 1
        Printer.Print "Adelanto de Comprobante " & Me.txtnrosucadelanto.Text & " - " & Me.txtnrofacturaadelanto.Text;
        Printer.CurrentX = 11.5
        Printer.Print Format(Me.txtimporteapagar.Text, fmtIMPORTE2)
        
    End If
    
    
    
    
    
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
    
    
    For x = 1 To Me.gridcheques.Rows - 1
        If Not Me.gridcheques.TextMatrix(x, 3) = "" Then
            
            
                Printer.CurrentX = 1
                Printer.Print Me.gridcheques.TextMatrix(x, 1);
        
                Printer.CurrentX = 3.5
                Printer.Print Me.gridcheques.TextMatrix(x, 2);
            
                Printer.CurrentX = 6
                Printer.Print Me.gridcheques.TextMatrix(x, 3);
            
                Printer.CurrentX = 10.5
                Printer.Print Me.gridcheques.TextMatrix(x, 4);
            
                aux = Right("00,000.00", Len(Format(gridcheques.TextMatrix(x, 5), "#,##0.00")))
                Printer.CurrentX = 14.5 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
                Printer.Print Format(gridcheques.TextMatrix(x, 5), "#,##0.00");
            
                Printer.CurrentX = 17
                Printer.Print Me.gridcheques.TextMatrix(x, 6)
            
        End If
    Next x
    
    
    Printer.Print ""
    Printer.Print ""
    
    Printer.CurrentX = 1
    Printer.Print "Efectivo:";
    aux = Right("000,000.00", Len(Format(Me.lblEfectivo.Caption, "#,##0.00")))
    Printer.CurrentX = 5.5 + Printer.TextWidth("000,000.00") - Printer.TextWidth(aux)
    Printer.Print Format(Me.lblEfectivo.Caption, "#,##0.00")
   
    Printer.CurrentX = 1
    Printer.Print "Debito Bco.:";
    aux = Right("000,000.00", Len(Format(Me.lblbanco.Caption, "#,##0.00")))
    Printer.CurrentX = 5.5 + Printer.TextWidth("000,000.00") - Printer.TextWidth(aux)
    Printer.Print Format(Me.lblbanco.Caption, "#,##0.00")
    
    Printer.CurrentX = 1
    Printer.Print "Retención IIBB:";
    aux = Right("000,000.00", Len(Format(Me.lbliibb.Caption, "#,##0.00")))
    Printer.CurrentX = 5.5 + Printer.TextWidth("000,000.00") - Printer.TextWidth(aux)
    Printer.Print Format(lbliibb.Caption, "#,##0.00")
    
    Printer.CurrentX = 1
    Printer.Print "Retención Ganancias:";
    aux = Right("000,000.00", Len(Format(lblgantotalretenido.Caption, "#,##0.00")))
    Printer.CurrentX = 5.5 + Printer.TextWidth("000,000.00") - Printer.TextWidth(aux)
    Printer.Print Format(lblgantotalretenido.Caption, "#,##0.00")
    
    Printer.CurrentX = 1
    Printer.Print "Cheques:";
    aux = Right("000,000.00", Len(Format(Me.lblCheques.Caption, "#,##0.00")))
    Printer.CurrentX = 5.5 + Printer.TextWidth("000,000.00") - Printer.TextWidth(aux)
    Printer.Print Format(Me.lblCheques.Caption, "#,##0.00")
    
    Printer.CurrentX = 1
    Printer.Print "Total:";
    aux = Right("000,000.00", Len(Format(lbltotal.Caption, "#,##0.00")))
    Printer.CurrentX = 5.5 + Printer.TextWidth("000,000.00") - Printer.TextWidth(aux)
    Printer.Print Format(Me.lbltotal.Caption, "#,##0.00")
    
    
    Printer.CurrentY = Printer.CurrentY + 1.5
    
    If CDbl(Me.lblpagodemas.Caption) > 0 Then
        Printer.CurrentX = 1
        Printer.Print "Pago a cta. de próxima Factura:";
    
        aux = Right("000,000.00", Len(Format(lblpagodemas.Caption, "#,##0.00")))
        Printer.CurrentX = 6.5 + Printer.TextWidth("000,000.00") - Printer.TextWidth(aux)
        Printer.Print Format(Me.lblpagodemas.Caption, "#,##0.00")
    
    End If
    
    

Printer.EndDoc



End Sub






Private Sub NroOrdendeiibb()

If Principal.lblflato.BorderStyle = 0 Then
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












Private Sub txtImpuestoOnogravados_Change()


Call autocalculoadto


End Sub

Private Sub txtImpuestoOnogravados_GotFocus()

    txtImpuestoOnogravados.SelStart = 0
    txtImpuestoOnogravados.SelLength = Len(txtImpuestoOnogravados.Text)




End Sub

Private Sub txtImpuestoOnogravados_KeyPress(KeyAscii As Integer)

    If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then
    
    ElseIf KeyAscii = 13 Then
        KeyAscii = 0
        'Me.Btnconfirmar.SetFocus
        'txtnetoadelanto.SetFocus
        btnaplicar.SetFocus
        
    Else
        KeyAscii = 0
    End If


End Sub

Private Sub txtImpuestoOnogravados_LostFocus()


If IsNumeric(txtImpuestoOnogravados.Text) = False Then
    MsgBox "Error de dato"
    txtImpuestoOnogravados.SetFocus

Else
    txtImpuestoOnogravados.Text = Format(txtImpuestoOnogravados.Text, fmtIMPORTE2)
End If



End Sub

Private Sub txtnetoadelanto_GotFocus()

    txtnetoadelanto.SelStart = 0
    txtnetoadelanto.SelLength = Len(txtnetoadelanto.Text)


End Sub

Private Sub txtnetoadelanto_KeyPress(KeyAscii As Integer)

    If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then
    
    ElseIf KeyAscii = 13 Then
        KeyAscii = 0
        'Me.Btnconfirmar.SetFocus
        
        'txtnrosucadelanto.SetFocus
        
        btnaplicar.SetFocus
        
    Else
        KeyAscii = 0
    End If



End Sub

Private Sub txtnetoadelanto_LostFocus()


If IsNumeric(Me.txtnetoadelanto.Text) = False Then
    MsgBox "Error de dato"
    txtnetoadelanto.SetFocus

Else
    txtnetoadelanto.Text = Format(txtnetoadelanto.Text, fmtIMPORTE2)
End If


End Sub

Private Sub txtnrofacturaadelanto_GotFocus()

    txtnrofacturaadelanto.SelStart = 0
    txtnrofacturaadelanto.SelLength = Len(txtnrofacturaadelanto.Text)


End Sub

Private Sub txtnrofacturaadelanto_KeyPress(KeyAscii As Integer)


If KeyAscii = 13 Then
    KeyAscii = 0
    
    'btnaplicar.SetFocus
    
    txtimporteapagar.SetFocus
    
End If



If InStr("0123456789+ " & Chr(8), Chr(KeyAscii)) = 0 Then KeyAscii = 0



End Sub

Private Sub txtnrofacturaadelanto_LostFocus()


    'Me.txtnrofacturaadelanto.Text = Format(Me.txtnrofacturaadelanto.Text, "00000000")


End Sub

Private Sub txtnroretiibb_LostFocus()

    Me.txtnroretiibb.Text = Format(Me.txtnroretiibb.Text, "00000000")


End Sub


Private Sub ImprimoRetencionIIBB()
    
    Dim rs As New ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim sql As String

    Dim x, i, Cont As Integer
    
    Dim Proveedor, Domic, CUIT, aux, CodProv, IIBB As String
    Dim ImpFc, ImpCance As Double
    
    Dim salxcomp As Double

    

    Printer.FontBold = True
    Printer.PaperSize = vbPRPSA4
    Printer.ScaleMode = vbCentimeters
    Printer.Orientation = 1
    Printer.Font.Underline = False
    Printer.FontName = "Times New Roman"
    Printer.FontSize = 10

    
    Printer.CurrentY = 1
    Printer.CurrentX = 1
    
    'Printer.Print "Botanmol S.A";
    
    Printer.Print " Nombre de la empresa   "
    
    
    Printer.CurrentX = 1
    Printer.Print "Retención  IIBB Buenos Aires Nº:  " & Me.txtnroretiibb.Text
    
    Printer.CurrentX = 15
    Printer.Print "Fecha:  " & textFecha.Text
    
    
    Printer.CurrentX = 1
    Printer.Print "Orden de pago Nro " & Me.textnrorden.Text
    
    
    
    
    
    Printer.CurrentY = 3
    Printer.CurrentX = 1
    
    Printer.Print "Gran Canaria 350  -B1878ECH- Quilmes - Pcia. de Buenos Aires";

    
    Printer.CurrentY = Printer.CurrentY + 0.5
    Printer.CurrentX = 1
    Printer.Print "Cuit:   "
    
    
    Printer.CurrentX = 1
    Printer.Print "Ingresos Brutos:  "

    
    Printer.CurrentX = 1
    Printer.Print "Tel:   "

    
    Printer.CurrentX = 1
    Printer.Print Repite("=", 88)
    
    
    ' ver tipo de proveedor
    sql = " SELECT  * From Proveedores WHERE  Id = " & IDprov
    
    
    rs.Open sql, conn, adLockOptimistic
    If (rs.BOF And rs.EOF) = False Then
        If Not IsNull(rs!CUIT) Then
            CUIT = rs!CUIT
        End If
        
        If Not IsNull(rs!CUIT) Then
            CUIT = rs!CUIT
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
    Printer.Print "C.U.I.T.:  " & CUIT
    
    Printer.CurrentX = 1
    Printer.Print "IIBB:  " & IIBB

    Printer.CurrentY = 7.5
    Printer.CurrentX = 1
    Printer.Print Repite("=", 88)
    
    Printer.Print ""

    '--------------------
    'Detalle de Facturas.
    '--------------------
    Printer.CurrentY = 9

    Printer.CurrentX = 1
    Printer.Print "Fecha";

    Printer.CurrentX = 3.5
    Printer.Print "Factura";

    Printer.CurrentX = 7
    Printer.Print "Importe";

    Printer.CurrentX = 11.5
    Printer.Print "Impte. Cancelado"

    'Printer.CurrentX = 15.5
    'Printer.Print "Saldo"

    Printer.CurrentX = 1
    Printer.Print Repite("- ", 88)
    
    salxcomp = 0
    
    'For x = 1 To Me.gridrecibo.Rows - 1
    '    If Not Me.gridrecibo.TextMatrix(x, 3) = "" Then
    '        If CDbl(Me.gridrecibo.TextMatrix(x, 7)) > 0 Then
    '            Printer.CurrentX = 1
    '            Printer.Print Me.gridrecibo.TextMatrix(x, 1);
            
    '            Printer.CurrentX = 3.5
    '            Printer.Print Me.gridrecibo.TextMatrix(x, 2) & " " & Me.gridrecibo.TextMatrix(x, 3);
            
    '            aux = Right("00,000.00", Len(Format(gridrecibo.TextMatrix(x, 5), "#,##0.00")))
    '            Printer.CurrentX = 7 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
    '            Printer.Print Format(gridrecibo.TextMatrix(x, 5), "#,##0.00");
    '
    '            aux = Right("00,000.00", Len(Format(gridrecibo.TextMatrix(x, 7), "#,##0.00")))
    '            Printer.CurrentX = 11.5 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
    '            Printer.Print Format(gridrecibo.TextMatrix(x, 7), "#,##0.00")
            
                'If IsNumeric(Me.gridrecibo.TextMatrix(X, 6)) = True Then
                '    salxcomp = (CDbl(Me.gridrecibo.TextMatrix(X, 6)) - CDbl(Me.gridrecibo.TextMatrix(X, 7)))
                'Else
                '    salxcomp = 0
                'End If
            
                'Aux = Right("00,000.00", Len(Format(salxcomp, "#,##0.00")))
                'Printer.CurrentX = 15 + Printer.TextWidth("00,000.00") - Printer.TextWidth(Aux)
                'Printer.Print Format(salxcomp, "#,##0.00")
    '        End If
    '    End If
    'Next x
    
    For x = 1 To Me.Listcompbte.ListItems.Count
        If CDbl(Listcompbte.ListItems(x).SubItems(7)) > 0 Then
            Printer.CurrentX = 1
            Printer.Print Listcompbte.ListItems(x).SubItems(2);
            
            Printer.CurrentX = 3.5
            Printer.Print Listcompbte.ListItems(x).SubItems(3) & " " & Listcompbte.ListItems(x).SubItems(4);
            
            aux = Right("00,000.00", Len(Format(Listcompbte.ListItems(x).SubItems(5), "#,##0.00")))
            Printer.CurrentX = 7 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
            Printer.Print Format(Listcompbte.ListItems(x).SubItems(5), "#,##0.00");
            
            aux = Right("00,000.00", Len(Format(Listcompbte.ListItems(x).SubItems(7), "#,##0.00")))
            Printer.CurrentX = 11.5 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
            Printer.Print Format(Listcompbte.ListItems(x).SubItems(7), "#,##0.00")
        End If
    
    Next x
    
    
    Printer.CurrentY = Printer.CurrentY + 0.5
    
    
    
    Printer.CurrentX = 1
    Printer.Print Repite("=", 88)
    
    
    
    For x = 1 To Me.Listcompbte.ListItems.Count
        If CDbl(Listcompbte.ListItems(x).SubItems(7)) > 0 Then
            Printer.CurrentX = 1
            Printer.Print DetalleNC(Listcompbte.ListItems(x).SubItems(1))
        End If
    Next x
    
    
    
    Printer.CurrentY = Printer.CurrentY + 0.3
    
    
    
    Printer.CurrentX = 1
    Printer.Print " Base Retención                                                     Retenido"
    
    Printer.CurrentX = 1
    
    
    If CDbl(frmCALCULOIIBB.txtnetosiibb.Text) > 0 Then
        Printer.Print Format((frmCALCULOIIBB.txtnetosiibb.Text), "#,##0.00");
    Else
        Printer.Print Format((lblsumanetosIIBB.Caption), "#,##0.00");
    End If
    
    
    
    
    
    'If IsNumeric(frmCALCULOIIBB.txtcoeficienteiibb.Text) And CDbl(frmCALCULOIIBB.txtcoeficienteiibb.Text) > 0 Then
    '!coefIIBB = CDbl(frmCALCULOIIBB.txtcoeficienteiibb.Text)
    'Else
    '!coefIIBB = CDbl(Lblvalortasaiibb.Caption)
    'End If
    'If IsNumeric(frmCALCULOIIBB.txtnetosiibb.Text) And CDbl(frmCALCULOIIBB.txtnetosiibb.Text) > 0 Then
    '!NetoIIBB = CDbl(frmCALCULOIIBB.txtnetosiibb.Text)
    'Else
    '!NetoIIBB = CDbl(lblsumanetosIIBB.Caption)
    'End If
        

    
    
    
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
    Printer.Print Me.textFecha.Text & " ,y se incluirá en la declaración mensual " & Mid(textFecha.Text, 4, 2) & " del 20" & Right(textFecha.Text, 2)

    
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
    Dim Proveedor, Domic, CUIT, aux, CodProv, IIBB As String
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
    
    Printer.Print "Nombre de la Empresa "
    
    Printer.CurrentX = 1
    Printer.Print "Retención  Ganancias Nº:  " & "0001" & " - " & Me.textnrorden.Text

    Printer.CurrentY = 1
    Printer.CurrentX = 1
    Printer.Print " Direccion  ";
    
    
    Printer.CurrentX = 15
    Printer.Print "Fecha:  " & textFecha.Text
    
    Printer.CurrentY = 2.5
    Printer.CurrentX = 1
    Printer.Print "Cuit: 00-00000000-0"
    
    Printer.CurrentY = 3
    Printer.CurrentX = 1
    Printer.Print "Ingresos Brutos: 00-00000000-0"

    Printer.CurrentY = 3.5
    Printer.CurrentX = 1
    Printer.Print "Tel:  "

    Printer.CurrentY = 4
    Printer.CurrentX = 1
    Printer.Print Repite("=", 88)
    
    ' ver tipo de proveedor
    sql = " SELECT  * From Proveedores WHERE  Id = " & IDprov
    
    rs.Open sql, conn, adLockOptimistic
    If (rs.BOF And rs.EOF) = False Then
        If Not IsNull(rs!CUIT) Then
            CUIT = rs!CUIT
        End If
        
        If Not IsNull(rs!CUIT) Then
            CUIT = rs!CUIT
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
    Printer.Print "C.U.I.T.:  " & CUIT
    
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
    
    'For x = 1 To Me.gridrecibo.Rows - 1
    '    If Not Me.gridrecibo.TextMatrix(x, 3) = "" Then
    '        If CDbl(Me.gridrecibo.TextMatrix(x, 7)) > 0 Then
    '            Printer.CurrentX = 1
    '            Printer.Print Me.gridrecibo.TextMatrix(x, 1);
                
    '            Printer.CurrentX = 3.5
    '            Printer.Print Me.gridrecibo.TextMatrix(x, 2) & " " & Me.gridrecibo.TextMatrix(x, 3);
            
    '            aux = Right("00,000.00", Len(Format(gridrecibo.TextMatrix(x, 5), "#,##0.00")))
    '            Printer.CurrentX = 7 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
    '            Printer.Print Format(gridrecibo.TextMatrix(x, 5), "#,##0.00");
            
    '            aux = Right("00,000.00", Len(Format(gridrecibo.TextMatrix(x, 7), "#,##0.00")))
    '            Printer.CurrentX = 11.5 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
    '            Printer.Print Format(gridrecibo.TextMatrix(x, 7), "#,##0.00")
            
                
                'If IsNumeric(Me.gridrecibo.TextMatrix(X, 6)) = True Then
                '    salxcomp = (CDbl(Me.gridrecibo.TextMatrix(X, 6)) - CDbl(Me.gridrecibo.TextMatrix(X, 7)))
                'Else
                '    salxcomp = 0
                'End If
            
                'Aux = Right("00,000.00", Len(Format(salxcomp, "#,##0.00")))
                'Printer.CurrentX = 15 + Printer.TextWidth("00,000.00") - Printer.TextWidth(Aux)
                'Printer.Print Format(salxcomp, "#,##0.00")
    '        End If
    '    End If
    'Next x
    
    
    For x = 1 To Me.Listcompbte.ListItems.Count
        If CDbl(Listcompbte.ListItems(x).SubItems(7)) > 0 Then
            Printer.CurrentX = 1
            Printer.Print Listcompbte.ListItems(x).SubItems(2);
            
            Printer.CurrentX = 3.5
            Printer.Print Listcompbte.ListItems(x).SubItems(3) & " " & Listcompbte.ListItems(x).SubItems(4);
            
            aux = Right("00,000.00", Len(Format(Listcompbte.ListItems(x).SubItems(5), "#,##0.00")))
            Printer.CurrentX = 7 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
            Printer.Print Format(Listcompbte.ListItems(x).SubItems(5), "#,##0.00");
            
            aux = Right("00,000.00", Len(Format(Listcompbte.ListItems(x).SubItems(7), "#,##0.00")))
            Printer.CurrentX = 11.5 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
            Printer.Print Format(Listcompbte.ListItems(x).SubItems(7), "#,##0.00")
        End If
    
    Next x

    
    
    If Me.Checkadelanto.Value = 1 Then
        Printer.CurrentX = 1
        Printer.Print "Adelanto de Comprobante " & Me.txtnrosucadelanto.Text & " - " & Me.txtnrofacturaadelanto.Text;
        Printer.CurrentX = 11.5
        Printer.Print Format(Me.txtimporteapagar.Text, fmtIMPORTE2)
        
    End If

    
    
    
    
    
    
    
    
    
    
    
    Printer.CurrentY = Printer.CurrentY + 0.5
    Printer.CurrentX = 1
    Printer.Print Repite("=", 88)
    
    
    
    For x = 1 To Me.Listcompbte.ListItems.Count
        If CDbl(Listcompbte.ListItems(x).SubItems(7)) > 0 Then
            Printer.CurrentX = 1
            Printer.Print DetalleNC(Listcompbte.ListItems(x).SubItems(1))
        End If
    Next x
    
    
    
    
    Printer.CurrentY = Printer.CurrentY + 0.3
    

    Printer.CurrentX = 1
    Printer.Print " Base Retención                                                     Retenido"
    
    Printer.CurrentX = 1
    
    If CDbl(Me.lblgantotalacumulado.Caption) > 0 Then
        Printer.Print Format((CDbl(lblgantotalactual.Caption)), "#,##0.00");
    Else
        Printer.Print Format((CDbl(lblgantotalactual.Caption)) - 100000, "#,##0.00");
    End If
    
    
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
    Printer.Print textFecha.Text & " ,y se incluirá en la declaración mensual " & Mid(textFecha.Text, 4, 2) & " del 20" & Right(textFecha.Text, 2)

    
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

If Principal.lblflato.BorderStyle = 0 Then
    sql = "select nrofact from nrofact where tipo=130"
    rs.Open sql, conn, adOpenDynamic, adLockOptimistic
    If (rs.BOF And rs.EOF) = False Then
        rs!Nrofact = rs!Nrofact + 1
        rs.Update
    End If
    rs.Close
End If

End Sub





Private Sub reteIIBBOP()




If CDbl(txttotalapagarop.Text) > 200 Then
    
    'saldosiva = CDbl(lbltotal.Caption) / Iva
    saldosiva = nNetoActuales
    tasaret = (Lblvalortasaiibb.Caption / 100)
    lbliibb.Caption = saldosiva * tasaret
    lbliibb.Caption = Format(lbliibb.Caption, fmtNro)

Else
    lbliibb.Caption = Format(0, fmtNro)
End If

End Sub










Private Sub maximoapagar()

Dim i As Integer
EtiTotal.Caption = 0
For i = 1 To Me.gridrecibo.Rows - 1
    If IsNumeric(Me.gridrecibo.TextMatrix(i, 6)) Then
        Me.EtiTotal.Caption = CDbl(Me.EtiTotal.Caption) + CDbl(Me.gridrecibo.TextMatrix(i, 6))
    End If
Next i


EtiTotal.Caption = Format(EtiTotal.Caption, fmtNro)



End Sub













Public Sub ConfigurarDebitoGasto(ByVal confirmado As Boolean, ByVal fecha As Date, _
    ByVal referencia As String, ByVal observacion As String)
    debitoGasto = confirmado
    fechaDebito = fecha
    referenciaDebito = referencia
    observacionDebito = observacion
End Sub

Private Sub RegistrarDebitoGasto(ByVal idOrden As Long)
    Dim cmd As ADODB.Command
    Set cmd = New ADODB.Command
    Set cmd.ActiveConnection = conn
    cmd.CommandType = adCmdStoredProc
    cmd.CommandText = "dbo.sp_Bancos_RegistrarDebitoGasto"
    cmd.Parameters.Append cmd.CreateParameter("@Orden", adInteger, adParamInput, , idOrden)
    cmd.Parameters.Append cmd.CreateParameter("@Banco", adInteger, adParamInput, , CLng(idbanco.Caption))
    cmd.Parameters.Append cmd.CreateParameter("@Cuenta", adInteger, adParamInput, , CLng(idctabanco.Caption))
    cmd.Parameters.Append cmd.CreateParameter("@Flato", adInteger, adParamInput, , CLng(lblflato.BorderStyle))
    cmd.Parameters.Append cmd.CreateParameter("@Fecha", adDBDate, adParamInput, , fechaDebito)
    cmd.Parameters.Append cmd.CreateParameter("@Importe", adCurrency, adParamInput, , CCur(lblbanco.Caption))
    cmd.Parameters.Append cmd.CreateParameter("@Referencia", adVarWChar, adParamInput, 100, referenciaDebito)
    cmd.Parameters.Append cmd.CreateParameter("@Observacion", adVarWChar, adParamInput, 250, observacionDebito)
    cmd.Execute , , adExecuteNoRecords
End Sub

Private Sub OPbancoOP(ByVal idrc As Long)

Dim i As Integer
Dim sql As String

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset


If lModificacion = True Then
    sql = " Delete From OperacionesBancarias WHERE  OperacionesBancarias.idop = " & idrc & _
          " AND  OperacionesBancarias.DepExt='OP' "
    
    conn.Execute (sql)
    
End If

sql = " select * from OperacionesBancarias "

rs.Open sql, conn, adOpenDynamic, adLockOptimistic

With rs
    .AddNew
        .Fields!idop = idrc
        .Fields!DepExt = "OP"
        .Fields!FechaOperacion = textFecha.Text
        .Fields!ImpEfectivo = CDbl(Me.lblbanco.Caption)
        .Fields!IDbco = Me.idbanco.Caption
        .Fields!IDcta = Me.idctabanco.Caption
    .Update
End With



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
        .ColumnHeaders.Add , , "Fecha", 1300
        .ColumnHeaders.Add , , "Doc.", 1000 ', lvwColumnLeft
        .ColumnHeaders.Add , , "Nro.", 1700 ', lvwColumnRight
        .ColumnHeaders.Add , , "Importe", 1400, lvwColumnRight
        .ColumnHeaders.Add , , "Deuda", 1400, lvwColumnRight
        .ColumnHeaders.Add , , "Pagado", 1400, lvwColumnRight
        .ColumnHeaders.Add , , "Suma Netos", 1400, lvwColumnRight
        .ColumnHeaders.Add , , "Ex_NoGrav", 1400, lvwColumnRight
    End With

End Sub








Private Sub cargafcpagototallist()

Dim acumulado As Double
Dim saldo As Double
Dim saldoAcredor As Double

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim sql As String
Dim comprobante As String

Dim OPSN As Boolean


OPSN = False

saldo = 0
acumulado = 0
saldoAcredor = 0


indice = 1
    
    
sql = " SELECT altas_de_datos.ID, altas_de_datos.FECHA, altas_de_datos.Idprov, altas_de_datos.TOTAL " & _
      " ,Sum(ComprobantesXOP.Pagado) AS SumaDePagado, ComprobantesXOP.TipoComp, altas_de_datos.TIPO, altas_de_datos.NROSUC " & _
      " ,altas_de_datos.NUMERO, altas_de_datos.NETO, altas_de_datos.NETO2, altas_de_datos.NETO3 " & _
      " ,altas_de_datos.neto + altas_de_datos.neto2 + altas_de_datos.neto3  AS Sumnetos, altas_de_datos.FLATO " & _
      " FROM altas_de_datos " & _
      " LEFT JOIN ComprobantesXOP ON altas_de_datos.ID = ComprobantesXOP.Idcompbte " & _
      " GROUP BY altas_de_datos.ID, altas_de_datos.FECHA, altas_de_datos.Idprov, altas_de_datos.TOTAL " & _
      " ,ComprobantesXOP.TipoComp, altas_de_datos.TIPO, altas_de_datos.NROSUC, altas_de_datos.NUMERO " & _
      " ,altas_de_datos.NETO, altas_de_datos.NETO2, altas_de_datos.NETO3, altas_de_datos.FLATO, altas_de_datos.GOC " & _
      " Having (((altas_de_datos.IDprov) = " & IDprov & " ) " & _
      " AND ((Sum(ComprobantesXOP.pagado)) Is Null Or (Sum(ComprobantesXOP.pagado)) < altas_de_datos.[total]) " & _
      " AND ((altas_de_datos.Tipo) = 1 Or (altas_de_datos.Tipo) = 2 Or (altas_de_datos.Tipo) = 4 Or (altas_de_datos.Tipo) = 5 Or (altas_de_datos.Tipo = 6 And altas_de_datos.GOC = 'Gasto bancario')) " & _
      " AND ((altas_de_datos.FLATO) = " & Me.lblflato.BorderStyle & " )) " & _
      " ORDER BY altas_de_datos.FECHA "
    
    
    
    
    rs.Open sql, conn, adLockOptimistic
    
    If (rs.BOF And rs.EOF) = False Then
        rs.MoveFirst
        Do While Not rs.EOF
            If rs!Tipo = 1 Then
                comprobante = "FC"
            ElseIf rs!Tipo = 2 Then
                comprobante = "ND"
            ElseIf rs!Tipo = 6 Then
                comprobante = "Extracto"
            ElseIf rs!Tipo = 7 Then
                comprobante = "RC"
            ElseIf rs!Tipo = 3 Then
                comprobante = "NC"
            End If
            
            With Listcompbte
                .ListItems.Add
                .ListItems(indice).SubItems(1) = rs.Fields!Id
                .ListItems(indice).SubItems(2) = rs.Fields!fecha
                .ListItems(indice).SubItems(3) = comprobante
                .ListItems(indice).SubItems(4) = rs!NroSuc & " - " & rs!Numero
                .ListItems(indice).SubItems(5) = Format(rs.Fields!total, fmtNro)
                
                If IsNumeric(rs.Fields!SumaDePagado) Then
                    saldo = rs.Fields!SumaDePagado
                Else
                    saldo = 0
                End If
                
                .ListItems(indice).SubItems(6) = Format(rs.Fields!total - saldo, fmtIMPORTE2)
                .ListItems(indice).SubItems(7) = Format(0, fmtIMPORTE2)
                .ListItems(indice).SubItems(8) = Format(rs.Fields!sumnetos - SumeNetoNC(rs.Fields!Id), fmtIMPORTE2)
            
            
            End With
            
            indice = indice + 1
            
            rs.MoveNext
        Loop
    End If
    rs.Close


End Sub













Private Sub marcaFCOP()

Dim i As Integer


nNetoActuales = 0

txtimporteapagar.Text = Format(0, fmtIMPORTE2)



For i = 1 To Me.Listcompbte.ListItems.Count
    If Me.Listcompbte.ListItems(i).Checked = True Then
        If Not CDbl(Listcompbte.ListItems(i).SubItems(7)) > 0 Then
            Listcompbte.ListItems(i).SubItems(7) = Format(Listcompbte.ListItems(i).ListSubItems(6), fmtIMPORTE2)
        End If
    Else
        Listcompbte.ListItems(i).SubItems(7) = Format(0, fmtIMPORTE2)
    End If
Next i




For i = 1 To Me.Listcompbte.ListItems.Count
    If Me.Listcompbte.ListItems(i).Checked = True Then
        txtimporteapagar.Text = CDbl(txtimporteapagar.Text) + CDbl(Listcompbte.ListItems(i).ListSubItems(7).Text)
        nNetoActuales = nNetoActuales + Listcompbte.ListItems(i).ListSubItems(8)
    End If
Next i



Me.lblsumanetosIIBB.Caption = Format(nNetoActuales, fmtIMPORTE2)


'textacobrar.Text = Format(textacobrar.Text, fmtIMPORTE2)

txtimporteapagar.Text = Format(txtimporteapagar.Text, fmtIMPORTE2)


Me.txttotalapagarop.Text = Format(txtimporteapagar.Text, fmtIMPORTE2)


If CDbl(txttotalapagarop.Text) > 0 Then
    BtnSiguiente.Enabled = True
    BtnSiguiente.SetFocus
Else
    BtnSiguiente.Enabled = False

End If

End Sub












Private Sub ComprobantesXOPListFC(Id As Long)

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim sql As String
Dim i As Integer



If lModificacion = True Then
    sql = "delete from comprobantesxOP where idop=" & Id
    conn.Execute (sql)
    sql = "select * from comprobantesxOP  "
    rs.Open sql, conn, adOpenDynamic, adLockOptimistic
Else
    sql = "select * from comprobantesxOP "
    rs.Open sql, conn, adOpenDynamic, adLockOptimistic
End If


For i = 1 To Me.Listcompbte.ListItems.Count
    If Me.Listcompbte.ListItems(i).Checked = True Then
        'txtimporteapagar.Text = CDbl(txtimporteapagar.Text) + CDbl(Listcompbte.ListItems(i).ListSubItems(7).Text)
        'nNetoActuales = nNetoActuales + Listcompbte.ListItems(i).ListSubItems(8)
        rs.AddNew
            rs!idop = Id
            rs!Idproveedor = IDprov
            rs!Idcompbte = Listcompbte.ListItems(i).ListSubItems(1).Text
            rs!fecha = Listcompbte.ListItems(i).ListSubItems(2).Text
            rs!TipoComp = Listcompbte.ListItems(i).ListSubItems(3).Text
            rs!nrocompbte = Listcompbte.ListItems(i).ListSubItems(4).Text
            'Rs!Proveedor = gridrecibo.TextMatrix(i, 4)
            
            rs!Importe = CDbl(Listcompbte.ListItems(i).ListSubItems(5).Text)
            rs!pagado = CDbl(Listcompbte.ListItems(i).ListSubItems(7).Text)
            'Rs!Tipo = gridrecibo.TextMatrix(i, 8)
            rs!nroop = textnrorden.Text
        rs.Update
    End If
Next i

rs.Close


End Sub

























Private Sub txtnrosucadelanto_GotFocus()


    txtnrosucadelanto.SelStart = 0
    txtnrosucadelanto.SelLength = Len(txtnrosucadelanto.Text)



End Sub

Private Sub txtnrosucadelanto_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
    KeyAscii = 0
    Me.txtnrofacturaadelanto.SetFocus
    
End If
    


If InStr("0123456789" & Chr(8), Chr(KeyAscii)) = 0 Then KeyAscii = 0

End Sub

Private Sub txtnrosucadelanto_LostFocus()


Me.txtnrosucadelanto.Text = Format(Me.txtnrosucadelanto.Text, "0000")



End Sub









Private Function validoadelanto() As Boolean
    
    validoadelanto = False
    
    If CDbl(txtimporteapagar.Text) <= 0 Then
        'validoadelanto = True
        btnGuardar.Enabled = False
    Else
        btnGuardar.Enabled = True
    End If
    
 '   If CDbl(txtimporteapagar.Text) < CDbl(Me.txtnetoadelanto.Text) Then
 '   validoadelanto = True
 '   End If
    
    
    If Me.CheckSNganancias.Value = 0 Then
        If CDbl(Me.txtnetoadelanto.Text) <= 0 Then
            validoadelanto = True
        End If
    End If
    
    
    If Len(Trim$(txtnombrEPROV.Text)) = 0 Then
        validoadelanto = True
    End If
    
    If Len(Trim$(Me.txtnrofacturaadelanto.Text)) = 0 Then
        validoadelanto = True
    End If
    
    
    
    
    
End Function




Private Function muestroadelantoSN(SN As Boolean)

btnaplicar.Visible = SN
txtimporteapagar.Visible = SN
Label17.Visible = SN
Label24.Visible = SN
Label25.Visible = SN
txtnetoadelanto.Visible = SN
txtnrosucadelanto.Visible = SN
txtnrofacturaadelanto.Visible = SN
'cmbiva.Visible = SN
'Label26.Visible = SN
'txtImpuestoOnogravados.Visible = SN





btnaplicar.Caption = "Aplicar el pago a los comprobantes"







End Function








Private Function ComboIva()

Me.cmbIVA.Clear
Me.cmbIVA.AddItem "21"
Me.cmbIVA.AddItem "10.5"
Me.cmbIVA.AddItem "27"

Me.cmbIVA.Text = "21"


End Function




Private Function autocalculoadto()


'Dim tiva As Double

'tiva = (CDbl(Me.cmbiva.Text) / 100) + 1

'If IsNumeric(Me.txtimporteapagar.Text) Then
'    Me.txtnetoadelanto.Text = Format((CDbl(Me.txtimporteapagar.Text) - CDbl(Me.txtImpuestoOnogravados) / tiva), fmtIMPORTE2)
'End If



End Function



Private Function enableadelantoSN(SN As Boolean)

txtimporteapagar.Enabled = SN
txtnetoadelanto.Enabled = SN
txtnrosucadelanto.Enabled = SN
txtnrofacturaadelanto.Enabled = SN
cmbIVA.Enabled = SN
txtImpuestoOnogravados.Enabled = SN

End Function




Private Function tieneparacompensar(Id As Long) As Boolean

Dim indice As Integer
Dim sql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset
    
tieneparacompensar = False

sql = " SELECT altas_de_datos.FECHA, altas_de_datos.Idprov, altas_de_datos.TOTAL, Sum(ComprobantesXOP.Pagado) AS SumaDePagado " & _
 " ,altas_de_datos.TIPO " & _
 " ,altas_de_datos.NROSUC " & _
 " ,altas_de_datos.NUMERO " & _
 " ,ComprobantesXOP.IDOP " & _
 " ,altas_de_datos.adelanto " & _
 " ,altas_de_datos.Anulado " & _
 " ,altas_de_datos.ID " & _
 " ,altas_de_datos.FLATO " & _
 " From altas_de_datos " & _
 " LEFT JOIN ComprobantesXOP ON altas_de_datos.ID = ComprobantesXOP.IDOP " & _
 " GROUP BY altas_de_datos.FECHA, altas_de_datos.Idprov, altas_de_datos.TOTAL, altas_de_datos.TIPO, altas_de_datos.NROSUC " & _
 " ,altas_de_datos.NUMERO, ComprobantesXOP.IDOP " & _
 " ,altas_de_datos.adelanto " & _
 " ,altas_de_datos.Anulado " & _
 " ,altas_de_datos.ID " & _
 " ,altas_de_datos.FLATO " & _
 " Having " & _
 " altas_de_datos.IDprov = " & Id & _
 " AND altas_de_datos.total <> 0 " & _
 " AND altas_de_datos.Anulado  = 0 " & _
 " AND (altas_de_datos.TIPO in (3,7)  OR  altas_de_datos.adelanto = 1) " & _
 " AND ( Sum(ComprobantesXOP.pagado) < altas_de_datos.total OR Sum(ComprobantesXOP.pagado) Is Null) " & _
 " AND altas_de_datos.FLATO = " & Me.lblflato.BorderStyle


rs.Open sql, conn, adLockOptimistic

If (rs.BOF And rs.EOF) = False Then
    indice = 1
    Do While Not rs.EOF
        If rs!IDprov = Id Then
            indice = indice + 1
        End If
        rs.MoveNext
    Loop
End If

rs.Close

If indice > 1 Then
    tieneparacompensar = True
Else
    tieneparacompensar = False
End If





End Function






















Private Function SumeNetoNC(Id As Long) As Double



Dim sql As String

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset
    

Dim Svalor As Double

Svalor = 0


sql = "  SELECT ImputacionNCPagos.Id, ImputacionNCPagos.IdOP, ImputacionNCPagos.IdNC, ImputacionNCPagos.NetoOP, ImputacionNCPagos.NetoNC " & _
      " From ImputacionNCPagos " & _
      " WHERE (((ImputacionNCPagos.IdOP)= " & Id & " )) "

rs.Open sql, conn, adLockOptimistic
If (rs.BOF And rs.EOF) = False Then
    Do While Not rs.EOF
        Svalor = Svalor + rs.Fields!NetoNC
        rs.MoveNext
    Loop
End If
rs.Close


SumeNetoNC = Svalor


End Function




Private Function DetalleNC(Id As Long) As String



Dim sql As String

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset
    

Dim ssneto As Double

Dim DetalleNroNC As String




sql = " SELECT altas_de_datos.FECHA, altas_de_datos.NROSUC, altas_de_datos.NUMERO, altas_de_datos.TIPO, ImputacionNCPagos.IdOP, altas_de_datos.NETO, altas_de_datos.NETO2, altas_de_datos.NETO3, altas_de_datos.NETO4 " & _
      " FROM ImputacionNCPagos INNER JOIN altas_de_datos ON ImputacionNCPagos.IdNC = altas_de_datos.ID " & _
      " WHERE (((ImputacionNCPagos.IdOP)= " & Id & " ))"

rs.Open sql, conn, adLockOptimistic

If (rs.BOF And rs.EOF) = False Then
    ssneto = rs.Fields!neto + rs.Fields!neto2 + rs.Fields!neto3 + rs.Fields!NETO4
    DetalleNroNC = "NC  " & rs.Fields!fecha & "   " & rs.Fields!NroSuc & " - " & rs.Fields!Numero & "....   - " & Format(ssneto, fmtIMPORTE2)
End If

rs.Close




DetalleNC = DetalleNroNC


End Function





Private Function Nrodepagoactual() As String


Dim sql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset
    


If lblflato.BorderStyle = 1 Then
    sql = " SELECT * From Nrofact WHERE  Nrofact.Tipo=16 "
Else
    sql = "select nrofact from nrofact where tipo=15"
End If
 
rs.Open sql, conn, adLockOptimistic
If (rs.BOF And rs.EOF) = False Then
    Nrodepagoactual = Format(rs!Nrofact, "00000000")
End If

rs.Close




End Function


Private Function NrodeIIBBactual()


If lblflato.BorderStyle = 0 Then
    
    If CDbl(Me.lbliibb.Caption) > 0 Then
        
        Dim sql As String
        Dim rs As New ADODB.Recordset
        Set rs = New ADODB.Recordset
    
        sql = "select nrofact from nrofact where tipo= 23"
        rs.Open sql, conn, adLockOptimistic
        If (rs.BOF And rs.EOF) = False Then
            Me.txtnroretiibb.Text = Format(rs!Nrofact, "00000000")
            NrodeIIBBactual = Format(rs!Nrofact, "00000000")
        End If
        rs.Close

    Else
        Me.txtnroretiibb.Text = "00000000"
        NrodeIIBBactual = "00000000"
    End If
Else
    Me.txtnroretiibb.Text = "00000000"
    NrodeIIBBactual = "00000000"
End If







End Function






Private Sub lblflato_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)
lblflato.Caption = "*"
End Sub




Private Sub Form_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)
lblflato.Caption = ""
End Sub









Private Sub GrabarOP_OLD()
 
Dim i As Integer
Dim Id As Long
Dim total, Tot As Currency
Dim sql As String


Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset


If lModificacion Then
    sql = "select * from altas_de_datos where id= " & Id
    rs.Open sql, conn, adOpenDynamic, adLockOptimistic

Else
    sql = "select * from altas_de_datos "
    rs.Open sql, conn, adOpenDynamic, adLockOptimistic
    rs.AddNew
End If


' ////////////////////////////////////////////////////////////////
For i = 1 To gridrecibo.Rows - 1
    If gridrecibo.TextMatrix(i, 2) <> "" Then
        'total = total + IIf((gridrecibo.TextMatrix(i, 7) = 1 Or gridrecibo.TextMatrix(i, 7) = 2), CCur(gridrecibo.TextMatrix(i, 5)), CCur(gridrecibo.TextMatrix(i, 5)) * -1)
        total = total + CCur(gridrecibo.TextMatrix(i, 7))
    End If
Next

    'If total > Val(str(Me.txtadelanto.Text)) Then
    '        restaadelanto = Val(str(Me.txtadelanto.Text))
    '        tot = total - Me.txtadelanto
    'Else
    '        restaadelanto = total
    '        tot = 0
    'End If
    
' ////////////////////////////////////////////////////////////
    
If CDbl(Me.txtimporteapagar.Text) > 0 Then
    With rs
        Id = rs!Id
        
        !flato = lblflato.BorderStyle
        
        !fecha = textFecha.Text
        !Numero = Nrodepagoactual        'textnrorden.Text
        
        !NUMEROIIBB = NrodeIIBBactual         ' txtnroretiibb.Text
        
        
        If Me.Checkadelanto.Value = 1 Then
            !adelanto = True
            !NroSucAdelanto = txtnrosucadelanto.Text
            !NroFactAdelanto = Me.txtnrofacturaadelanto.Text
            !ImpuestosoNGAto = Me.txtImpuestoOnogravados.Text
        
        End If
        
        
        
        
        !Compbte = "Orden de Pago"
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
            !CUIT = lblcuitprov.Caption
        End If
        
   
        !IMPRECI = 0 'tot
        !Tipo = 7
        !efectivo = lblEfectivo.Caption
        !cheques = lblCheques.Caption
        !chequespropios = lblpropios.Caption
        !chequesterceros = lblterceros.Caption
        !retenibr = Me.lbliibb.Caption
        !Rg2784 = Me.lblgantotalretenido.Caption
        !EntBanco = Me.lblbanco.Caption
        
        
        !PDMas = Me.lblpagodemas.Caption
        
        If IsNumeric(frmCALCULOIIBB.txtcoeficienteiibb.Text) And CDbl(frmCALCULOIIBB.txtcoeficienteiibb.Text) > 0 Then
            !CoefIIBB = CDbl(frmCALCULOIIBB.txtcoeficienteiibb.Text)
        
        Else
            
            !CoefIIBB = CDbl(Lblvalortasaiibb.Caption)
            
        
        End If
        
        
        
        
        If IsNumeric(frmCALCULOIIBB.txtnetosiibb.Text) And CDbl(frmCALCULOIIBB.txtnetosiibb.Text) > 0 Then
            !NetoIIBB = CDbl(frmCALCULOIIBB.txtnetosiibb.Text)
        Else
            !NetoIIBB = CDbl(lblsumanetosIIBB.Caption)
        End If
        
        
        !Tgacumulado = CDbl(Me.lblgantotalacumulado.Caption)
        !tgactual = CDbl(Me.lblgantotalactual.Caption)
        !tgretenido = CDbl(Me.lblgantotalretacumulado.Caption)
        
        
        .Update
        .Close
    End With
       
       
       
    'Call ComprobantesXOP(id)
    
    Call ComprobantesXOPListFC(Id)
    
    Call Grabocheques(Id)
    Call OperacionesBancarias(Id)
    Call ActualizoSaldoComprobantes
    
    
    
    
    If CLng(idbanco.Caption) > 0 Then
        If debitoGasto Then
            RegistrarDebitoGasto Id
        Else
            OPbancoOP Id
        End If
    End If

    
    
    
    
    
    
    
    Call ProximoNroCompbte
    
    If CDbl(Me.txtnroretiibb.Text) > 0 Then
        Call ProximoNroIIBB
    End If

End If



End Sub










