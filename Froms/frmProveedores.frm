VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmProveedores 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Ficha de Proveedores"
   ClientHeight    =   7995
   ClientLeft      =   3090
   ClientTop       =   2430
   ClientWidth     =   12315
   Icon            =   "frmProveedores.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7995
   ScaleWidth      =   12315
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame3 
      Height          =   1005
      Left            =   120
      TabIndex        =   82
      Top             =   6480
      Width           =   11850
      Begin VB.CommandButton btnCancelar 
         Cancel          =   -1  'True
         Caption         =   "Cerrar"
         Height          =   840
         Left            =   10920
         Picture         =   "frmProveedores.frx":0442
         Style           =   1  'Graphical
         TabIndex        =   95
         Top             =   120
         Width           =   870
      End
      Begin VB.CommandButton btnGuardar 
         Caption         =   "Guardar"
         Height          =   840
         Left            =   9960
         Picture         =   "frmProveedores.frx":058C
         Style           =   1  'Graphical
         TabIndex        =   94
         Top             =   120
         Width           =   870
      End
      Begin VB.CommandButton btnModificacion 
         Caption         =   "Modificar"
         Height          =   840
         Left            =   8040
         Picture         =   "frmProveedores.frx":06D6
         Style           =   1  'Graphical
         TabIndex        =   93
         Top             =   120
         Width           =   870
      End
      Begin VB.CommandButton btnBaja 
         Caption         =   "Eliminar"
         Height          =   840
         Left            =   9000
         Picture         =   "frmProveedores.frx":0820
         Style           =   1  'Graphical
         TabIndex        =   92
         Top             =   120
         Width           =   870
      End
      Begin VB.CommandButton btnAlta 
         Caption         =   "Alta"
         Height          =   840
         Left            =   7080
         Picture         =   "frmProveedores.frx":096A
         Style           =   1  'Graphical
         TabIndex        =   91
         Top             =   120
         Width           =   870
      End
      Begin VB.Frame Framecomandos 
         Height          =   495
         Left            =   120
         TabIndex        =   86
         Top             =   240
         Width           =   1935
         Begin VB.CommandButton MOVERS 
            Height          =   315
            Index           =   1
            Left            =   480
            Picture         =   "frmProveedores.frx":0EF4
            Style           =   1  'Graphical
            TabIndex        =   90
            ToolTipText     =   "Anterior registro"
            Top             =   130
            Width           =   435
         End
         Begin VB.CommandButton MOVERS 
            Height          =   315
            Index           =   3
            Left            =   1440
            Picture         =   "frmProveedores.frx":103E
            Style           =   1  'Graphical
            TabIndex        =   89
            ToolTipText     =   "Ultimo registro"
            Top             =   130
            Width           =   435
         End
         Begin VB.CommandButton MOVERS 
            Height          =   315
            Index           =   0
            Left            =   60
            Picture         =   "frmProveedores.frx":1188
            Style           =   1  'Graphical
            TabIndex        =   88
            ToolTipText     =   "Primer registro"
            Top             =   130
            Width           =   435
         End
         Begin VB.CommandButton MOVERS 
            Height          =   315
            Index           =   2
            Left            =   1020
            Picture         =   "frmProveedores.frx":12D2
            Style           =   1  'Graphical
            TabIndex        =   87
            ToolTipText     =   "Proximo registro"
            Top             =   130
            Width           =   435
         End
      End
      Begin VB.CommandButton btnExcelfile 
         Caption         =   "Excel"
         Height          =   840
         Left            =   4800
         Picture         =   "frmProveedores.frx":141C
         Style           =   1  'Graphical
         TabIndex        =   85
         Top             =   120
         Width           =   870
      End
      Begin VB.CommandButton btnwordfile 
         Caption         =   "Word"
         Height          =   840
         Left            =   5760
         Picture         =   "frmProveedores.frx":1566
         Style           =   1  'Graphical
         TabIndex        =   84
         Top             =   120
         Width           =   870
      End
      Begin VB.CommandButton btncorreo 
         Caption         =   "E-mail"
         Height          =   480
         Left            =   6120
         Picture         =   "frmProveedores.frx":2A58
         Style           =   1  'Graphical
         TabIndex        =   83
         Top             =   1560
         Width           =   870
      End
      Begin VB.Label lblFlato 
         BackStyle       =   0  'Transparent
         Height          =   255
         Left            =   7200
         TabIndex        =   96
         Top             =   480
         Width           =   975
      End
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   6375
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   11835
      _ExtentX        =   20876
      _ExtentY        =   11245
      _Version        =   393216
      Style           =   1
      Tabs            =   2
      TabHeight       =   520
      TabCaption(0)   =   "Datos de Proveedores"
      TabPicture(0)   =   "frmProveedores.frx":2D62
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Frame1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "BtnFormularioArba"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "BtnFormularioAFIP"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "BtnAbrirDocumentos"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).ControlCount=   4
      TabCaption(1)   =   "Busqueda"
      TabPicture(1)   =   "frmProveedores.frx":2D7E
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "lblIDBUS"
      Tab(1).Control(1)=   "DataGrid1"
      Tab(1).Control(2)=   "AdoControlBus"
      Tab(1).Control(3)=   "btnBuscar"
      Tab(1).Control(4)=   "Frame2"
      Tab(1).Control(5)=   "Command2"
      Tab(1).ControlCount=   6
      Begin VB.CommandButton BtnAbrirDocumentos 
         Caption         =   "Abrir carpeta de documentos"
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
         Left            =   8520
         Style           =   1  'Graphical
         TabIndex        =   98
         Top             =   5880
         Width           =   3135
      End
      Begin VB.CommandButton Command2 
         Height          =   540
         Left            =   -65040
         Picture         =   "frmProveedores.frx":2D9A
         Style           =   1  'Graphical
         TabIndex        =   81
         Top             =   1200
         Width           =   1260
      End
      Begin VB.CommandButton BtnFormularioAFIP 
         Caption         =   "Formulario AFIP"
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
         Left            =   7080
         TabIndex        =   70
         Top             =   8400
         Width           =   1695
      End
      Begin VB.CommandButton BtnFormularioArba 
         Caption         =   "Formulario ARBA"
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
         Left            =   9000
         TabIndex        =   69
         Top             =   8280
         Width           =   1695
      End
      Begin VB.Frame Frame1 
         Height          =   5535
         Left            =   120
         TabIndex        =   8
         Top             =   360
         Width           =   11535
         Begin VB.TextBox txtdomiciliocomercial 
            DataField       =   "Domicilio"
            DataSource      =   "adcProveedor"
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
            Left            =   1800
            TabIndex        =   71
            Top             =   3720
            Width           =   4095
         End
         Begin VB.TextBox TextNota 
            DataSource      =   "DataActCli"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1035
            Left            =   1800
            MaxLength       =   50
            TabIndex        =   63
            Top             =   4440
            Width           =   4695
         End
         Begin VB.CommandButton BtnAddTipoProveedor 
            Caption         =   ".."
            Height          =   300
            Left            =   11160
            Picture         =   "frmProveedores.frx":3FE8
            TabIndex        =   46
            Top             =   2280
            Width           =   250
         End
         Begin VB.ComboBox cmbconvenio 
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
            Left            =   13200
            Style           =   2  'Dropdown List
            TabIndex        =   41
            Top             =   2520
            Width           =   1095
         End
         Begin VB.TextBox txtsucursales 
            DataField       =   "Fax"
            DataSource      =   "adcProveedor"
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
            Left            =   7800
            TabIndex        =   39
            Top             =   1920
            Width           =   3615
         End
         Begin VB.TextBox txtpaguinaweb 
            DataField       =   "Email"
            DataSource      =   "adcProveedor"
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
            Left            =   7800
            TabIndex        =   37
            Top             =   3000
            Width           =   3615
         End
         Begin VB.Frame Frame5 
            Caption         =   "Retenciones"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   855
            Left            =   13200
            TabIndex        =   36
            Top             =   1560
            Width           =   735
            Begin VB.TextBox TxtPercIVA 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   1560
               TabIndex        =   67
               Text            =   "0.00"
               Top             =   480
               Width           =   855
            End
            Begin VB.TextBox TxtPercIIBB 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   2520
               TabIndex        =   66
               Text            =   "0.00"
               Top             =   480
               Width           =   855
            End
            Begin VB.TextBox txtPercGanancia 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   3480
               TabIndex        =   65
               Text            =   "0.00"
               Top             =   480
               Width           =   855
            End
            Begin VB.CheckBox CheckGanancia 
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
               Height          =   195
               Left            =   3480
               TabIndex        =   45
               Top             =   120
               Width           =   1335
            End
            Begin VB.CheckBox CheckRetIIBB 
               Caption         =   "IIBB"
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
               Left            =   2520
               TabIndex        =   44
               Top             =   120
               Width           =   855
            End
            Begin VB.CheckBox CheckRetIVA 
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
               Height          =   195
               Left            =   1560
               TabIndex        =   43
               Top             =   120
               Width           =   855
            End
            Begin VB.Label Label17 
               Caption         =   "Tasa a aplicar:"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   -1  'True
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   255
               Left            =   120
               TabIndex        =   68
               Top             =   480
               Width           =   1455
            End
         End
         Begin VB.CommandButton btnAddImg 
            Caption         =   "+"
            Height          =   315
            Left            =   120
            TabIndex        =   35
            Top             =   1920
            Width           =   315
         End
         Begin VB.CommandButton btnDelImg 
            Caption         =   "-"
            Height          =   315
            Left            =   480
            TabIndex        =   34
            Top             =   1920
            Width           =   315
         End
         Begin VB.Frame Frame4 
            Caption         =   "Logo"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1815
            Left            =   120
            TabIndex        =   33
            Top             =   120
            Width           =   2295
            Begin MSComDlg.CommonDialog Dlg 
               Left            =   240
               Top             =   1200
               _ExtentX        =   847
               _ExtentY        =   847
               _Version        =   393216
               CancelError     =   -1  'True
               DefaultExt      =   "*.jpg;*.jpeg"
               DialogTitle     =   "Seleccione la imagen a cargar"
               FileName        =   "*.jpg;*.jpeg"
               Filter          =   "*.jpg;*.jpeg"
            End
            Begin VB.Image ImgVISTA 
               Height          =   1455
               Left            =   240
               Stretch         =   -1  'True
               Top             =   240
               Width           =   1935
            End
         End
         Begin VB.CommandButton btnaddplancta 
            Caption         =   ".."
            Height          =   315
            Left            =   11160
            TabIndex        =   32
            Top             =   3360
            Width           =   255
         End
         Begin VB.CheckBox ChkprovActivoSN 
            Caption         =   "ACTIVO"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   345
            Left            =   7800
            TabIndex        =   27
            Top             =   3840
            Width           =   1335
         End
         Begin VB.TextBox txtrubrosecundario 
            DataField       =   "Fax"
            DataSource      =   "adcProveedor"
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
            Left            =   3600
            TabIndex        =   26
            Top             =   3000
            Width           =   2295
         End
         Begin VB.TextBox txthorario 
            DataField       =   "Fax"
            DataSource      =   "adcProveedor"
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
            Left            =   4680
            TabIndex        =   25
            Top             =   4080
            Width           =   1215
         End
         Begin VB.TextBox txtpersonaatratar 
            DataField       =   "Fax"
            DataSource      =   "adcProveedor"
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
            Left            =   1800
            TabIndex        =   21
            Top             =   4080
            Width           =   2175
         End
         Begin VB.TextBox txtrubroprincipal 
            DataField       =   "Fax"
            DataSource      =   "adcProveedor"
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
            Left            =   3600
            TabIndex        =   20
            Top             =   2640
            Width           =   2295
         End
         Begin VB.TextBox txtFAX 
            DataField       =   "Fax"
            DataSource      =   "adcProveedor"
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
            Left            =   3600
            TabIndex        =   12
            Top             =   2280
            Width           =   2295
         End
         Begin VB.TextBox txtTelefono 
            DataField       =   "TE"
            DataSource      =   "adcProveedor"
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
            Left            =   3600
            TabIndex        =   11
            Top             =   1920
            Width           =   2295
         End
         Begin VB.TextBox txtEmail 
            DataField       =   "Email"
            DataSource      =   "adcProveedor"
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
            Left            =   7800
            TabIndex        =   10
            Top             =   2640
            Width           =   3615
         End
         Begin VB.TextBox txtnombrefantasia 
            DataField       =   "Nombre"
            DataSource      =   "adcProveedor"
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
            Left            =   1800
            TabIndex        =   9
            Top             =   3360
            Width           =   4095
         End
         Begin VB.Frame Frame6 
            BackColor       =   &H00C0E0FF&
            Caption         =   "Datos fiscales"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1935
            Left            =   2520
            TabIndex        =   49
            Top             =   0
            Width           =   9015
            Begin VB.CommandButton Command1 
               Caption         =   ".."
               Height          =   315
               Left            =   2760
               Picture         =   "frmProveedores.frx":42B4
               TabIndex        =   99
               Top             =   720
               Width           =   250
            End
            Begin VB.TextBox txtDomiciliolegal 
               DataField       =   "Domicilio"
               DataSource      =   "adcProveedor"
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
               Left            =   4920
               TabIndex        =   72
               Top             =   720
               Width           =   3975
            End
            Begin VB.TextBox txtCodigo 
               Alignment       =   1  'Right Justify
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
               Height          =   315
               Left            =   720
               Locked          =   -1  'True
               TabIndex        =   56
               Top             =   360
               Width           =   1455
            End
            Begin VB.TextBox txtNombre 
               DataField       =   "Nombre"
               DataSource      =   "adcProveedor"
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
               TabIndex        =   55
               Top             =   360
               Width           =   6615
            End
            Begin VB.TextBox txtlocalidad 
               DataField       =   "Localidad"
               DataSource      =   "adcProveedor"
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
               Left            =   4920
               TabIndex        =   54
               Top             =   1080
               Width           =   2775
            End
            Begin VB.TextBox txtCuit 
               DataField       =   "CUIT"
               DataSource      =   "adcProveedor"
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
               Left            =   720
               TabIndex        =   53
               Top             =   720
               Width           =   2055
            End
            Begin VB.ComboBox cmbIVA 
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
               Left            =   720
               Style           =   2  'Dropdown List
               TabIndex        =   52
               Top             =   1080
               Width           =   2295
            End
            Begin VB.ComboBox cmbprovincias 
               DataField       =   "IVA"
               DataSource      =   "adcProveedor"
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
               Left            =   4920
               Style           =   2  'Dropdown List
               TabIndex        =   51
               Top             =   1440
               Width           =   3975
            End
            Begin VB.TextBox txtcodigopostal 
               DataField       =   "Domicilio"
               DataSource      =   "adcProveedor"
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
               Left            =   8160
               TabIndex        =   50
               Top             =   1080
               Width           =   735
            End
            Begin VB.Label Label3 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0E0FF&
               Caption         =   "Dom. Fiscal:"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   255
               Left            =   3480
               TabIndex        =   62
               Top             =   720
               Width           =   1350
            End
            Begin VB.Label Label4 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0E0FF&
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
               Height          =   255
               Left            =   3500
               TabIndex        =   61
               Top             =   1080
               Width           =   1350
            End
            Begin VB.Label Label5 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0E0FF&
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
               Height          =   255
               Left            =   3500
               TabIndex        =   60
               Top             =   1440
               Width           =   1350
            End
            Begin VB.Label Label9 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0E0FF&
               Caption         =   "IVA"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   255
               Left            =   30
               TabIndex        =   59
               Top             =   1080
               Width           =   600
            End
            Begin VB.Label Label10 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0E0FF&
               Caption         =   "CUIT"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   255
               Left            =   30
               TabIndex        =   58
               Top             =   720
               Width           =   600
            End
            Begin VB.Label Label23 
               Appearance      =   0  'Flat
               BackColor       =   &H80000005&
               BackStyle       =   0  'Transparent
               Caption         =   "C.P"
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
               Height          =   255
               Left            =   7800
               TabIndex        =   57
               Top             =   1080
               Width           =   375
            End
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Nota:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   13.5
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Left            =   720
            TabIndex        =   64
            Top             =   4680
            Width           =   1035
         End
         Begin VB.Label lbltipoproveedor 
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
            Left            =   7800
            TabIndex        =   48
            Top             =   2280
            Width           =   3375
         End
         Begin VB.Label lblidtipoproveedor 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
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
            Height          =   315
            Left            =   7320
            TabIndex        =   47
            Top             =   2280
            Visible         =   0   'False
            Width           =   1095
         End
         Begin VB.Label Label14 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Situacion ante  IIBB"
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
            Left            =   13560
            TabIndex        =   42
            Top             =   3120
            Width           =   465
         End
         Begin VB.Label Label13 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Sucursales:"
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
            Left            =   6480
            TabIndex        =   40
            Top             =   1920
            Width           =   1230
         End
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            Caption         =   "Página Web:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   6225
            TabIndex        =   38
            Top             =   3000
            Width           =   1500
         End
         Begin VB.Label lbldescplancta 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   7800
            TabIndex        =   31
            Top             =   3360
            Width           =   3375
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Plan de Cta:"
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
            Height          =   255
            Left            =   6225
            TabIndex        =   30
            Top             =   3360
            Width           =   1500
         End
         Begin VB.Label lblcodplancta 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "0"
            Height          =   315
            Left            =   7320
            TabIndex        =   29
            Top             =   3360
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label22 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Horario:"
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
            Height          =   255
            Left            =   3960
            TabIndex        =   24
            Top             =   4080
            Width           =   735
         End
         Begin VB.Label Label21 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Rubro sec.:"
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
            Left            =   2200
            TabIndex        =   23
            Top             =   3000
            Width           =   1300
         End
         Begin VB.Label Label37 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Tipo de Prov:"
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
            Height          =   255
            Left            =   6225
            TabIndex        =   22
            Top             =   2280
            Width           =   1500
         End
         Begin VB.Label Label34 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Rubro ppal.:"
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
            Height          =   255
            Left            =   2200
            TabIndex        =   19
            Top             =   2640
            Width           =   1300
         End
         Begin VB.Label Label33 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Pers. a tratar:"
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
            Left            =   50
            TabIndex        =   18
            Top             =   4080
            Width           =   1700
         End
         Begin VB.Label Label32 
            Alignment       =   1  'Right Justify
            Caption         =   "Domicilio Com.:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   50
            TabIndex        =   17
            Top             =   3720
            Width           =   1700
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Fax:"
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
            Left            =   2200
            TabIndex        =   16
            Top             =   2280
            Width           =   1300
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Telefonos:"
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
            Left            =   2200
            TabIndex        =   15
            Top             =   1920
            Width           =   1300
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "E-mail:"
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
            Left            =   6225
            TabIndex        =   14
            Top             =   2640
            Width           =   1500
         End
         Begin VB.Label Label20 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Nomb de Fantasia:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   480
            Left            =   600
            TabIndex        =   13
            Top             =   3240
            Width           =   1140
            WordWrap        =   -1  'True
         End
      End
      Begin VB.Frame Frame2 
         Height          =   1335
         Left            =   -74880
         TabIndex        =   2
         Top             =   480
         Width           =   9615
         Begin VB.TextBox txtbuscotelefono 
            Height          =   285
            Left            =   5160
            MaxLength       =   13
            TabIndex        =   77
            Top             =   960
            Width           =   1900
         End
         Begin VB.TextBox txtBusDireccion 
            Height          =   285
            Left            =   120
            MaxLength       =   13
            TabIndex        =   76
            Top             =   960
            Width           =   2745
         End
         Begin VB.TextBox txtbusqlocalidad 
            Height          =   285
            Left            =   3000
            MaxLength       =   13
            TabIndex        =   75
            Top             =   960
            Width           =   2025
         End
         Begin VB.TextBox txtnrocuitbusq 
            Height          =   285
            Left            =   5160
            TabIndex        =   73
            Top             =   360
            Width           =   2175
         End
         Begin VB.TextBox txtBusDescripcion 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   1320
            TabIndex        =   4
            Top             =   360
            Width           =   3735
         End
         Begin VB.TextBox txtBusCodigo 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   120
            TabIndex        =   3
            Top             =   360
            Width           =   1095
         End
         Begin VB.Label Label16 
            Caption         =   "Tel:"
            Height          =   255
            Left            =   5160
            TabIndex        =   80
            Top             =   720
            Width           =   375
         End
         Begin VB.Label Label31 
            Caption         =   "Dirección:"
            Height          =   255
            Left            =   120
            TabIndex        =   79
            Top             =   720
            Width           =   855
         End
         Begin VB.Label Label15 
            Caption         =   "Localidad:"
            Height          =   255
            Left            =   3000
            TabIndex        =   78
            Top             =   720
            Width           =   855
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "CUIT"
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
            Left            =   5160
            TabIndex        =   74
            Top             =   120
            Width           =   450
         End
         Begin VB.Label Label19 
            AutoSize        =   -1  'True
            Caption         =   "Razón Social"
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
            Left            =   1320
            TabIndex        =   6
            Top             =   120
            Width           =   1125
         End
         Begin VB.Label Label18 
            AutoSize        =   -1  'True
            Caption         =   "Codigo"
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
            TabIndex        =   5
            Top             =   120
            Width           =   600
         End
      End
      Begin VB.CommandButton btnBuscar 
         Caption         =   "Buscar"
         Height          =   585
         Left            =   -65040
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   600
         Width           =   1260
      End
      Begin MSAdodcLib.Adodc AdoControlBus 
         Height          =   330
         Left            =   -66600
         Top             =   8400
         Visible         =   0   'False
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   582
         ConnectMode     =   0
         CursorLocation  =   3
         IsolationLevel  =   -1
         ConnectionTimeout=   15
         CommandTimeout  =   30
         CursorType      =   3
         LockType        =   3
         CommandType     =   8
         CursorOptions   =   0
         CacheSize       =   50
         MaxRecords      =   0
         BOFAction       =   0
         EOFAction       =   0
         ConnectStringType=   1
         Appearance      =   1
         BackColor       =   -2147483643
         ForeColor       =   -2147483640
         Orientation     =   0
         Enabled         =   -1
         Connect         =   ""
         OLEDBString     =   ""
         OLEDBFile       =   ""
         DataSourceName  =   ""
         OtherAttributes =   ""
         UserName        =   ""
         Password        =   ""
         RecordSource    =   ""
         Caption         =   "Adodc1"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _Version        =   393216
      End
      Begin MSDataGridLib.DataGrid DataGrid1 
         Height          =   3375
         Left            =   -74880
         TabIndex        =   28
         Top             =   1920
         Width           =   11175
         _ExtentX        =   19711
         _ExtentY        =   5953
         _Version        =   393216
         AllowUpdate     =   0   'False
         HeadLines       =   1
         RowHeight       =   15
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   2
         BeginProperty Column00 
            DataField       =   ""
            Caption         =   ""
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column01 
            DataField       =   ""
            Caption         =   ""
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   0
            EndProperty
         EndProperty
         SplitCount      =   1
         BeginProperty Split0 
            BeginProperty Column00 
            EndProperty
            BeginProperty Column01 
            EndProperty
         EndProperty
      End
      Begin VB.Label lblIDBUS 
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0"
         DataField       =   "Id"
         DataSource      =   "AdoControlBus"
         Height          =   255
         Left            =   -70920
         TabIndex        =   7
         Top             =   8400
         Visible         =   0   'False
         Width           =   1935
      End
   End
   Begin VB.Label lblcodigoautorizacion 
      Caption         =   "0"
      Height          =   255
      Left            =   13440
      TabIndex        =   97
      Top             =   1440
      Width           =   1575
   End
End
Attribute VB_Name = "frmProveedores"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim lFirstActivate As Boolean
Dim lInEdit As Boolean
Dim sRs As New ADODB.Recordset
Dim sConn As New ADODB.Connection
Dim allsql As String
Dim Id As Long
Dim modif As Boolean
Dim Rutaexcel As String
Dim rutaword As String
Dim rutaPDFTXT As String
Dim rutaPDFARBA As String
Dim rutaPDFAFIP As String
Dim rutaimg As String
Dim padronSN As Boolean

Private Sub btnAddImg_Click()

On Error GoTo ImagenVacia
    Dlg.Filter = "Imagen JPG (*.jpg)|*.jpg|"
    Dlg.ShowOpen
    If Dlg.FileName <> "" Then
        ImgVISTA.Picture = LoadPicture(Dlg.FileName)
        rutaimg = Dlg.FileName
 
    End If
ImagenVacia:
    If Err.Number = 32755 Then
        'ImgVISTA.Picture = Nothing
    End If
End Sub

Private Sub btnaddplancta_Click()
    frmContaPlanCtas.lblestadodestino.Caption = "ABMPROV"
    frmContaPlanCtas.Show vbModal
    cmbconvenio.SetFocus
End Sub

Private Sub btnaddplancta_GotFocus()
    lbldescplancta.BackColor = &HC0FFC0
End Sub

Private Sub btnaddplancta_LostFocus()
    lbldescplancta.BackColor = &H80000005
End Sub

Private Sub BtnAddTipoProveedor_Click()
    frmAMBTIPODEPROVEEDOR.lblestadodestino.Caption = "ABMPROV"
    frmAMBTIPODEPROVEEDOR.Show vbModal
    txtEmail.SetFocus
End Sub

Private Sub BtnAddTipoProveedor_GotFocus()
    lbltipoproveedor.BackColor = &HC0FFC0
End Sub

Private Sub BtnAddTipoProveedor_LostFocus()
    lbltipoproveedor.BackColor = &H80000005
End Sub

Private Sub btnAlta_Click()

modif = False

Call ResetData
EnableEdit True
Me.txtCodigo.Text = UltimoCodigo    'Format(UltimoCodigo, "0000")
ChkprovActivoSN.Value = 1
cmbconvenio.Text = "Provincial-Local"
txtCuit.SetFocus

End Sub

Private Sub btnBaja_Click()

Dim ssql As String
'sSql = "UPDATE Laboratorios SET " & _
               " Nombre = '" & txtNombre.Text & "' ," & _
               " Registro = '" & Me.txtRegistro.Text & "' ," & _
               " Deleted = 0, " & _
               " IdLastUser = '" & GL_UserID & "'" & _
               " WHERE id = " & nId
    
lblcodigoautorizacion.Caption = "0"
With frmLogOn_Inicial
    .lblDestino.Caption = "ABMPROVDel"
    .Show vbModal
End With

If lblcodigoautorizacion.Caption = "4007" Then
    If MsgBox("¿Confirma Eliminar?", vbYesNo + vbInformation, "Atencion") = vbYes Then
        ssql = " UPDATE Proveedores SET Proveedores.Eliminado = 1 " & _
               " WHERE   Proveedores.Id = " & Id

        sConn.Execute ssql
        sRs.Close
        allsql = " SELECT * From Proveedores where  Eliminado = 0  ORDER BY Proveedores.Codigo "
        sRs.Open allsql, sConn, adOpenDynamic, adLockOptimistic
        Call ResetData
        If (sRs.BOF And sRs.EOF) = False Then
            sRs.MoveFirst
            Call MostrarRegistro
        End If
    End If
End If

End Sub

Private Sub btnBuscar_Click()
    Call Busquedadatos
End Sub

Private Sub btnCancelar_Click()
    If lInEdit Then
        ADOCancel sRs
        EnableEdit False
        If ADOLast(sRs) Then
            Call ResetData
            Call MostrarRegistro
        End If
    Else
        Unload Me
    End If
End Sub



Private Sub btncorreo_Click()
'Dim Emaila As Outlook.Application
'Dim mens As MailItem
'
'Set Emaila = CreateObject("Outlook.application")
'Set mens = Emaila.CreateItem(olMailItem)
'
''Email.setfocus Caja de texto del formulario donde poner la direccion de correo
'
'
'
'With mens
'    .Display        'Para abrir outlook (Si no pones esto lo hace automaticamente)
'    .To = Me.txtEmail.Text                 '   Email.text Si siempre es la misma direccion poner la direccion entre "
'    .Subject = " "  'Asunto
'    .Body = " "    'Lo que quieras escribir
'    '.Send
'    '.Attachments.Add("ruta" Para adjuntar algo
'End With
'
''==>No se si esto es obligatorio: Emaila.Quit
'Set mens = Nothing
End Sub

Private Sub btnDelImg_Click()
Set ImgVISTA.Picture = Nothing
rutaimg = "borrar"
End Sub

Private Sub btnExcelfile_Click()
Dim Obj, libro As Object

Open "C:\rutaoffice.Txt" For Input As #2
    Line Input #2, Rutaexcel
    Line Input #2, rutaword
Close #2


If Existe("X:\SISFACT\Documentos\Proveedores\" & Me.txtCodigo.Text & ".xlsx") > 0 Then
    shell Rutaexcel & " X:\SISFACT\Documentos\Proveedores\" & Me.txtCodigo.Text & ".xlsx", vbNormalFocus

Else
    
    Set Obj = CreateObject("Excel.application")
    Set libro = Obj.Workbooks.Add()
    Obj.Application.ActiveWorkbook.SaveAs "X:\SISFACT\Documentos\Proveedores\" & Me.txtCodigo.Text  ' "C:\Probando.xls"
    Obj.Application.Quit
    Set Obj = Nothing
    Set libro = Nothing
    shell Rutaexcel & " X:\SISFACT\Documentos\Proveedores\" & Me.txtCodigo.Text & ".xlsx", vbNormalFocus
    
    'Workbooks.Open ("X:\SISFACT\Documentos\clientes\" & Me.Lblcodigo.Caption & ".xls")
    'Worksheets(1).Activate
    'Shell ("X:\SISFACT\Documentos\clientes\" & Me.Lblcodigo.Caption & ".xls")
End If



End Sub

Private Sub BtnFormularioAFIP_Click()
On Local Error GoTo ImagenVacia

Open "C:\rutaoffice.Txt" For Input As #2
    Line Input #2, Rutaexcel
    Line Input #2, rutaword
    Line Input #2, rutaPDFTXT
Close #2

If lInEdit = False Then
    Dim Streampdfarba As ADODB.Stream
    Set Streampdfarba = New ADODB.Stream
    
    Streampdfarba.Type = adTypeBinary
    Streampdfarba.Open
    
    If IsNull(sRs.Fields("docafip").Value) = False Then
        Streampdfarba.Write sRs.Fields("docafip").Value
        Streampdfarba.SaveToFile "C:\afip.pdf", adSaveCreateOverWrite
        
        shell rutaPDFTXT & " C:\afip.pdf", vbNormalFocus
        
        

        
    End If
    
    If Streampdfarba.State = adStateOpen Then
        Streampdfarba.Close
    End If
    
    If Not Streampdfarba Is Nothing Then
        Set Streampdfarba = Nothing
    End If
    
Else
    
    Dlg.Filter = "Adobe PDF (*.pdf)|*.pdf|"
    Dlg.ShowOpen
    If Dlg.FileName <> "" Then
        rutaPDFAFIP = Dlg.FileName
    End If

End If

ImagenVacia:

If Err.Number = 3004 Then
    MsgBox "Ya existe una constancia de AFIP abierta, cierrela" & vbCrLf & _
           "para poder mostrar la constancia solicitada "
End If

Exit Sub





End Sub

Private Sub BtnFormularioArba_Click()





On Local Error GoTo ImagenVacia


Open "C:\rutaoffice.Txt" For Input As #2
    Line Input #2, Rutaexcel
    Line Input #2, rutaword
    Line Input #2, rutaPDFTXT
Close #2




If lInEdit = False Then
    
    
    
    Dim Streampdfarba As ADODB.Stream
    Set Streampdfarba = New ADODB.Stream
    
    Streampdfarba.Type = adTypeBinary
    Streampdfarba.Open
    
    If IsNull(sRs.Fields("DocArba").Value) = False Then
        Streampdfarba.Write sRs.Fields("DocArba").Value
        Streampdfarba.SaveToFile "C:\arba.pdf", adSaveCreateOverWrite
        shell rutaPDFTXT & " C:\arba.pdf", vbNormalFocus
    End If
    
    If Streampdfarba.State = adStateOpen Then
        Streampdfarba.Close
    End If
    
    If Not Streampdfarba Is Nothing Then
        Set Streampdfarba = Nothing
    End If
    
Else
    
    Dlg.Filter = "Adobe PDF (*.pdf)|*.pdf|"
    Dlg.ShowOpen
    If Dlg.FileName <> "" Then
        rutaPDFARBA = Dlg.FileName
    End If

End If

ImagenVacia:

If Err.Number = 3004 Then
    MsgBox "Ya existe una constancia de arba abierta, cierrela " & vbCrLf & _
           "para poder mostrar la constancia solicitada "
End If

Exit Sub





End Sub

Private Sub btnGuardar_Click()

    Dim sMsg As String
    
    sMsg = ""
    
    If Not Len(Trim$(txtNombre.Text)) > 0 Then
        sMsg = sMsg & Chr(13) & "- Razón Social "
    End If
    
    
    If Not Len(Trim$(txtCuit.Text)) > 0 Then
        sMsg = sMsg & Chr(13) & "- Nro. CUIT "
    End If
    
    If Not Len(Trim$(cmbIVA.Text)) > 0 Then
        sMsg = sMsg & Chr(13) & "- Condición de IVA "
    End If
    
    If Not Len(Trim$(txtDomiciliolegal.Text)) > 0 Then
        sMsg = sMsg & Chr(13) & "- Dom. fiscal "
    End If
    
    
    If Not Len(Trim$(txtlocalidad.Text)) > 0 Then
        sMsg = sMsg & Chr(13) & "- Localidad "
    End If
    
    
    
    If Not Len(Trim$(txtcodigopostal.Text)) > 0 Then
        sMsg = sMsg & Chr(13) & "- Codigo Postal "
    End If
    
    
    If Not Len(Trim$(cmbprovincias.Text)) > 0 Then
        sMsg = sMsg & Chr(13) & "- Provincia "
    End If
    
    
    
    If Not Len(Trim$(txttelefono.Text)) > 0 Then
        'sMsg = sMsg & Chr(13) & "- Telefono "
        txttelefono.Text = "."
    End If
    
    
    
    
    'If Not Len(Trim$(cmbtipodeproveedor.Text)) > 0 Then
    '    sMsg = sMsg & Chr(13) & "- Tipo de proveedor "
    'End If
    
    
    
    If modif = False Then
        'If Principal.lblflato.BorderStyle = 0 Then
            If Not Me.txtCuit.Text = "0" Then
                If duplicacuit Then
                    sMsg = sMsg & Chr(13) & "- Nro de Cuit duplicado  "
                End If
            End If
        'End If
    End If

    
    
    
    
    
    If sMsg <> "" Then
        sMsg = "Faltan  datos " & sMsg
        MsgBox sMsg, vbInformation, "Atencion"
        Exit Sub
    Else
        Call GuardarRegistro
        EnableEdit False
    End If
    
    
    If modif = True Then
        sRs.Close
        allsql = " SELECT * From Proveedores where  Eliminado = 0  ORDER BY Proveedores.Codigo "
        sRs.Open allsql, sConn, adOpenDynamic, adLockOptimistic
    End If


End Sub

Private Sub btnModificacion_Click()
    modif = True
    EnableEdit True

End Sub

Private Sub btnwordfile_Click()



'Dim Word As New Word.Application
'Dim Doc As Word.Document
'Open "C:\rutaoffice.Txt" For Input As #2
'    Line Input #2, Rutaexcel
'    Line Input #2, rutaword
'Close #2
'
'If Existe("X:\SISFACT\Documentos\Proveedores\" & Me.txtCodigo.Text & ".docx") > 0 Then
'    Shell rutaword & " X:\SISFACT\Documentos\Proveedores\" & Me.txtCodigo.Text & ".docx", vbNormalFocus
'Else
'    Set Doc = Word.Documents.Add
'    Doc.SaveAs "X:\SISFACT\Documentos\Proveedores\" & Me.txtCodigo.Text
'    Doc.Close
'    Set Doc = Nothing
'    Set Word = Nothing
'    Word.Quit
'
'    Shell rutaword & " X:\SISFACT\Documentos\Proveedores\" & Me.txtCodigo.Text & ".docx", vbNormalFocus
'End If
'





   Dim sCarpeta As String
    Dim sArchivo As String

    sCarpeta = ObtenerCarpetaProveedor()

    sArchivo = sCarpeta & "\" & Me.txtCodigo.Text & ".docx"

    Call AbrirDocumentoWord(sArchivo)


End Sub

Private Sub cmbconvenio_GotFocus()

Me.cmbconvenio.BackColor = &HC0FFC0


End Sub

Private Sub cmbconvenio_KeyPress(KeyAscii As Integer)

btnGuardar.SetFocus

End Sub

Private Sub cmbconvenio_LostFocus()

Me.cmbconvenio.BackColor = &H80000005



End Sub

Private Sub cmbIVA_GotFocus()

Me.cmbIVA.BackColor = &HC0FFC0



End Sub

Private Sub cmbIVA_KeyPress(KeyAscii As Integer)


If KeyAscii = 13 Then
    KeyAscii = 0
    txtDomiciliolegal.SetFocus
End If




End Sub

Private Sub cmbIVA_LostFocus()

cmbIVA.BackColor = &H80000005

End Sub

Private Sub cmbprovincias_GotFocus()



Me.cmbprovincias.BackColor = &HC0FFC0

End Sub

Private Sub cmbprovincias_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
    KeyAscii = 0
    txttelefono.SetFocus
End If


End Sub

Private Sub cmbprovincias_LostFocus()

Me.cmbprovincias.BackColor = &H80000005

End Sub

Private Sub CheckGanancia_Click()

If Me.CheckGanancia.Value = 1 Then
    'If CDbl(txtPercGanancia.Text) = 0 Then
        txtPercGanancia.Text = "0.02"
    'End If
Else
    txtPercGanancia.Text = "0.00"
End If


End Sub

Private Sub CheckRetIVA_Click()

If Me.CheckRetIVA.Value = 1 Then
    'If CDbl(TxtPercIVA.Text) = 0 Then
        TxtPercIVA.Text = "0.02"
    'End If
Else
    TxtPercIVA.Text = "0.00"
End If


End Sub

Private Sub BtnAbrirDocumentos_Click()


ObtenerCarpetaProveedor
ShellExecute Me.hwnd, "open", Connectrpt & "Documentos\Proveedores\" & Me.txtCodigo.Text, "", "", 1



'Shell Me.hWnd, "open", Connectrpt & "Documentos\Proveedores\" & Me.txtCodigo.Text, "", "", 1



End Sub

Private Sub Command1_Click()
    Call BuscarArcaDatosPorCUIT
End Sub

Private Sub Command2_Click()
txtBusCodigo.Text = ""
txtBusDescripcion.Text = ""
txtnrocuitbusq.Text = ""
txtBusDireccion.Text = ""
txtbusqlocalidad.Text = ""
txtbuscotelefono.Text = ""
Call Busquedadatos
End Sub

Private Sub DataGrid1_DblClick()
    
    If frmInsumos.Visible = True Then
        Call provXinsumos(Me.lblIDBUS.Caption)
        Unload Me
    Else
        sRs.Close
        sRs.Open " SELECT * FROM Proveedores  where Id =  " & Int(lblIDBUS.Caption), sConn, adOpenDynamic, adLockOptimistic
        Call limpiarcontrolesauto(Me)
        Call MostrarRegistro
        Me.SSTab1.Tab = 0
        sRs.Close
        sRs.Open " SELECT * From Proveedores where  Eliminado = 0  ORDER BY Proveedores.Codigo  ", sConn, adOpenDynamic, adLockOptimistic
    End If
End Sub

Private Sub DataGrid1_HeadClick(ByVal ColIndex As Integer)
With AdoControlBus.Recordset
  If (.Sort = .Fields(ColIndex).[Name] & " ASC") Then
     .Sort = .Fields(ColIndex).[Name] & " Desc"
   Else
     .Sort = .Fields(ColIndex).[Name] & " ASC"
  End If
End With
End Sub

Private Sub DataGrid1_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        If frmInsumos.Visible = True Then
            Call provXinsumos(Me.lblIDBUS.Caption)
            Unload Me
        Else
            sRs.Close
            sRs.Open " SELECT * FROM Proveedores  where Id = " & Int(lblIDBUS.Caption), sConn, adOpenDynamic, adLockOptimistic
            Call limpiarcontrolesauto(Me)
            Call MostrarRegistro
            Me.SSTab1.Tab = 0
            sRs.Close
            sRs.Open " SELECT * From Proveedores where  Eliminado = 0  ORDER BY Proveedores.Codigo  ", sConn, adOpenDynamic, adLockOptimistic
        End If
    End If
End Sub

Private Sub Form_Activate()
    If lFirstActivate Then
        lFirstActivate = False
        EnableEdit False
    End If
End Sub

Private Sub Form_Load()
    CenterWin Me
    
    lFirstActivate = True
    SSTab1.Tab = 0
    Set sConn = New ADODB.Connection
    sConn.ConnectionString = Connect
    sConn.Open
    
    Set sRs = New ADODB.Recordset
    allsql = " SELECT * From Proveedores order by codigo "
    sRs.Open allsql, sConn, adOpenDynamic, adLockOptimistic
    
    Call ResetData
    EnableEdit False
    If (sRs.BOF And sRs.EOF) = False Then
        Call MostrarRegistro
    End If
    
    
    If frmInsumos.Visible = True Then
        Call Busquedadatos
        SSTab1.Tab = 1
    End If
    
     
    Call tabuladoresssss
     
    

    Call PieDeFormulario(Me)
End Sub

Function EnableEdit(lEdit As Boolean)
    
    lInEdit = lEdit
    Frame1.Enabled = lEdit
    Framecomandos.Enabled = Not lEdit
    
    Me.SSTab1.TabVisible(1) = Not lEdit
    'Me.SSTab1.TabVisible(2) = Not lEdit

    
    
    btncorreo.Enabled = Not lEdit
    btnwordfile.Enabled = Not lEdit
    btnExcelfile.Enabled = Not lEdit
    
    
    
    
    btnAlta.Enabled = Not lEdit
    btnBaja.Enabled = Not lEdit
    btnModificacion.Enabled = Not lEdit
    btnGuardar.Enabled = lEdit
    btnCancelar.Caption = IIf(lEdit, "Cancelar", "Cerrar")


End Function

Private Sub Form_Unload(Cancel As Integer)
    sRs.Close
    sConn.Close
    Set sRs = Nothing
    Set sConn = Nothing
End Sub

Private Sub ResetData()
    'Tesetear los valores para un registro nuevo
    Call limpiarcontrolesauto(Me)
    Call fcomboiva
    Call provinciass
    Call funcmbconvenio
    CheckRetIVA.Value = 0
    CheckretIIBB.Value = 0
    CheckGanancia.Value = 0
    TxtPercIVA.Text = "0.00"
    Me.TxtPercIIBB = "0.00"
    Me.txtPercGanancia = "0.00"
    Set ImgVISTA.Picture = Nothing
End Sub

Private Sub DeleteData()
    'Borra el registro
End Sub

Private Sub MostrarRegistro()
    'Actualiza los controles de muestra de registyro
    With sRs
        If Not .EOF And Not .BOF Then
            
            Id = .Fields("Id").Value
            txtCodigo.Text = .Fields("Codigo").Value
            txtNombre.Text = .Fields("RazonSoc").Value
            Me.txtnombrefantasia.Text = NullVacio(.Fields("Nombfantasia").Value)
            txtdomiciliocomercial.Text = NullVacio(.Fields("DomCom").Value)
            txtDomiciliolegal.Text = NullVacio(.Fields("DomLeg").Value)
            txtlocalidad.Text = NullVacio(.Fields("Localidad"))
            Me.cmbprovincias.Text = NullVacio(.Fields("provincia"))
            txtEmail.Text = NullVacio(.Fields("Email"))
            txttelefono.Text = NullVacio(.Fields("TE"))
            txtFAX.Text = NullVacio(.Fields("Fax"))
            txtCuit.Text = NullVacio(.Fields("CUIT").Value)
            cmbIVA.Text = NullVacio(.Fields("IVA"))
            txtcodigopostal.Text = NullVacio(.Fields("CodigoPos").Value)
            'cmbtipodeproveedor.Text = NullVacio(.Fields("TipoProv"))
            lbltipoproveedor.Caption = nombtipo(.Fields("TipoProv"))
            lblidtipoproveedor.Caption = .Fields("TipoProv")
            lblcodplancta.Caption = .Fields("IdPCtas")
            lbldescplancta.Caption = nombPCtas(.Fields("IdPCtas"))
            
            txtpersonaatratar.Text = NullVacio(.Fields("PersTrat"))
            txthorario.Text = NullVacio(.Fields("Horario"))
            txtrubroprincipal.Text = NullVacio(.Fields("RubroPpal"))
            txtrubrosecundario.Text = NullVacio(.Fields("RubroSec"))
            
            If Not IsNull(.Fields("SitdeIIBB")) Then
                Me.cmbconvenio.Text = .Fields("SitdeIIBB")
            End If
            
            If .Fields("Activo").Value = 1 Then
                Me.ChkprovActivoSN.Value = 1
            Else
                Me.ChkprovActivoSN.Value = 0
            End If
            
            Me.TextNota.Text = NullVacio(.Fields("Obs"))
            Me.txtSucursales.Text = NullVacio(.Fields("Sucursales"))
            Me.txtpaguinaweb.Text = NullVacio(.Fields("Pagweb"))
            
            If .Fields("RETIIBBSN").Value = True Then
                Me.CheckretIIBB.Value = 1
                TxtPercIIBB.Text = NullVacio(.Fields("tasaretiibb"))
            Else
                Me.CheckretIIBB.Value = 0
                TxtPercIIBB.Text = "0.00"
            End If
            
            
            
            If .Fields("RETIVASN").Value = True Then
                CheckRetIVA.Value = 1
                TxtPercIVA.Text = "0.02"
            Else
                CheckRetIVA.Value = 0
                TxtPercIVA.Text = "0.00"
            End If
            
            
            If .Fields("RETGANSN").Value = True Then
                CheckGanancia.Value = 1
                Me.txtPercGanancia.Text = "0.02"
            
            Else
                CheckGanancia.Value = 0
                Me.txtPercGanancia.Text = "0.00"
            End If
            
'            Dim Stream As ADODB.Stream
'            Set Stream = New ADODB.Stream
'            Stream.Type = adTypeBinary
'            Stream.Open
'            If Not IsNull(sRs.Fields("logo").Value) Then
'                Stream.Write sRs.Fields("logo").Value
'                Stream.SaveToFile "C:\temp.jpg", adSaveCreateOverWrite
'                Set ImgVISTA.Picture = LoadPicture("C:\temp.jpg")
'                Kill "C:\temp.jpg"
'            End If
'            If Stream.State = adStateOpen Then
'                Stream.Close
'            End If
'            If Not Stream Is Nothing Then
'                Set Stream = Nothing
'            End If
        
        End If
    End With
End Sub


Private Sub GuardarRegistro()
    'Actuliza la base con los controles
    'On Error GoTo UnError
    
    Dim okrs As Boolean
    
    If modif = False Then
        sRs.AddNew
    
    Else
        sRs.Close
        'sConn
        'sRs.Open " SELECT *  From Choferes WHERE  Codigo = " & Int(Lbl.Caption), Conn, adOpenDynamic, adLockOptimistic
        sRs.Open "  SELECT  *  From Proveedores WHERE Id  = " & Id, sConn, adOpenDynamic, adLockOptimistic
        If (sRs.BOF And sRs.EOF) = False Then
            okrs = True
        End If
    
    End If
    
    If modif = True And okrs = False Then
        Exit Sub
    End If
        
        sRs.Fields("Codigo").Value = Me.txtCodigo.Text
        sRs.Fields("RazonSoc").Value = txtNombre.Text
        
        If Len(Trim$(txtDomiciliolegal.Text)) > 0 Then
            sRs.Fields("DomLeg").Value = txtDomiciliolegal.Text
        End If
        If Len(Trim$(Me.txtdomiciliocomercial.Text)) > 0 Then
            sRs.Fields("DomCom").Value = txtdomiciliocomercial.Text
        End If
        If Len(Trim$(Me.txtlocalidad.Text)) > 0 Then
            sRs.Fields("Localidad").Value = txtlocalidad.Text
        End If
        If Len(Trim$(Me.txtcodigopostal.Text)) > 0 Then
            sRs.Fields("CodigoPos").Value = Me.txtcodigopostal.Text
        End If
        sRs.Fields("provincia").Value = Me.cmbprovincias.Text
        If Len(Trim$(Me.txtEmail.Text)) > 0 Then
            sRs.Fields("Email").Value = Me.txtEmail.Text
        End If
        If Len(Trim$(Me.txttelefono.Text)) > 0 Then
            sRs.Fields("TE").Value = Me.txttelefono.Text
        End If
        If Len(Trim$(Me.txtFAX.Text)) > 0 Then
            sRs.Fields("Fax").Value = Me.txtFAX.Text
        End If
        
        If Len(Trim$(Me.cmbIVA.Text)) > 0 Then
            sRs.Fields("IVA").Value = Me.cmbIVA.Text
        End If
        
        If Not Len(Trim$(Me.txtCuit.Text)) = 0 Then
            sRs.Fields("CUIT").Value = Me.txtCuit.Text
        End If
        
        If Len(Trim$(Me.txtCuit.Text)) > 2 Then
            sRs.Fields("cuitiibb").Value = cuitarba(Me.txtCuit.Text)
            
            'If Principal.lblFlato.BorderStyle = 0 Then
            '    sRs.Fields("tasaretiibb").Value = tasaproveedornew(sRs.Fields("cuitiibb").Value)
            '    If padronSN Then
            '        sRs.Fields!RETIIBBSN = True
            '    Else
            '        If Left$(cmbiva.Text, 1) = 1 Or Left$(Me.cmbiva.Text, 1) = 4 Then
            '            If cmbprovincias.Text = "BUENOS AIRES" Then
            '                sRs.Fields("tasaretiibb").Value = 4
            '                sRs.Fields!RETIIBBSN = True
            '            End If
            '        End If
            '    End If
            'End If
        
        
        End If
        If IsNumeric(sRs.Fields("tasaretiibb").Value) Then
            TxtPercIIBB.Text = Format(sRs.Fields("tasaretiibb").Value, fmtIMPORTE2)
        End If
        If Len(Trim$(Me.txtpersonaatratar.Text)) > 0 Then
            sRs.Fields("PersTrat").Value = Me.txtpersonaatratar.Text
        End If
        If Len(Trim$(Me.txthorario.Text)) > 0 Then
            sRs.Fields("Horario").Value = Me.txthorario.Text
        End If
        If Len(Trim$(Me.txtrubroprincipal.Text)) > 0 Then
            sRs.Fields("RubroPpal").Value = Me.txtrubroprincipal.Text
        End If
        If Len(Trim$(Me.txtnombrefantasia.Text)) > 0 Then
            sRs.Fields("Nombfantasia").Value = Me.txtnombrefantasia.Text
        End If
        If Len(Trim$(Me.txtrubrosecundario.Text)) > 0 Then
            sRs.Fields("RubroSec").Value = Me.txtrubrosecundario.Text
        End If
        
        'If Len(Trim$(Me.cmbtipodeproveedor.Text)) > 0 Then
        '    sRs.Fields("TipoProv").Value = Me.cmbtipodeproveedor.Text
        'End If
        
        
        If IsNumeric(Me.lblidtipoproveedor.Caption) Then
            sRs.Fields("TipoProv").Value = lblidtipoproveedor.Caption
        End If
        
        
        
        
        If IsNumeric(Me.lblcodplancta.Caption) Then
            sRs.Fields("IdPCtas").Value = lblcodplancta.Caption
        End If
        
        
        
        sRs.Fields("categoria").Value = 0
        
        If ChkprovActivoSN.Value = 1 Then
            sRs.Fields("Activo").Value = True
        Else
            sRs.Fields("Activo").Value = False
        End If
        
        
        
        If Me.CheckretIIBB.Value = 1 Then
            sRs.Fields("RETIIBBSN").Value = True
        Else
            sRs.Fields("RETIIBBSN").Value = False
        End If
        
        
        If Me.CheckRetIVA.Value = 1 Then
            sRs.Fields("RETIVASN").Value = True
        Else
            sRs.Fields("RETIVASN").Value = False
        End If
        
        
        If Me.CheckGanancia.Value = 1 Then
            sRs.Fields("RETGANSN").Value = True
        Else
            sRs.Fields("RETGANSN").Value = False
        End If
        
        
        
        
        
        sRs.Fields("Eliminado").Value = 0
    
        
        If Len(Trim$(Me.TextNota.Text)) > 0 Then
            sRs.Fields("Obs").Value = Me.TextNota.Text
        End If
        
        
        If Len(Trim$(Me.txtSucursales.Text)) > 0 Then
            sRs.Fields("Sucursales").Value = Me.txtSucursales.Text
        End If
        
        
        
        If Len(Trim$(Me.cmbconvenio.Text)) > 0 Then
            sRs.Fields("SitdeIIBB").Value = Me.cmbconvenio.Text
        End If

        
        
        If Len(Trim$(Me.txtpaguinaweb.Text)) > 0 Then
            sRs.Fields("Pagweb").Value = Me.txtpaguinaweb.Text
        End If

        
        
        
'        Dim Stream As ADODB.Stream
'        'Nuevo objeto ADODB Stream
'        Set Stream = New ADODB.Stream
'        ' dato de tipo binario
'        Stream.Type = adTypeBinary
'        Stream.Open
'        ' verifica que la ruta del gráfico no sea una cadena vacía
'        ' lee la imagen desde el path
'        If rutaimg = "borrar" Then
'            sRs.Fields("Logo").Value = ""
'        End If
'        If rutaimg <> "" And Not rutaimg = "borrar" Then
'            Stream.LoadFromFile rutaimg
'            ' La guarda en campo
'            sRs.Fields("Logo").Value = Stream.Read
'        End If
'        ' actualiza los cambios
'        ' cierra el recordset y elimina la referencia
'        If rutaPDFAFIP <> "" Then
'            Stream.LoadFromFile rutaPDFAFIP
'            ' La guarda en campo
'            sRs.Fields("docafip").Value = Stream.Read
'        'Else
'            '.Fields("docafip").Value = ""  'Stream.Read
'        End If
'        If rutaPDFARBA <> "" Then
'            Stream.LoadFromFile rutaPDFARBA
'            sRs.Fields("DocArba").Value = Stream.Read
'        End If
'        If Stream.State = adStateOpen Then
'            Stream.Close
'        End If
'        If Not Stream Is Nothing Then
'            Set Stream = Nothing
'        End If
        
        
        
        
        
        
        
        
        sRs.Update
    
    
    
    Exit Sub
    
'UnError:
  '  MsgBox Err.Description, vbOKOnly + vbExclamation, "Error"
  '  ADOCancel sRs
End Sub



Private Function UltimoCodigo() As Integer
Dim ssql As String
Dim sRsA As New ADODB.Recordset
ssql = "SELECT Codigo From Proveedores ORDER BY Codigo "
'sRsA.Open ssql, sConn, adOpenDynamic, adLockOptimistic
sRsA.Open ssql, sConn, adOpenStatic, adLockOptimistic
If (sRsA.BOF And sRsA.EOF) = False Then
    sRsA.MoveLast
    UltimoCodigo = CLng(sRsA.Fields("Codigo").Value) + 1
Else
    UltimoCodigo = 1
End If
sRsA.Close

End Function




Private Sub SSTab1_Click(PreviousTab As Integer)
If SSTab1.Tab = 1 Then
    If Me.btnGuardar.Enabled = False Then
        btnBuscar_Click
    Else
        MsgBox "Cancele la Operacion en la ficha antes de hacer una Busqueda", vbCritical, "Atencion"
        Me.SSTab1.Tab = 0
        Exit Sub
    End If
End If
End Sub




Private Sub MOVERS_Click(Index As Integer)
    Select Case Index
        Case 0
            If ADOFirst(sRs) Then
                Call ResetData
                Call MostrarRegistro
            End If
        Case 1
            If ADOPrev(sRs) Then
                Call ResetData
                Call MostrarRegistro
            End If
        Case 2
            If ADONext(sRs) Then
                Call ResetData
                Call MostrarRegistro
            End If
        Case 3
            If ADOLast(sRs) Then
                Call ResetData
                Call MostrarRegistro
            End If
    
    End Select
End Sub

Private Function fcomboiva()
    cmbIVA.Clear
    cmbIVA.AddItem "0 - Consumidor Final"
    cmbIVA.AddItem "1 - Inscripto"
    cmbIVA.AddItem "2 - No Inscripto"
    cmbIVA.AddItem "3 - Exento"
    cmbIVA.AddItem "4 - Resp. Monotributo"
End Function

Private Function provinciass()

Dim rs As New ADODB.Recordset
rs.Open " SELECT Provincias.Descripcion FROM Provincias order by  Descripcion ", sConn, adLockOptimistic
rs.Requery
If (rs.BOF And rs.EOF) = False Then
    cmbprovincias.Clear
    rs.MoveFirst
    Do While Not rs.EOF
        Me.cmbprovincias.AddItem rs.Fields("Descripcion").Value
        rs.MoveNext
    Loop
End If
rs.Close

End Function

Private Function Busquedadatos()




    Dim ssql As String
    
    MousePointer = vbHourglass
    
    ssql = ""
    
    If Len(Trim$(Me.txtBusCodigo.Text)) > 0 Then
        ssql = "  Codigo  LIKE '%" & txtBusCodigo.Text & "%'"
    End If
    
    
'    If Len(Trim$(Me.txtBusDescripcion.Text)) > 0 Then
'        ssql = IIf(Len(ssql) > 0, ssql & " AND ", "")
'        ssql = ssql & " TRIM(UCASE(RazonSoc)) LIKE   '%" & UCase(Trim(Me.txtBusDescripcion.Text)) & "%'"
'    End If
    
    
    If Len(Trim$(Me.txtBusDescripcion.Text)) > 0 Then
        ssql = IIf(Len(ssql) > 0, ssql & " AND ", "")
        ssql = ssql & " RazonSoc LIKE '%" & _
        Replace(Trim$(Me.txtBusDescripcion.Text), "'", "''") & "%'"
    End If
    
    
    
    
    If Len(Trim$(txtnrocuitbusq.Text)) > 0 Then
        ssql = IIf(Len(ssql) > 0, ssql & " AND ", "")
        ssql = ssql & " CUIT LIKE '%" & Trim(txtnrocuitbusq.Text) & "%' "
    End If
    
    
    
    If Len(Trim$(Me.txtBusDireccion.Text)) > 0 Then
        ssql = IIf(Len(ssql) > 0, ssql & " AND ", "")
        ssql = ssql & " DomCom LIKE '%" & _
        Trim$(txtBusDireccion.Text) & "%'"
    End If
    
    
    
    
    If Len(Trim$(Me.txtbusqlocalidad.Text)) > 0 Then
        ssql = IIf(Len(ssql) > 0, ssql & " AND ", "")
        ssql = ssql & "  Localidad  LIKE '%" & Trim$(txtbusqlocalidad.Text) & "%'"
    End If
    
    
    
    
    If Len(Trim$(Me.txtbuscotelefono.Text)) > 0 Then
        ssql = IIf(Len(ssql) > 0, ssql & " AND ", "")
        ssql = ssql & " TE LIKE '%" & Trim$(txtbuscotelefono.Text) & "%'"
    End If
    
    
    AdoControlBus.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0; " & _
                                    IIf(Principal.lblflato.BorderStyle = 0, Connect, ConnectPRUEBA)

    
    
    Me.AdoControlBus.RecordSource = " SELECT Proveedores.Id, Proveedores.Codigo, Proveedores.RazonSoc, Proveedores.DomLeg, Proveedores.Localidad, Proveedores.Eliminado, Proveedores.Provincia, Proveedores.CUIT  , Proveedores.TE    " & _
                                    " From Proveedores WHERE  Proveedores.Eliminado = 0  " & IIf(Len(ssql) > 0, " AND " & ssql, "") & "  ORDER BY Proveedores.RazonSoc "
    
    AdoControlBus.Refresh
    Set DataGrid1.DataSource = AdoControlBus.Recordset
    DataGrid1.Columns(0).Width = 0 ' iD
    DataGrid1.Columns(1).Width = 900 ' Codigo
    DataGrid1.Columns(2).Width = 3000  ' RazonSoc
    DataGrid1.Columns(3).Width = 3200   ' domicilio
    DataGrid1.Columns(4).Width = 1500   ' localidad
    DataGrid1.Columns(5).Width = 0   ' Eliminado
    DataGrid1.Columns(6).Width = 1600   'provincia
    DataGrid1.Columns(7).Width = 1300   'cuit
    DataGrid1.Columns(8).Width = 1200   'cuit
    'DataGrid1.Columns(6).Width = 1600   'provincia
    MousePointer = vbNormal
    DataGrid1.Col = 1
    'DataGrid1.SetFocus

End Function

Private Function provXinsumos(i As Long)

Dim rs As New ADODB.Recordset
Dim a As Integer

rs.Open " SELECT * FROM Proveedores  where Id =  " & i, sConn, adLockOptimistic
rs.Requery
If (rs.BOF And rs.EOF) = False Then
    With frmInsumos.Grid
        
        For a = 1 To .Rows - 1
            If .TextMatrix(a, 3) = rs.Fields("Codigo").Value Then
                MsgBox "El proveedor ya esta cargado", vbInformation, "Atencion"
                Exit Function
            End If
        Next a
        
        .AddItem "" & vbTab & ""
        .TextMatrix(.Rows - 1, 1) = i
        .TextMatrix(.Rows - 1, 2) = .Rows - 1
        .TextMatrix(.Rows - 1, 3) = rs.Fields("Codigo").Value
        .TextMatrix(.Rows - 1, 4) = rs.Fields("RazonSoc").Value
        
        If IsNull(rs.Fields("DomCom").Value) = False Then
            .TextMatrix(.Rows - 1, 5) = rs.Fields("DomCom").Value
        End If
        
    End With
End If
rs.Close
End Function


Private Function duplicacuit() As Boolean
Dim ssql As String
Dim rs As New ADODB.Recordset

Set rs = New ADODB.Recordset

ssql = " SELECT Proveedores.CUIT From Proveedores WHERE  Proveedores.CUIT =  '" & Me.txtCuit.Text & " '"
'rs.Open ssql, Conn, adOpenDynamic, adLockOptimistic
rs.Open ssql, sConn, adLockOptimistic

If (rs.BOF And rs.EOF) Then
    duplicacuit = False
Else
    duplicacuit = True
End If
rs.Close



End Function


Private Function cuitarba(a As String) As String
Dim i As Integer
For i = 1 To Len(Trim$(a))
    If Not Mid$(a, i, 1) = "-" Then
        cuitarba = cuitarba & Mid$(a, i, 1)
    End If
Next i
End Function




Private Function tasaproveedornew(cuitarbax As String) As Double


Dim ssql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset
padronSN = False

'sSql = " SELECT PadronIIBB.Campo6, PadronIIBB.Campo4, PadronIIBB.Campo9 " & _
       " From PadronIIBB WHERE ((PadronIIBB.Campo4)= '" & cuitarbax & "')"

ssql = " SELECT PadronRGSRet.Campo5, PadronRGSRet.Campo9 " & _
       " From PadronRGSRet WHERE PadronRGSRet.Campo5 = '" & cuitarbax & "' "

''rs.Open ssql, Conn, adOpenDynamic, adLockOptimistic

rs.Open ssql, sConn, adLockOptimistic
If (rs.BOF And rs.EOF) = False Then
    tasaproveedornew = rs.Fields("Campo9").Value
    padronSN = True
Else
    tasaproveedornew = 0
    padronSN = False
End If
rs.Close

End Function

Private Sub TextNota_GotFocus()

Me.TextNota.BackColor = &HC0FFC0

End Sub

Private Sub TextNota_LostFocus()

Me.TextNota.BackColor = &H80000005

End Sub

Private Sub txtcodigopostal_GotFocus()

 Me.txtcodigopostal.BackColor = &HC0FFC0



End Sub

Private Sub txtcodigopostal_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
    KeyAscii = 0
    cmbprovincias.SetFocus
End If


End Sub

Private Sub txtcodigopostal_LostFocus()

Me.txtcodigopostal.BackColor = &H80000005

End Sub



Private Sub txtcuit_GotFocus()
txtCuit.BackColor = &HC0FFC0
End Sub

Private Sub txtcuit_KeyPress(KeyAscii As Integer)

'If KeyAscii = 13 Then
'    KeyAscii = 0
'    cmbIVA.SetFocus
'End If
'If InStr("0123456789-" & Chr(8), Chr(KeyAscii)) = 0 Then KeyAscii = 0

If KeyAscii = 13 Then
    KeyAscii = 0
    cmbIVA.SetFocus
 ElseIf (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 8 Then
    KeyAscii = 0
End If




End Sub

Private Sub txtCuit_LostFocus()

'txtCuit.BackColor = &H80000005
'Dim cuitcorrecto As Boolean
'If Not Me.txtCuit.Text = "0" Then
'    txtCuit.Text = Format(txtCuit.Text, "##-########-#")
'End If
'cuitcorrecto = ValidarCUIT(txtCuit.Text)
'If Me.txtCuit.Text <> "" Then
'    If Not Me.txtCuit.Text = "0" Then
'        If cuitcorrecto = False Then
'            MsgBox "Cuit inválido", vbInformation, "Cuit"
'            Me.txtCuit.SetFocus
'        End If
'    End If
'End If

txtCuit.BackColor = &H80000005
    
End Sub



Private Sub txtCuit_Validate(Cancel As Boolean)
    Dim i As Integer
    Dim caracter As String
    Dim esValido As Boolean
    
    ' Si está vacío, salimos (puedes cambiar esto si el campo es obligatorio)
    If Trim(txtCuit.Text) = "0" Then Exit Sub
    
    esValido = True
    
    ' Recorremos cada carácter para asegurarnos de que no haya puntos, comas, espacios ni guiones
    ' (No usamos IsNumeric() porque IsNumeric("20-123") o IsNumeric("20.123") devuelven True)
    For i = 1 To Len(txtCuit.Text)
        caracter = Mid$(txtCuit.Text, i, 1)
        If caracter < "0" Or caracter > "9" Then
            esValido = False
            Exit For
        End If
    Next i
    
    If ValidarCUIT(txtCuit.Text) = False Then
        MsgBox "Cuit inválido", vbInformation, "Cuit"
        txtCuit.SelStart = 0
        txtCuit.SelLength = Len(txtCuit.Text)
        Cancel = True
        
    End If
    
    ' Si se encontró algún carácter inválido, avisamos y retenemos el foco
    If Not esValido Then
        MsgBox "Debe ingresar el CUIL/CUIT solo con los números, sin guiones ni puntos.", vbExclamation, "Dato inválido"
        
        ' Selecciona todo el texto para facilitar la corrección
        txtCuit.SelStart = 0
        txtCuit.SelLength = Len(txtCuit.Text)
        
        ' Evita que el foco salga del TextBox
        Cancel = True
    End If
End Sub

Private Sub txtdomiciliocomercial_GotFocus()
    Me.txtdomiciliocomercial.BackColor = &HC0FFC0
End Sub

Private Sub txtdomiciliocomercial_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then
        KeyAscii = 0
        Me.txtpersonaatratar.SetFocus
    End If


End Sub

Private Sub txtdomiciliocomercial_LostFocus()

Me.txtdomiciliocomercial.BackColor = &H80000005

End Sub

Private Sub txtDomiciliolegal_GotFocus()

Me.txtDomiciliolegal.BackColor = &HC0FFC0



End Sub

Private Sub txtDomiciliolegal_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
    KeyAscii = 0
    txtlocalidad.SetFocus
End If


End Sub

Private Sub txtDomiciliolegal_LostFocus()

Me.txtDomiciliolegal.BackColor = &H80000005


End Sub

Private Sub txtEmail_GotFocus()

Me.txtEmail.BackColor = &HC0FFC0

End Sub

Private Sub txtEmail_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then
        KeyAscii = 0
        Me.txtpaguinaweb.SetFocus
    End If


End Sub

Private Sub txtEmail_LostFocus()

Me.txtEmail.BackColor = &H80000005

End Sub

Private Sub txtFAX_GotFocus()

Me.txtFAX.BackColor = &HC0FFC0


End Sub

Private Sub txtFAX_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then
        KeyAscii = 0
        Me.txtrubroprincipal.SetFocus
    End If


End Sub

Private Sub txtFAX_LostFocus()

Me.txtFAX.BackColor = &H80000005

End Sub

Private Sub txthorario_GotFocus()

Me.txthorario.BackColor = &HC0FFC0


End Sub

Private Sub txthorario_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then
        KeyAscii = 0
        Me.txtSucursales.SetFocus
    End If


End Sub

Private Sub txthorario_LostFocus()

Me.txthorario.BackColor = &H80000005

End Sub

Private Sub txtlocalidad_GotFocus()

Me.txtlocalidad.BackColor = &HC0FFC0




End Sub

Private Sub txtlocalidad_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
    KeyAscii = 0
    txtcodigopostal.SetFocus
End If


End Sub

Private Sub txtlocalidad_LostFocus()

Me.txtlocalidad.BackColor = &H80000005

End Sub

Private Sub txtNombre_GotFocus()

Me.txtNombre.BackColor = &HC0FFC0

End Sub

Private Sub txtNombre_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then
        KeyAscii = 0
        Me.txtCuit.SetFocus
    End If



End Sub

Private Sub txtNombre_LostFocus()

Me.txtNombre.BackColor = &H80000005

End Sub

Private Sub txtnombrefantasia_GotFocus()

Me.txtnombrefantasia.BackColor = &HC0FFC0

End Sub

Private Sub txtnombrefantasia_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then
        KeyAscii = 0
        Me.txtdomiciliocomercial.SetFocus
    End If


End Sub

Private Sub txtnombrefantasia_LostFocus()

Me.txtnombrefantasia.BackColor = &H80000005

End Sub

Private Sub txtnrocuitbusq_KeyPress(KeyAscii As Integer)

If InStr("0123456789-" & Chr(8), Chr(KeyAscii)) = 0 Then KeyAscii = 0



End Sub

Private Sub txtpaguinaweb_GotFocus()

Me.txtpaguinaweb.BackColor = &HC0FFC0



End Sub

Private Sub txtpaguinaweb_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then
        KeyAscii = 0
        Me.btnaddplancta.SetFocus
    End If


End Sub

Private Sub txtpaguinaweb_LostFocus()

Me.txtpaguinaweb.BackColor = &H80000005

End Sub

Private Sub txtpersonaatratar_GotFocus()

Me.txtpersonaatratar.BackColor = &HC0FFC0

End Sub

Private Sub txtpersonaatratar_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then
        KeyAscii = 0
        Me.txthorario.SetFocus
    End If


End Sub

Private Sub txtpersonaatratar_LostFocus()

Me.txtpersonaatratar.BackColor = &H80000005

End Sub

Private Sub txtrubroprincipal_GotFocus()

Me.txtrubroprincipal.BackColor = &HC0FFC0

End Sub

Private Sub txtrubroprincipal_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then
        KeyAscii = 0
        Me.txtrubrosecundario.SetFocus
    End If


End Sub

Private Sub txtrubroprincipal_LostFocus()

Me.txtrubroprincipal.BackColor = &H80000005

End Sub

Private Sub txtrubrosecundario_GotFocus()

Me.txtrubrosecundario.BackColor = &HC0FFC0

End Sub

Private Sub txtrubrosecundario_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then
        KeyAscii = 0
        Me.txtnombrefantasia.SetFocus
    End If


End Sub

Private Sub txtrubrosecundario_LostFocus()

Me.txtrubrosecundario.BackColor = &H80000005

End Sub

Private Sub txtSucursales_GotFocus()

Me.txtSucursales.BackColor = &HC0FFC0

End Sub

Private Sub txtsucursales_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then
        KeyAscii = 0
        Me.BtnAddTipoProveedor.SetFocus
    End If


End Sub

Private Sub txtsucursales_LostFocus()

Me.txtSucursales.BackColor = &H80000005

End Sub

Private Sub txttelefono_GotFocus()

Me.txttelefono.BackColor = &HC0FFC0


End Sub

Private Sub txtTelefono_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then
        KeyAscii = 0
        Me.txtFAX.SetFocus
    End If


End Sub

Private Function funcmbconvenio()
    
    With cmbconvenio
        .Clear
        .AddItem "Multilateral"
        .AddItem "Provincial-Local"
        '.Text = "Provincial-Local"
    End With

End Function

Private Sub txttelefono_LostFocus()
    Me.txttelefono.BackColor = &H80000005
End Sub

Private Function nombtipo(nTipo As Long) As String
Dim ssql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

'sSql = " SELECT PadronIIBB.Campo6, PadronIIBB.Campo4, PadronIIBB.Campo9 " & _
       " From PadronIIBB WHERE ((PadronIIBB.Campo4)= '" & cuitarbax & "')"

''rs.Open ssql, Conn, adOpenDynamic, adLockOptimistic

ssql = " SELECT TipoProveedor.Id, TipoProveedor.Descripcion From TipoProveedor " & _
       " WHERE  TipoProveedor.Id  = " & nTipo

rs.Open ssql, sConn, adLockOptimistic
If (rs.BOF And rs.EOF) = False Then
    nombtipo = rs.Fields!descripcion
Else
    nombtipo = ""
End If

rs.Close


End Function


Private Function nombPCtas(nTipo As Long) As String


Dim ssql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset


ssql = " SELECT CONT_Plan_Ctas.id, CONT_Plan_Ctas.CodCta, CONT_Plan_Ctas.Descripcion, CONT_Plan_Ctas.Rub_Cta, CONT_Plan_Ctas.Tipo, CONT_Plan_Ctas.Monetario " & _
       " From CONT_Plan_Ctas WHERE  CONT_Plan_Ctas.id  = " & nTipo


rs.Open ssql, sConn, adLockOptimistic

If (rs.BOF And rs.EOF) = False Then
    nombPCtas = rs.Fields!CodCta & " " & rs.Fields("Descripcion")
Else
    nombPCtas = ""
End If

rs.Close


End Function



Private Sub tabuladoresssss()
    
    txtNombre.TabIndex = 1
    txtCuit.TabIndex = 2
    txtDomiciliolegal.TabIndex = 3
    cmbIVA.TabIndex = 4
    txtlocalidad.TabIndex = 5
    txtcodigopostal.TabIndex = 6
    cmbprovincias.TabIndex = 7
    txttelefono.TabIndex = 8
    txtFAX.TabIndex = 9
    txtrubroprincipal.TabIndex = 10
    txtrubrosecundario.TabIndex = 11
    txtnombrefantasia.TabIndex = 12
    txtdomiciliocomercial.TabIndex = 13
    txtpersonaatratar.TabIndex = 14
    txthorario.TabIndex = 15
    TextNota.TabIndex = 16
    txtSucursales.TabIndex = 17
    BtnAddTipoProveedor.TabIndex = 18
    txtEmail.TabIndex = 19
    txtpaguinaweb.TabIndex = 20
    btnaddplancta.TabIndex = 21

End Sub







Private Function ObtenerCarpetaProveedor() As String

    Dim sCarpeta As String

    sCarpeta = Connectrpt & "Documentos\Proveedores\" & Trim(Me.txtCodigo.Text)

    If Dir$(sCarpeta, vbDirectory) = "" Then
        MkDir sCarpeta
    End If

    ObtenerCarpetaProveedor = sCarpeta

End Function



Private Sub AbrirDocumentoWord(ByVal sArchivo As String)

    Dim oWord As Object
    Dim oDoc As Object

    If Dir$(sArchivo) = "" Then

        Set oWord = CreateObject("Word.Application")

        Set oDoc = oWord.Documents.Add

        oDoc.SaveAs sArchivo

        oDoc.Close False

        oWord.Quit

        Set oDoc = Nothing
        Set oWord = Nothing

    End If

    ShellExecute Me.hwnd, "open", sArchivo, "", "", 1

End Sub











Private Sub CompletarDatosProveeA5(ByRef datos As TPadronA5)

    Dim conn As ADODB.Connection

    Dim codigoProvincia As String
    Dim descripcionProvincia As String

    On Error GoTo ControlError

    ' -----------------------------------------
    ' Abrimos la conexion con SQL Server
    ' -----------------------------------------

    Set conn = New ADODB.Connection

    conn.ConnectionString = Connect
    conn.Open

    ' -----------------------------------------
    ' Datos generales
    ' -----------------------------------------

    txtNombre.Text = datos.RazonSocial

    txtDomiciliolegal.Text = datos.Domicilio

    txtlocalidad.Text = datos.Localidad

    txtcodigopostal.Text = datos.CodigoPostal

    ' -----------------------------------------
    ' Condicion frente al IVA
    ' -----------------------------------------

    cmbIVA.ListIndex = datos.IndiceComboIVA

    ' -----------------------------------------
    ' Provincia
    ' -----------------------------------------

    If BuscarProvinciaA5( _
            conn, _
            datos.Provincia, _
            codigoProvincia, _
            descripcionProvincia) Then
        
        
        
        'lblprovincia.Caption = descripcionProvincia
        'lblIDprovincia.Caption = codigoProvincia
        
        
        cmbprovincias.Text = descripcionProvincia
        
        
        If txtlocalidad.Text = "" And codigoProvincia = 2 Then
            txtlocalidad.Text = "CAPITAL FEDERAL"
        End If
        
    Else

        
        MsgBox "Datos no encontrados  " & _
               datos.Provincia, vbExclamation

    End If

    ' -----------------------------------------
    ' Cerramos la conexion
    ' -----------------------------------------

    conn.Close
    Set conn = Nothing

    Exit Sub

ControlError:

    MsgBox "Error al completar los datos del cliente: " & _
           Err.Description, vbCritical

    On Error Resume Next

    If Not conn Is Nothing Then
        If conn.State <> adStateClosed Then conn.Close
    End If

    Set conn = Nothing

End Sub








Private Sub BuscarArcaDatosPorCUIT()
    Dim resultado As Boolean
    Dim mensaje As String
    Dim pathCrt As String
    Dim pathKey As String
    Dim datos As TPadronA5
    
    If Trim(txtCuit.Text) = "0" Then Exit Sub
  
    pathCrt = Connectrpt & "Certificados\FEcrt.crt"
    pathKey = Connectrpt & "Certificados\FEclave.key"
    
    'resultado = AutenticarWSAA(pathCrt, pathKey, "ws_sr_constancia_inscripcion", mensaje)
    
    resultado = AutenticarWSAASiNecesario(pathCrt, pathKey, _
                                      "ws_sr_constancia_inscripcion", mensaje)
        
    If Not resultado Then
        MsgBox mensaje, vbExclamation, "Error de autenticacion CUIT ARCA"
        Exit Sub
    End If

    If ConsultarPadronA5Datos(txtCuit.Text, datos, mensaje) Then
        Call CompletarDatosProveeA5(datos)
    Else
        MsgBox mensaje, vbExclamation
    End If

End Sub



