VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmABMCLIENTES 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Actualizacion de clientes"
   ClientHeight    =   8295
   ClientLeft      =   1410
   ClientTop       =   1395
   ClientWidth     =   12735
   Icon            =   "frmABMCLIENTES.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8295
   ScaleWidth      =   12735
   Begin VB.Frame Frame1 
      Height          =   1125
      Left            =   240
      TabIndex        =   119
      Top             =   6600
      Width           =   12375
      Begin VB.Frame Framecomandos 
         Height          =   495
         Left            =   120
         TabIndex        =   128
         Top             =   240
         Width           =   1935
         Begin VB.CommandButton MOVERS 
            Height          =   315
            Index           =   1
            Left            =   480
            Picture         =   "frmABMCLIENTES.frx":0442
            Style           =   1  'Graphical
            TabIndex        =   132
            ToolTipText     =   "Anterior registro"
            Top             =   130
            Width           =   435
         End
         Begin VB.CommandButton MOVERS 
            Height          =   315
            Index           =   3
            Left            =   1440
            Picture         =   "frmABMCLIENTES.frx":058C
            Style           =   1  'Graphical
            TabIndex        =   131
            ToolTipText     =   "Ultimo registro"
            Top             =   130
            Width           =   435
         End
         Begin VB.CommandButton MOVERS 
            Height          =   315
            Index           =   0
            Left            =   60
            Picture         =   "frmABMCLIENTES.frx":06D6
            Style           =   1  'Graphical
            TabIndex        =   130
            ToolTipText     =   "Primer registro"
            Top             =   130
            Width           =   435
         End
         Begin VB.CommandButton MOVERS 
            Height          =   315
            Index           =   2
            Left            =   1020
            Picture         =   "frmABMCLIENTES.frx":0820
            Style           =   1  'Graphical
            TabIndex        =   129
            ToolTipText     =   "Proximo registro"
            Top             =   130
            Width           =   435
         End
      End
      Begin VB.CommandButton btnAlta 
         Caption         =   "&Alta"
         Height          =   840
         Left            =   7440
         Picture         =   "frmABMCLIENTES.frx":096A
         Style           =   1  'Graphical
         TabIndex        =   127
         Top             =   120
         Width           =   870
      End
      Begin VB.CommandButton btnBaja 
         Caption         =   "Eliminar"
         Height          =   840
         Left            =   9360
         Picture         =   "frmABMCLIENTES.frx":0EF4
         Style           =   1  'Graphical
         TabIndex        =   126
         Top             =   120
         Width           =   870
      End
      Begin VB.CommandButton btnModificacion 
         Caption         =   "Modificar"
         Height          =   840
         Left            =   8400
         Picture         =   "frmABMCLIENTES.frx":103E
         Style           =   1  'Graphical
         TabIndex        =   125
         Top             =   120
         Width           =   870
      End
      Begin VB.CommandButton btnGuardar 
         Caption         =   "Guardar"
         Height          =   840
         Left            =   10320
         Picture         =   "frmABMCLIENTES.frx":1188
         Style           =   1  'Graphical
         TabIndex        =   124
         Top             =   120
         Width           =   870
      End
      Begin VB.CommandButton btnCancelar 
         Cancel          =   -1  'True
         Caption         =   "Cerrar"
         Height          =   840
         Left            =   11280
         Picture         =   "frmABMCLIENTES.frx":12D2
         Style           =   1  'Graphical
         TabIndex        =   123
         Top             =   120
         Width           =   870
      End
      Begin VB.CommandButton btncorreo 
         Caption         =   "E-mail"
         Height          =   840
         Left            =   12720
         Picture         =   "frmABMCLIENTES.frx":141C
         Style           =   1  'Graphical
         TabIndex        =   122
         Top             =   1680
         Width           =   870
      End
      Begin VB.CommandButton btnwordfile 
         Caption         =   "Word"
         Height          =   840
         Left            =   13440
         Picture         =   "frmABMCLIENTES.frx":1726
         Style           =   1  'Graphical
         TabIndex        =   121
         Top             =   480
         Width           =   870
      End
      Begin VB.CommandButton btnExcelfile 
         Caption         =   "Excel"
         Height          =   840
         Left            =   13920
         Picture         =   "frmABMCLIENTES.frx":2C18
         Style           =   1  'Graphical
         TabIndex        =   120
         Top             =   1920
         Width           =   870
      End
      Begin VB.Label lblFlato 
         BackColor       =   &H80000007&
         BorderStyle     =   1  'Fixed Single
         Height          =   375
         Left            =   3720
         TabIndex        =   133
         Top             =   360
         Visible         =   0   'False
         Width           =   495
      End
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   6375
      Left            =   240
      TabIndex        =   0
      Top             =   120
      Width           =   12255
      _ExtentX        =   21616
      _ExtentY        =   11245
      _Version        =   393216
      Style           =   1
      Tabs            =   4
      TabHeight       =   520
      TabCaption(0)   =   "Ficha"
      TabPicture(0)   =   "frmABMCLIENTES.frx":305A
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Frameficha"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "BtnFormularioAFIP"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "BtnFormularioArba"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).ControlCount=   3
      TabCaption(1)   =   "Artículos"
      TabPicture(1)   =   "frmABMCLIENTES.frx":3076
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Label26"
      Tab(1).Control(1)=   "Frame2"
      Tab(1).ControlCount=   2
      TabCaption(2)   =   "Descuentos por Rubros y Sub Rubros"
      TabPicture(2)   =   "frmABMCLIENTES.frx":3092
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "lblCargando"
      Tab(2).Control(1)=   "GrdDescSubRubros"
      Tab(2).Control(2)=   "GrdDesc"
      Tab(2).Control(3)=   "sttCargando"
      Tab(2).Control(4)=   "BtnFijarRubroXX"
      Tab(2).Control(5)=   "BtnFijarRubro15"
      Tab(2).Control(6)=   "BtnFijarRubro10"
      Tab(2).Control(7)=   "txtDesc"
      Tab(2).Control(8)=   "BtnFijarSubRubroXX"
      Tab(2).Control(9)=   "BtnFijarSubRubro15"
      Tab(2).Control(10)=   "BtnFijarSubRubro10"
      Tab(2).Control(11)=   "txtDescSubRubro"
      Tab(2).ControlCount=   12
      TabCaption(3)   =   "Busqueda"
      TabPicture(3)   =   "frmABMCLIENTES.frx":30AE
      Tab(3).ControlEnabled=   0   'False
      Tab(3).Control(0)=   "Frame3"
      Tab(3).Control(1)=   "DataGrid1"
      Tab(3).Control(2)=   "AdoControlBus"
      Tab(3).Control(3)=   "Lblidbus"
      Tab(3).ControlCount=   4
      Begin VB.TextBox txtDescSubRubro 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         Height          =   315
         Left            =   -65880
         TabIndex        =   134
         Top             =   840
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.CommandButton BtnFijarSubRubro10 
         Caption         =   "Fijar 10 %"
         Height          =   375
         Left            =   -68400
         TabIndex        =   118
         Top             =   5760
         Width           =   975
      End
      Begin VB.CommandButton BtnFijarSubRubro15 
         Caption         =   "Fijar 15 %"
         Height          =   375
         Left            =   -69360
         TabIndex        =   117
         Top             =   5760
         Width           =   975
      End
      Begin VB.CommandButton BtnFijarSubRubroXX 
         Caption         =   "Fijar  x %"
         Height          =   375
         Left            =   -67440
         TabIndex        =   116
         Top             =   5760
         Width           =   975
      End
      Begin VB.TextBox txtDesc 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         Height          =   315
         Left            =   -68040
         TabIndex        =   112
         Top             =   840
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.CommandButton BtnFijarRubro10 
         Caption         =   "Fijar 10 %"
         Height          =   375
         Left            =   -73920
         TabIndex        =   110
         Top             =   5760
         Width           =   975
      End
      Begin VB.CommandButton BtnFijarRubro15 
         Caption         =   "Fijar 15 %"
         Height          =   375
         Left            =   -74880
         TabIndex        =   109
         Top             =   5760
         Width           =   975
      End
      Begin VB.CommandButton BtnFijarRubroXX 
         Caption         =   "Fijar  x %"
         Height          =   375
         Left            =   -72960
         TabIndex        =   108
         Top             =   5760
         Width           =   975
      End
      Begin VB.Frame Frame3 
         Height          =   1335
         Left            =   -74880
         TabIndex        =   95
         Top             =   720
         Width           =   11775
         Begin VB.TextBox txtbusqlocalidad 
            Height          =   285
            Left            =   5040
            MaxLength       =   13
            TabIndex        =   139
            Top             =   960
            Width           =   1900
         End
         Begin VB.TextBox txtBusDireccion 
            Height          =   285
            Left            =   2160
            MaxLength       =   13
            TabIndex        =   137
            Top             =   960
            Width           =   2745
         End
         Begin VB.TextBox txtbuscocuit 
            Height          =   285
            Left            =   5040
            MaxLength       =   13
            TabIndex        =   101
            Top             =   360
            Width           =   1935
         End
         Begin VB.TextBox txtBusRazon 
            Height          =   315
            Left            =   1200
            MaxLength       =   100
            TabIndex        =   100
            Top             =   360
            Width           =   3720
         End
         Begin VB.TextBox txtBusCli 
            Height          =   315
            Left            =   135
            MaxLength       =   15
            TabIndex        =   99
            Top             =   360
            Width           =   960
         End
         Begin VB.TextBox txtbuscotelefono 
            Height          =   285
            Left            =   120
            MaxLength       =   13
            TabIndex        =   98
            Top             =   960
            Width           =   1900
         End
         Begin VB.CommandButton Command1 
            Caption         =   "Buscar"
            Height          =   900
            Left            =   10560
            Picture         =   "frmABMCLIENTES.frx":30CA
            Style           =   1  'Graphical
            TabIndex        =   97
            Top             =   240
            Width           =   975
         End
         Begin VB.CommandButton Command2 
            Height          =   900
            Left            =   9480
            Picture         =   "frmABMCLIENTES.frx":36C7
            Style           =   1  'Graphical
            TabIndex        =   96
            Top             =   240
            Width           =   975
         End
         Begin VB.Label Label32 
            Caption         =   "Localidad:"
            Height          =   255
            Left            =   5040
            TabIndex        =   140
            Top             =   720
            Width           =   855
         End
         Begin VB.Label Label31 
            Caption         =   "Dirección:"
            Height          =   255
            Left            =   2160
            TabIndex        =   138
            Top             =   720
            Width           =   855
         End
         Begin VB.Label Label20 
            AutoSize        =   -1  'True
            Caption         =   "CUIT"
            Height          =   195
            Left            =   5040
            TabIndex        =   105
            Top             =   120
            Width           =   375
         End
         Begin VB.Label lbl 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Razón Social"
            Height          =   195
            Index           =   19
            Left            =   1200
            TabIndex        =   104
            Top             =   120
            Width           =   945
         End
         Begin VB.Label Label18 
            AutoSize        =   -1  'True
            Caption         =   "Codigo"
            Height          =   195
            Left            =   120
            TabIndex        =   103
            Top             =   120
            Width           =   495
         End
         Begin VB.Label Label2 
            Caption         =   "Tel:"
            Height          =   255
            Left            =   120
            TabIndex        =   102
            Top             =   720
            Width           =   375
         End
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
         Left            =   13920
         TabIndex        =   89
         Top             =   1080
         Width           =   975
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
         Left            =   14400
         TabIndex        =   88
         Top             =   1920
         Width           =   855
      End
      Begin VB.Frame Frame2 
         Height          =   4215
         Left            =   -74880
         TabIndex        =   40
         Top             =   1260
         Width           =   9855
         Begin VB.CommandButton Command6 
            BackColor       =   &H00C0C0C0&
            Caption         =   "&Guardar Cambios"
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
            Left            =   7800
            Style           =   1  'Graphical
            TabIndex        =   45
            Top             =   3720
            Width           =   1815
         End
         Begin VB.CommandButton btnQuitsectores 
            BackColor       =   &H00C0C0C0&
            Caption         =   "&Quitar"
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
            Left            =   1080
            Style           =   1  'Graphical
            TabIndex        =   42
            Top             =   3720
            Width           =   975
         End
         Begin VB.CommandButton btnAddsectores 
            BackColor       =   &H00C0C0C0&
            Caption         =   "&Agregar"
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
            Left            =   120
            Style           =   1  'Graphical
            TabIndex        =   41
            Top             =   3720
            Width           =   975
         End
         Begin MSFlexGridLib.MSFlexGrid Grid 
            Height          =   3615
            Left            =   120
            TabIndex        =   43
            Top             =   120
            Width           =   9615
            _ExtentX        =   16960
            _ExtentY        =   6376
            _Version        =   393216
         End
      End
      Begin VB.CommandButton btnBuscar 
         Caption         =   "Buscar"
         Height          =   900
         Left            =   -65760
         Picture         =   "frmABMCLIENTES.frx":4915
         Style           =   1  'Graphical
         TabIndex        =   22
         Top             =   840
         Width           =   1215
      End
      Begin VB.Frame Frameficha 
         Height          =   5535
         Left            =   120
         TabIndex        =   1
         Top             =   660
         Width           =   11775
         Begin VB.TextBox txtfechadealta 
            Height          =   315
            Left            =   8040
            MaxLength       =   30
            TabIndex        =   135
            Top             =   4080
            Width           =   2055
         End
         Begin VB.CheckBox ChkABASTO 
            Caption         =   "Cliente para presentar ABASTO"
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
            Left            =   8880
            TabIndex        =   94
            Top             =   6840
            Width           =   3135
         End
         Begin VB.TextBox TextTE 
            DataSource      =   "DataActCli"
            Height          =   315
            Left            =   4200
            MaxLength       =   20
            TabIndex        =   86
            Top             =   1920
            Width           =   1935
         End
         Begin VB.Frame Framedatosfiscales 
            BackColor       =   &H00C0E0FF&
            Caption         =   "Datos de Facturación"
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
            Left            =   2880
            TabIndex        =   68
            Top             =   0
            Width           =   8895
            Begin VB.CommandButton Command5 
               Caption         =   "..."
               Height          =   315
               Left            =   3480
               Picture         =   "frmABMCLIENTES.frx":4F12
               TabIndex        =   142
               Top             =   720
               Width           =   250
            End
            Begin VB.CommandButton btnaddprovincia 
               Caption         =   "..."
               Height          =   300
               Left            =   8520
               Picture         =   "frmABMCLIENTES.frx":51DE
               TabIndex        =   82
               Top             =   1440
               Width           =   250
            End
            Begin VB.TextBox TextRazSoc 
               BackColor       =   &H00FFFFFF&
               DataSource      =   "DataActCli"
               Height          =   315
               Left            =   2760
               MaxLength       =   100
               TabIndex        =   74
               Top             =   360
               Width           =   6015
            End
            Begin VB.TextBox TextLocal 
               DataSource      =   "DataActCli"
               Height          =   315
               Left            =   5160
               MaxLength       =   30
               TabIndex        =   73
               Top             =   1080
               Width           =   2415
            End
            Begin VB.TextBox TextCodigoPos 
               Height          =   315
               Left            =   8040
               MaxLength       =   25
               TabIndex        =   72
               Top             =   1080
               Width           =   735
            End
            Begin VB.ComboBox ComboIva 
               BackColor       =   &H00FFFFFF&
               DataSource      =   "DataActCli"
               Height          =   360
               Left            =   1320
               Style           =   2  'Dropdown List
               TabIndex        =   71
               Top             =   1080
               Width           =   2415
            End
            Begin VB.TextBox txtcuit 
               DataSource      =   "DataActCli"
               Height          =   315
               Left            =   1320
               MaxLength       =   13
               TabIndex        =   70
               Top             =   720
               Width           =   2175
            End
            Begin VB.TextBox txtdomfiscal 
               DataSource      =   "DataActCli"
               Height          =   315
               Left            =   5160
               MaxLength       =   50
               TabIndex        =   69
               Top             =   720
               Width           =   3615
            End
            Begin VB.Label Label15 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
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
               Height          =   240
               Left            =   4100
               TabIndex        =   85
               Top             =   1440
               Width           =   1000
            End
            Begin VB.Label lblprovincia 
               BackColor       =   &H00FFFFFF&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   5160
               TabIndex        =   84
               Top             =   1440
               Width           =   3375
            End
            Begin VB.Label lblIDprovincia 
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
               Height          =   195
               Left            =   4800
               TabIndex        =   83
               Top             =   1560
               Visible         =   0   'False
               Width           =   1095
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Cliente:"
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
               Left            =   360
               TabIndex        =   81
               Top             =   360
               Width           =   795
            End
            Begin VB.Label Label3 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "Dom. fiscal:"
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
               Left            =   4100
               TabIndex        =   80
               Top             =   720
               Width           =   1000
            End
            Begin VB.Label Label4 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Loc:"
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
               Left            =   4100
               TabIndex        =   79
               Top             =   1080
               Width           =   1000
            End
            Begin VB.Label Label8 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "Cond. I.V.A:"
               DataSource      =   "DataActCli"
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
               Left            =   0
               TabIndex        =   78
               Top             =   1080
               Width           =   1200
            End
            Begin VB.Label Label5 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "C. P."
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
               Left            =   7560
               TabIndex        =   77
               Top             =   1080
               Width           =   435
            End
            Begin VB.Label Label9 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "CUIL/CUIT:"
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
               Left            =   240
               TabIndex        =   76
               Top             =   720
               Width           =   1005
            End
            Begin VB.Label lblcodigo 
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
               Left            =   1320
               TabIndex        =   75
               Top             =   360
               Width           =   975
            End
         End
         Begin VB.Frame Frame5 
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
            Height          =   855
            Left            =   240
            TabIndex        =   62
            Top             =   6840
            Width           =   4935
            Begin VB.TextBox txtPercGanancia 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   3480
               TabIndex        =   93
               Text            =   "0.00"
               Top             =   480
               Width           =   855
            End
            Begin VB.TextBox TxtPercIIBB 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   2520
               TabIndex        =   92
               Text            =   "0.00"
               Top             =   480
               Width           =   855
            End
            Begin VB.TextBox TxtPercIVA 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   1560
               TabIndex        =   91
               Text            =   "0.00"
               Top             =   480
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
               TabIndex        =   65
               Top             =   120
               Width           =   855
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
               TabIndex        =   64
               Top             =   120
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
               TabIndex        =   63
               Top             =   120
               Width           =   1335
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
               TabIndex        =   90
               Top             =   480
               Width           =   1455
            End
         End
         Begin VB.ComboBox cmbconvenio 
            Height          =   315
            Left            =   9480
            Style           =   2  'Dropdown List
            TabIndex        =   61
            Top             =   6480
            Width           =   2175
         End
         Begin VB.TextBox txtSucursales 
            Height          =   315
            Left            =   2160
            MaxLength       =   50
            TabIndex        =   60
            Top             =   4440
            Width           =   3855
         End
         Begin VB.TextBox txtPaginaweb 
            Height          =   315
            Left            =   8040
            MaxLength       =   50
            TabIndex        =   58
            Top             =   3720
            Width           =   3615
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
            TabIndex        =   56
            Top             =   0
            Width           =   2655
            Begin MSComDlg.CommonDialog Dlg 
               Left            =   0
               Top             =   1080
               _ExtentX        =   847
               _ExtentY        =   847
               _Version        =   393216
               CancelError     =   -1  'True
               DefaultExt      =   "*.jpg;*.jpeg"
               DialogTitle     =   "Seleccione la imagen a cargar"
               Filter          =   "*.jpg;*.jpeg"
            End
            Begin VB.Image ImgVISTA 
               Height          =   1455
               Left            =   360
               Stretch         =   -1  'True
               Top             =   240
               Width           =   2055
            End
         End
         Begin VB.CommandButton btnDelImg 
            Caption         =   "-"
            Height          =   315
            Left            =   480
            TabIndex        =   55
            Top             =   1800
            Width           =   315
         End
         Begin VB.CommandButton btnAddImg 
            Caption         =   "+"
            Height          =   315
            Left            =   120
            TabIndex        =   54
            Top             =   1800
            Width           =   315
         End
         Begin VB.CommandButton btnadddia 
            Height          =   300
            Left            =   7920
            Picture         =   "frmABMCLIENTES.frx":54AA
            Style           =   1  'Graphical
            TabIndex        =   51
            Top             =   6720
            Width           =   250
         End
         Begin VB.CommandButton btnquitar 
            Caption         =   "-"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   24
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   300
            Left            =   8160
            TabIndex        =   50
            Top             =   6720
            Width           =   255
         End
         Begin VB.TextBox txtcodigocliente 
            DataSource      =   "DataActCli"
            Height          =   315
            Left            =   13080
            MaxLength       =   50
            TabIndex        =   48
            Top             =   3720
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.CommandButton btnquitartransporte 
            Caption         =   "-"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   24
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   300
            Left            =   11400
            TabIndex        =   47
            Top             =   2640
            Width           =   255
         End
         Begin VB.CommandButton btnquitarvendedor 
            Caption         =   "-"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   24
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   300
            Left            =   11400
            TabIndex        =   46
            Top             =   3000
            Width           =   255
         End
         Begin VB.CommandButton btnaddtransporte 
            Caption         =   "..."
            Height          =   300
            Left            =   11160
            Picture         =   "frmABMCLIENTES.frx":5776
            TabIndex        =   39
            Top             =   2640
            Width           =   250
         End
         Begin VB.CommandButton btnaddprodeentrega 
            Caption         =   "..."
            Height          =   300
            Left            =   4560
            Picture         =   "frmABMCLIENTES.frx":5A42
            TabIndex        =   38
            Top             =   3720
            Width           =   250
         End
         Begin VB.CommandButton btnaddvendedor 
            Caption         =   ".."
            Height          =   300
            Left            =   11160
            Picture         =   "frmABMCLIENTES.frx":5D0E
            TabIndex        =   37
            Top             =   3000
            Width           =   250
         End
         Begin VB.TextBox txtcomision 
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
            Left            =   7440
            MaxLength       =   50
            TabIndex        =   30
            Top             =   7680
            Visible         =   0   'False
            Width           =   975
         End
         Begin VB.CheckBox CheckActivoSN 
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
            Height          =   315
            Left            =   6360
            TabIndex        =   28
            Top             =   4920
            Width           =   1335
         End
         Begin VB.TextBox txtLUGARDEENTREGA 
            DataSource      =   "DataActCli"
            Height          =   315
            Left            =   2160
            MaxLength       =   50
            TabIndex        =   27
            Top             =   3360
            Width           =   3975
         End
         Begin VB.ComboBox cmbpagos 
            Height          =   360
            Left            =   8040
            Style           =   2  'Dropdown List
            TabIndex        =   11
            Top             =   2280
            Width           =   3615
         End
         Begin VB.TextBox TextRubroSec 
            Height          =   315
            Left            =   4200
            MaxLength       =   30
            TabIndex        =   10
            Top             =   3000
            Width           =   1935
         End
         Begin VB.TextBox TextRubroPpal 
            DataSource      =   "DataActCli"
            Height          =   315
            Left            =   4200
            MaxLength       =   30
            TabIndex        =   9
            Top             =   2640
            Width           =   1935
         End
         Begin VB.TextBox TextPersTrat 
            DataSource      =   "DataActCli"
            Height          =   315
            Left            =   2160
            MaxLength       =   50
            TabIndex        =   8
            Top             =   4080
            Width           =   2055
         End
         Begin VB.TextBox TextDomCom 
            DataSource      =   "DataActCli"
            Height          =   315
            Left            =   8040
            MaxLength       =   50
            TabIndex        =   7
            Top             =   1920
            Width           =   3615
         End
         Begin VB.TextBox TextNota 
            DataSource      =   "DataActCli"
            Height          =   555
            Left            =   1440
            MaxLength       =   50
            TabIndex        =   6
            Top             =   4800
            Width           =   4575
         End
         Begin VB.TextBox TextEmail 
            Height          =   315
            Left            =   8040
            MaxLength       =   50
            TabIndex        =   5
            Top             =   3360
            Width           =   3615
         End
         Begin VB.ComboBox ComboLista 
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
            Left            =   3960
            Style           =   2  'Dropdown List
            TabIndex        =   4
            Top             =   7680
            Visible         =   0   'False
            Width           =   1815
         End
         Begin VB.TextBox TextHorario 
            Height          =   315
            Left            =   4920
            MaxLength       =   20
            TabIndex        =   3
            Top             =   4080
            Width           =   1095
         End
         Begin VB.TextBox TextFax 
            Height          =   315
            Left            =   4200
            MaxLength       =   20
            TabIndex        =   2
            Top             =   2280
            Width           =   1935
         End
         Begin VB.Label Label29 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Fecha de Alta:"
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
            Left            =   6720
            TabIndex        =   136
            Top             =   4080
            Width           =   1260
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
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
            Height          =   240
            Left            =   3000
            TabIndex        =   87
            Top             =   1920
            Width           =   1200
         End
         Begin VB.Label Label30 
            BackStyle       =   0  'Transparent
            Caption         =   "Dom. Comercial:"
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
            Left            =   6600
            TabIndex        =   67
            Top             =   1920
            Width           =   1515
         End
         Begin VB.Label Label28 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Situacion ante Ingresos Brutos:"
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
            TabIndex        =   66
            Top             =   7680
            Width           =   2685
         End
         Begin VB.Label Label27 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Sucursales:"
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
            Left            =   135
            TabIndex        =   59
            Top             =   4440
            Width           =   1995
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Pagina Web:"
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
            Left            =   6600
            TabIndex        =   57
            Top             =   3720
            Width           =   1395
         End
         Begin VB.Label lblnombdia 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   5520
            TabIndex        =   53
            Top             =   6720
            Width           =   2415
         End
         Begin VB.Label iddia 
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
            Height          =   315
            Left            =   5280
            TabIndex        =   52
            Top             =   6720
            Visible         =   0   'False
            Width           =   375
         End
         Begin VB.Label Label21 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Dia:"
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
            Left            =   3720
            TabIndex        =   49
            Top             =   6840
            Width           =   1200
         End
         Begin VB.Label LBLIDVENDEDOR 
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
            Height          =   315
            Left            =   7560
            TabIndex        =   36
            Top             =   3000
            Width           =   495
         End
         Begin VB.Label LBLIDTRANSPORTE 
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
            Height          =   315
            Left            =   7800
            TabIndex        =   35
            Top             =   2640
            Visible         =   0   'False
            Width           =   255
         End
         Begin VB.Label lblIDPROVDEENTREGA 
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
            Height          =   315
            Left            =   2640
            TabIndex        =   34
            Top             =   3720
            Visible         =   0   'False
            Width           =   375
         End
         Begin VB.Label lblTRANSPORTE 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   8040
            TabIndex        =   33
            Top             =   2640
            Width           =   3135
         End
         Begin VB.Label lblVENDEDOR 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   8040
            TabIndex        =   32
            Top             =   3000
            Width           =   3135
         End
         Begin VB.Label LBLPROVDEENTREGA 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   2160
            TabIndex        =   31
            Top             =   3720
            Width           =   2415
         End
         Begin VB.Label Label22 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Comision"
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
            Left            =   6120
            TabIndex        =   29
            Top             =   7680
            Visible         =   0   'False
            Width           =   1305
         End
         Begin VB.Label Label25 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Pcia. de Entrega:"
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
            Left            =   330
            TabIndex        =   26
            Top             =   3720
            Width           =   1800
         End
         Begin VB.Label Label23 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Lugar de Entrega:"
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
            Left            =   135
            TabIndex        =   25
            Top             =   3360
            Width           =   1995
         End
         Begin VB.Label Label24 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Transporte:"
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
            Left            =   6600
            TabIndex        =   24
            Top             =   2640
            Width           =   1395
         End
         Begin VB.Label Label16 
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
            Height          =   240
            Left            =   6120
            TabIndex        =   23
            Top             =   3000
            Width           =   1395
         End
         Begin VB.Label Label19 
            Alignment       =   1  'Right Justify
            Caption         =   "Cond. Pago:"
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
            Left            =   6600
            TabIndex        =   20
            Top             =   2280
            Width           =   1395
         End
         Begin VB.Label Label37 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Nota:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Left            =   360
            TabIndex        =   19
            Top             =   4800
            Width           =   1035
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Fax:"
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
            Left            =   2880
            TabIndex        =   18
            Top             =   2280
            Width           =   1200
         End
         Begin VB.Label Label40 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "E-mail:"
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
            Left            =   6600
            TabIndex        =   17
            Top             =   3360
            Width           =   1395
         End
         Begin VB.Label Label14 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Rubro Sec.:"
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
            Left            =   2760
            TabIndex        =   16
            Top             =   3000
            Width           =   1395
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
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
            Height          =   195
            Left            =   4200
            TabIndex        =   15
            Top             =   4080
            Width           =   720
         End
         Begin VB.Label Label41 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Lista:"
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
            Left            =   2715
            TabIndex        =   14
            Top             =   7680
            Visible         =   0   'False
            Width           =   1200
         End
         Begin VB.Label Label13 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Rubro Ppal.:"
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
            Left            =   2400
            TabIndex        =   13
            Top             =   2640
            Width           =   1800
         End
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Pers. Trat.:"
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
            Left            =   135
            TabIndex        =   12
            Top             =   4080
            Width           =   1995
         End
      End
      Begin MSComctlLib.ListView lvos 
         Height          =   4215
         Left            =   -74880
         TabIndex        =   21
         Top             =   2040
         Width           =   10335
         _ExtentX        =   18230
         _ExtentY        =   7435
         View            =   3
         LabelEdit       =   1
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         FullRowSelect   =   -1  'True
         GridLines       =   -1  'True
         _Version        =   393217
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         BorderStyle     =   1
         Appearance      =   1
         NumItems        =   6
         BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            Text            =   "Codigo"
            Object.Width           =   1764
         EndProperty
         BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   1
            Text            =   "Razón Social"
            Object.Width           =   7585
         EndProperty
         BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   2
            Text            =   "Dirección"
            Object.Width           =   5821
         EndProperty
         BeginProperty ColumnHeader(4) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   3
            Text            =   "Telefono"
            Object.Width           =   2999
         EndProperty
         BeginProperty ColumnHeader(5) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   4
            Text            =   "IVA"
            Object.Width           =   2540
         EndProperty
         BeginProperty ColumnHeader(6) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   5
            Text            =   "CUIT"
            Object.Width           =   2822
         EndProperty
      End
      Begin MSDataGridLib.DataGrid DataGrid1 
         Height          =   4095
         Left            =   -74880
         TabIndex        =   106
         Top             =   2160
         Width           =   11775
         _ExtentX        =   20770
         _ExtentY        =   7223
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
      Begin MSAdodcLib.Adodc AdoControlBus 
         Height          =   330
         Left            =   -72360
         Top             =   7680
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
      Begin MSComctlLib.ProgressBar sttCargando 
         Height          =   255
         Left            =   -74040
         TabIndex        =   111
         Top             =   960
         Visible         =   0   'False
         Width           =   3615
         _ExtentX        =   6376
         _ExtentY        =   450
         _Version        =   393216
         BorderStyle     =   1
         Appearance      =   0
      End
      Begin MSFlexGridLib.MSFlexGrid GrdDesc 
         Height          =   4335
         Left            =   -74880
         TabIndex        =   113
         Top             =   1320
         Width           =   5055
         _ExtentX        =   8916
         _ExtentY        =   7646
         _Version        =   393216
         RowHeightMin    =   315
         Appearance      =   0
      End
      Begin MSFlexGridLib.MSFlexGrid GrdDescSubRubros 
         Height          =   4335
         Left            =   -69360
         TabIndex        =   115
         Top             =   1320
         Width           =   5055
         _ExtentX        =   8916
         _ExtentY        =   7646
         _Version        =   393216
         RowHeightMin    =   315
         Appearance      =   0
      End
      Begin VB.Label lblCargando 
         Caption         =   "Cargando"
         Height          =   255
         Left            =   -74880
         TabIndex        =   114
         Top             =   960
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.Label Lblidbus 
         Caption         =   "Label9"
         DataField       =   "id"
         DataSource      =   "AdoControlBus"
         Height          =   255
         Left            =   -74760
         TabIndex        =   107
         Top             =   7680
         Width           =   1815
      End
      Begin VB.Label Label26 
         BackColor       =   &H00C0FFFF&
         Caption         =   "Precios por Clientes"
         BeginProperty Font 
            Name            =   "Arial Black"
            Size            =   8.25
            Charset         =   0
            Weight          =   900
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   495
         Left            =   -74880
         TabIndex        =   44
         Top             =   780
         Width           =   4455
      End
   End
   Begin VB.Label lblcodigoautorizacion 
      BorderStyle     =   1  'Fixed Single
      Caption         =   "0"
      Height          =   255
      Left            =   11640
      TabIndex        =   141
      Top             =   9000
      Width           =   855
   End
   Begin VB.Menu menurubros 
      Caption         =   "Rubros"
   End
   Begin VB.Menu BtnSubRubross 
      Caption         =   "Sub. Rubros"
   End
End
Attribute VB_Name = "frmABMCLIENTES"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim f As String

Const Allcliente = "SELECT * FROM Clientes  ORDER BY CodCli "


Dim conn As New ADODB.Connection
'Dim sConn As New ADODB.Connection

Dim rscliente As New ADODB.Recordset
Dim rs As New ADODB.Recordset
Dim rsAux As New ADODB.Recordset


Dim lNew As Boolean
Dim lFirstActivate As Boolean

'Dim vcodigo As Integer
'Dim rutaimg As String



Dim Id As Long
Dim modif As Boolean



Dim padronSN As Boolean



Dim lInEdit As Boolean

Dim Rutaexcel As String
Dim rutaword As String
Dim rutaPDFTXT As String


Dim rutaPDFARBA As String
Dim rutaPDFAFIP As String
Dim rutaimg As String







Private Sub btnadddia_Click()

OPIMPRIMIR = "DIA_ABM_CLIENTE"
frmBUS_Dias.Show vbModal
OPIMPRIMIR = ""



End Sub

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

Private Sub btnaddprodeentrega_Click()
    
    OPBusqueda = "PROVINCIAAFICHADEENTREGAA"
    frmABMPROV.Show vbModal
    OPBusqueda = ""
    TextPersTrat.SetFocus

End Sub

Private Sub btnaddprodeentrega_GotFocus()
    LBLPROVDEENTREGA.BackColor = &HC0FFC0
End Sub

Private Sub btnaddprodeentrega_LostFocus()
    LBLPROVDEENTREGA.BackColor = &H80000005
End Sub

Private Sub btnaddprovincia_Click()
    OPBusqueda = "PROVINCIAAFICHA"
    frmABMPROV.Show vbModal
    OPBusqueda = ""
    TextTE.SetFocus
End Sub

Private Sub btnaddprovincia_GotFocus()
    lblprovincia.BackColor = &HC0FFC0
End Sub

Private Sub btnaddprovincia_LostFocus()
    lblprovincia.BackColor = &H80000005
End Sub

Private Sub btnAddsectores_Click()

frmBUSPRODUCTOS.Show vbModal



End Sub

Private Sub btnaddtransporte_Click()

OPBusqueda = "TRANSPORTEXCLIENTE"
frmTransportes.Show vbModal
OPBusqueda = ""

btnaddvendedor.SetFocus



End Sub

Private Sub btnaddtransporte_GotFocus()

lblTRANSPORTE.BackColor = &HC0FFC0


End Sub

Private Sub btnaddtransporte_LostFocus()

lblTRANSPORTE.BackColor = &H80000005


End Sub

Private Sub btnaddvendedor_Click()
    
    
OPBusqueda = "VENDEDORXCLIENTE"
frmABMVENDEDORES.Show vbModal
OPBusqueda = ""


TextEmail.SetFocus

    
    
    
    
    
End Sub

Private Sub btnaddvendedor_GotFocus()

lblvendedor.BackColor = &HC0FFC0


End Sub

Private Sub btnaddvendedor_LostFocus()


lblvendedor.BackColor = &H80000005



End Sub

Private Sub btnAlta_Click()
    modif = False
    Call ResetVars
    Call EnableEdit(True)
    Me.Lblcodigo.Caption = Nrocodigonew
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
    .lblDestino.Caption = "ABMClienteDEL"
    .Show vbModal
End With
    
    
If lblcodigoautorizacion.Caption = "4007" Then
    
    If MsgBox("¿Confirma Eliminar?", vbYesNo + vbInformation, "Atencion") = vbYes Then
        ssql = " DELETE  From Clientes WHERE  Clientes.id  = " & Id
        conn.Execute ssql
        rscliente.Close
    
        rscliente.Open Allcliente, conn, adOpenDynamic, adLockOptimistic
    
        Call ResetVars
        Call EnableEdit(False)
        If (rscliente.BOF And rscliente.EOF) = False Then
            Call MostrarRegistro
        End If
    End If
End If



End Sub

Private Sub btnCancelar_Click()
If lInEdit Then
    ADOCancel rscliente
    Call EnableEdit(False)
    If ADOLast(rscliente) Then
        Call ResetVars
        Call MostrarRegistro
    End If
Else
    Unload Me
End If
End Sub




Private Sub btncorreo_Click()


'
'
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
'    .To = Me.TextEmail.Text                  '   Email.text Si siempre es la misma direccion poner la direccion entre "
'    .Subject = " "  'Asunto
'    .Body = " "    'Lo que quieras escribir
'    '.Send
'    '.Attachments.Add("ruta" Para adjuntar algo
'End With
'
''==>No se si esto es obligatorio: Emaila.Quit
'Set mens = Nothing
'
''*Si lo que va en el body lo quieres poner usando algunos campos de la tabla o formulario puedes crear un string y concatenar los campos
'
''ej:Text1.setfocus campo del formulario
''Cuerpo = "Para quien: " & Text1.Text & vbCr
''text2.SetFocus
''Cuerpo = Cuerpo & "Problema: " & text2.Text
''esto ultimo yo no lo he utilizado pero me han dicho que funciona,puedes hacer la prueba
'
'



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


If Existe("X:\SISFACT\Documentos\clientes\" & Me.Lblcodigo.Caption & ".xlsx") > 0 Then
    shell Rutaexcel & " X:\SISFACT\Documentos\clientes\" & Me.Lblcodigo.Caption & ".xlsx", vbNormalFocus

Else
    
    Set Obj = CreateObject("Excel.application")
    Set libro = Obj.Workbooks.Add()
    Obj.Application.ActiveWorkbook.SaveAs "X:\SISFACT\Documentos\clientes\" & Me.Lblcodigo.Caption  ' "C:\Probando.xls"
    Obj.Application.Quit
    Set Obj = Nothing
    Set libro = Nothing
    shell Rutaexcel & " X:\SISFACT\Documentos\clientes\" & Me.Lblcodigo.Caption & ".xlsx", vbNormalFocus
    
    'Workbooks.Open ("X:\SISFACT\Documentos\clientes\" & Me.Lblcodigo.Caption & ".xls")
    'Worksheets(1).Activate
    'Shell ("X:\SISFACT\Documentos\clientes\" & Me.Lblcodigo.Caption & ".xls")



End If






End Sub

Private Sub BtnFijarRubro10_Click()


Call FijarDescuento(10)



End Sub

Private Sub BtnFijarRubro15_Click()

Call FijarDescuento(15)


End Sub

Private Sub BtnFijarRubroXX_Click()




Dim i As Double


On Error GoTo HayError


i = InputBox("Ingrese valor ", "coeficiente")

    
    Call FijarDescuento(i)



HayError:
Exit Sub






End Sub

Private Sub BtnFijarSubRubro10_Click()

Call FijarDescuentoSUBRubro(10)




End Sub

Private Sub BtnFijarSubRubro15_Click()

Call FijarDescuentoSUBRubro(15)


End Sub

Private Sub BtnFijarSubRubroXX_Click()





Dim i As Double


On Error GoTo HayError


i = InputBox("Ingrese valor ", "coeficiente")

    
    Call FijarDescuentoSUBRubro(i)



HayError:
Exit Sub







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
    
    If IsNull(rscliente.Fields("docafip").Value) = False Then
        Streampdfarba.Write rscliente.Fields("docafip").Value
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
    If IsNull(rscliente.Fields("DocArba").Value) = False Then
        Streampdfarba.Write rscliente.Fields("DocArba").Value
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

Private Sub BtnFormularioArba_LostFocus()

       ' Kill "C:\temp.pdf"


End Sub

Private Sub btnGuardar_Click()
    
    Dim sMsg As String
    
    sMsg = ""
    
    If ComboIva.Text = "1 - Inscripto" Then
        If Len(Trim$(txtCuit.Text)) = 0 Then
            sMsg = sMsg & Chr(13) & "- Nro. de CUIT"
        End If
    End If
    
    
    If Len(Trim$(TextRazSoc.Text)) = 0 Then
        sMsg = sMsg & Chr(13) & "- Razón Social"
    End If
    
    
    If Len(Trim$(txtdomfiscal.Text)) = 0 Then
        sMsg = sMsg & Chr(13) & "- Domicilio "
    End If
    
    If Len(Trim$(TextLocal.Text)) = 0 Then
        sMsg = sMsg & Chr(13) & "- Localidad "
    End If
    
    If Len(Trim$(lblprovincia.Caption)) = 0 Then
        sMsg = sMsg & Chr(13) & "- Provincia "
    End If
    
    
    If Len(Trim$(ComboIva.Text)) = 0 Then
        sMsg = sMsg & Chr(13) & "- Condición de IVA  "
    End If
    
    'If Len(Trim$(cmbretenciones.Text)) = 0 Then
    '    sMsg = sMsg & Chr(13) & "- Retenciones S/N  "
    'End If


    If Len(Trim$(cmbpagos.Text)) = 0 Then
        sMsg = sMsg & Chr(13) & "- Condición de pago  "
    End If
    
    
    If modif = False Then
        'If Principal.lblFlato.BorderStyle = 0 Then
            If Me.txtCuit.Text = "" Then
                txtCuit.Text = "0"
            End If
            If Not Me.txtCuit.Text = "0" Then
                If duplicacuit Then
                    sMsg = sMsg & Chr(13) & "- Nro de Cuit duplicado  "
                End If
            End If
        'End If
    End If
    
    
    
    If modif = False Then
        If duplicacodigo Then
            sMsg = sMsg & Chr(13) & "- Nro de codigo duplicado "
        End If
    End If
    
    
    
    
    'If Len(Trim$(ComboLista.Text)) = 0 Then
    '    sMsg = sMsg & Chr(13) & "- Lista de precios  "
    'End If

    'If Len(Trim$(LBLPROVDEENTREGA.Caption)) = 0 Then
    '    sMsg = sMsg & Chr(13) & "- Prov. de entrega  "
    'End If

    'If Len(Trim$(lblTRANSPORTE.Caption)) = 0 Then
    '    sMsg = sMsg & Chr(13) & "-  Transporte   "
    'End If

    'If Len(Trim$(lblVENDEDOR.Caption)) = 0 Then
    '    sMsg = sMsg & Chr(13) & "- Vendedor  "
    'End If

    
    
    
    
    If sMsg <> "" Then
        sMsg = "Faltan  datos " & sMsg
        MsgBox sMsg, vbInformation, "Atencion"
        Exit Sub
    Else
        Call GuardarRegistro
        rscliente.Requery
        
        Call EnableEdit(False)
    End If
    
    
    If modif = True Then
        rscliente.Close
        rscliente.Open Allcliente, conn, adOpenDynamic, adLockOptimistic
    Else
        Call SaveCodigonew
        MsgBox "Cliente Ingresado correctamente ", vbInformation
    End If


    
    
    
    
    
    
    
    
    
    
    
    




End Sub

Private Sub btnModificacion_Click()

    modif = True
    Call EnableEdit(True)


End Sub

Private Sub btnquitar_Click()

Me.iddia.Caption = 0
Me.lblnombdia.Caption = ""


End Sub

Private Sub btnquitartransporte_Click()
LBLIDTRANSPORTE.Caption = ""
lblTRANSPORTE.Caption = ""
End Sub

Private Sub btnquitarvendedor_Click()

LBLIDVENDEDOR.Caption = ""
lblvendedor.Caption = ""

End Sub

Private Sub btnQuitsectores_Click()

Dim strMsg As String
Dim nDesp As Long
Dim nDesp2 As Long




For nDesp = 1 To Grid.Cols - 1
    Grid.TextMatrix(Grid.RowSel, nDesp) = ""
Next
    
For nDesp2 = 1 To Grid.Rows - 1
    If Grid.TextMatrix(nDesp2, 2) = "" Then
        If nDesp2 + 1 <= Grid.Rows - 1 Then
            If Grid.TextMatrix(nDesp2 + 1, 2) <> "" Then
                For nDesp = 1 To Grid.Cols - 1
                    Grid.TextMatrix(nDesp2, nDesp) = Grid.TextMatrix(nDesp2 + 1, nDesp)
                    Grid.TextMatrix(nDesp2 + 1, nDesp) = ""
                Next nDesp
            End If
        End If
    End If
Next nDesp2

Me.Grid.Rows = Me.Grid.Rows - 1
Call numerargrid





End Sub

Private Sub BtnSubRubross_Click()


frmAMBSubTiposXTipos.Show vbModal



End Sub

Private Sub btnwordfile_Click()




Dim Word As New Word.Application
Dim Doc As Word.Document




Open "C:\rutaoffice.Txt" For Input As #2
    Line Input #2, Rutaexcel
    Line Input #2, rutaword
Close #2




If Existe("X:\SISFACT\Documentos\clientes\" & Me.Lblcodigo.Caption & ".docx") > 0 Then
    shell rutaword & " X:\SISFACT\Documentos\clientes\" & Me.Lblcodigo.Caption & ".docx", vbNormalFocus

Else
    Set Doc = Word.Documents.Add
    Doc.SaveAs "X:\SISFACT\Documentos\clientes\" & Me.Lblcodigo.Caption
    Doc.Close
    Set Doc = Nothing
    Set Word = Nothing
    Word.Quit
    
    shell rutaword & " X:\SISFACT\Documentos\clientes\" & Me.Lblcodigo.Caption & ".docx", vbNormalFocus
    
    

End If




End Sub



Private Sub CheckGanancia_Click()


If Me.CheckGanancia.Value = 1 Then
    If CDbl(txtPercGanancia.Text) = 0 Then
        txtPercGanancia.Text = "0.02"
    End If
Else
    txtPercGanancia.Text = "0.00"
End If




End Sub

Private Sub CheckRetIIBB_Click()

If Me.CheckretIIBB.Value = 1 Then
    If CDbl(TxtPercIIBB.Text) = 0 Then
        'TxtPercIIBB.Text = "0.20"
    End If
Else
    TxtPercIIBB.Text = "0.00"
End If



End Sub

Private Sub CheckRetIVA_Click()

If Me.CheckRetIVA.Value = 1 Then
    If CDbl(TxtPercIVA.Text) = 0 Then
        TxtPercIVA.Text = "0.02"
    End If
Else
    TxtPercIVA.Text = "0.00"
End If



End Sub

Private Sub cmbconvenio_GotFocus()

Me.cmbconvenio.BackColor = &HC0FFC0



End Sub

Private Sub cmbconvenio_KeyPress(KeyAscii As Integer)


    If KeyAscii = 13 Then
        KeyAscii = 0
        Me.btnGuardar.SetFocus
    End If


End Sub

Private Sub cmbconvenio_LostFocus()

Me.cmbconvenio.BackColor = &H80000005



End Sub

Private Sub cmbpagos_GotFocus()

cmbpagos.BackColor = &HC0FFC0


End Sub

Private Sub cmbpagos_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then
        KeyAscii = 0
        Me.btnaddtransporte.SetFocus
    End If


End Sub

Private Sub cmbpagos_LostFocus()

cmbpagos.BackColor = &H80000005


End Sub

Private Sub ComboIva_GotFocus()

ComboIva.BackColor = &HC0FFC0

End Sub

Private Sub ComboIva_KeyPress(KeyAscii As Integer)


    If KeyAscii = 13 Then
        KeyAscii = 0
        Me.txtdomfiscal.SetFocus
    End If




End Sub

Private Sub ComboIva_LostFocus()
    ComboIva.BackColor = &HFFFFFF
End Sub



Private Sub Command1_Click()
    Call Busquedadatos
End Sub

Private Sub Command2_Click()
    txtBusCli.Text = ""
    txtBusRazon.Text = ""
    txtbuscocuit.Text = ""
    txtbuscotelefono.Text = ""
    txtBusDireccion.Text = ""
    txtbusqlocalidad.Text = ""
            
    Call Busquedadatos

End Sub






Private Sub Command5_Click()

Call BuscarArcaDatosPorCUIT
If Me.ComboIva.ListIndex > -1 Then
    cmbpagos.Text = "0 - CONTADO"
End If

End Sub

Private Sub Command6_Click()
If Me.Grid.Rows - 1 >= 1 Then
    If MsgBox("¿Confirma guardar los cambios?", vbYesNo + vbQuestion, kATENCION) = vbYes Then
       Call Savegridprodxcliente
    End If
End If
End Sub







Private Sub DataGrid1_DblClick()

If IsNumeric(lblIDBUS.Caption) Then
    rscliente.Close
    rscliente.Open " SELECT * FROM Clientes  where Id =  " & Int(lblIDBUS.Caption), conn, adOpenDynamic, adLockOptimistic
    Call ResetVars
    Call MostrarRegistro
    Me.SSTab1.Tab = 0
    rscliente.Close
    rscliente.Open Allcliente, conn, adOpenDynamic, adLockOptimistic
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










'Call OrdenarDataGrid(ColIndex, rs, DataGrid1)

End Sub

Private Sub DataGrid1_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
    KeyAscii = 0
    If IsNumeric(lblIDBUS.Caption) Then
        rscliente.Close
        rscliente.Open " SELECT * FROM Clientes  where Id =  " & Int(lblIDBUS.Caption), conn, adOpenDynamic, adLockOptimistic
        Call ResetVars
        Call MostrarRegistro
        Me.SSTab1.Tab = 0
        rscliente.Close
        rscliente.Open Allcliente, conn, adOpenDynamic, adLockOptimistic
    End If
End If


End Sub

Private Sub Form_Load()

Call CenterWin(Me)
lFirstActivate = True


Set conn = New ADODB.Connection

Me.BackColor = &H8000000F
conn.ConnectionString = Connect
conn.Open
Set rscliente = New ADODB.Recordset
rscliente.Open Allcliente, conn, adOpenDynamic, adLockOptimistic
Call cmbretencionescarga
Call Cargacmbcondpagos
Call cmbcondiva
Call cmblistaprecio
Call funcmbconvenio

If (rscliente.BOF And rscliente.EOF) = False Then
    rscliente.MoveFirst
    Call MostrarRegistro
End If

Call EnableEdit(False)
Me.SSTab1.TabVisible(1) = False
Me.SSTab1.Tab = 0

    Call PieDeFormulario(Me)
End Sub



Private Sub Form_Activate()
    If lFirstActivate Then
        lFirstActivate = False
        'EnableEdit False
        
        Call LoadGridDesc
        
        Call LoadGridDescSUBRubro
        
    End If
End Sub


Private Function MostrarRegistro()
    On Error Resume Next
        If (rscliente.BOF And rscliente.EOF) = False Then
            With rscliente
                
                
                
                
                Id = .Fields("id")
                
                
                If IsNull(.Fields("CodCli")) = False Then
                    Lblcodigo.Caption = .Fields("CodCli")
                End If
                
                If IsNull(.Fields("Cuit")) = False Then
                    txtCuit.Text = .Fields("Cuit")
                End If
                
                If .Fields("Activo").Value = True Then
                    Me.CheckActivoSN.Value = 1
                Else
                    CheckActivoSN.Value = 0
                End If
                
                If .Fields("ABASTO").Value = True Then
                    ChkABASTO.Value = 1
                Else
                    ChkABASTO.Value = 0
                End If
                
                
                If IsNull(.Fields("Razonsoc")) = False Then
                    TextRazSoc.Text = .Fields("Razonsoc")
                End If
                
                
                If IsNull(.Fields("RubroPpal")) = False Then
                    TextRubroPpal.Text = .Fields("RubroPpal")
                End If
                
                
                If IsNull(.Fields("RubroSec")) = False Then
                    TextRubroSec.Text = .Fields("RubroSec")
                End If
                
                If IsNull(.Fields("DomFiscal")) = False Then
                    txtdomfiscal.Text = .Fields("DomFiscal")
                End If
                
                If IsNull(.Fields("DomCom")) = False Then
                    TextDomCom.Text = .Fields("DomCom")
                End If
                
                If IsNull(.Fields("Sucursales")) = False Then
                    txtsucursales.Text = .Fields("Sucursales")
                End If
                
                If IsNull(.Fields("SitdeIIBB")) = False Then
                    Me.cmbconvenio.Text = .Fields("SitdeIIBB")
                End If
                
                
                If IsNull(.Fields("Pagweb")) = False Then
                    Me.txtPaginaweb.Text = .Fields("Pagweb")
                End If
                
                
                
                If IsNull(.Fields("Localidad")) = False Then
                    TextLocal.Text = .Fields("Localidad")
                End If
                
                If IsNull(.Fields("CodigoPos")) = False Then
                    TextCodigoPos.Text = .Fields("CodigoPos")
                End If
                
                If IsNull(.Fields("Email")) = False Then
                    TextEmail.Text = .Fields("Email")
                End If
                
                If IsNull(.Fields("Te")) = False Then
                    TextTE.Text = .Fields("Te")
                End If
                
                If IsNull(.Fields("Fax")) = False Then
                    TextFax.Text = .Fields("Fax")
                End If
                
                If IsNull(.Fields("Horario")) = False Then
                    TextHorario.Text = .Fields("Horario")
                End If
                
                
                If IsNull(.Fields("PersTrat")) = False Then
                    TextPersTrat.Text = .Fields("PersTrat")
                End If
                
                If IsNull(.Fields("LUGARENTREGA")) = False Then
                    txtLUGARDEENTREGA.Text = .Fields("LUGARENTREGA")
                End If
                
                
                
                If IsNull(.Fields("FIngreso")) = False Then
                    Me.txtfechadealta.Text = .Fields("FIngreso")
                End If
                
                
                
                
                
                If IsNull(.Fields("COMISION")) = False Then
                    txtcomision.Text = .Fields("COMISION")
                End If
                
                If IsNull(.Fields("Nota")) = False Then
                    TextNota.Text = .Fields("Nota")
                End If
                
                
                If IsNull(.Fields("prov")) = False Then
                    lblIDprovincia.Caption = .Fields("prov")
                    lblprovincia.Caption = Provcliente(Id)
                End If
                
                
                If IsNull(.Fields("ENT_PROV")) = False Then
                    lblIDPROVDEENTREGA.Caption = .Fields("ENT_PROV")
                    LBLPROVDEENTREGA.Caption = ProvclienteDEENTREGA(Id)
                End If

                
                If IsNull(.Fields("Transporte")) = False Then
                    LBLIDTRANSPORTE.Caption = .Fields("Transporte").Value
                    lblTRANSPORTE.Caption = transpXcliente(Id)
                End If
                
                
                
                
                If .Fields("RETIIBBSN").Value = True Then
                    Me.CheckretIIBB.Value = 1
                    TxtPercIIBB.Text = NullVacio(.Fields("TASAPERCEPCION"))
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
            
            
                
                
                
                
                
                If IsNull(.Fields("Vendedor")) = False Then
                    LBLIDVENDEDOR.Caption = .Fields("Vendedor").Value
                    lblvendedor.Caption = vendedorXcliente(Id)
                End If
                
                
                ComboIva.Text = .Fields("Iva").Value
                
                
                If IsNull(.Fields("condventa")) = False Then
                    cmbpagos.Text = .Fields("condventa").Value
                End If
                
                If IsNull(.Fields("RETENLLEVA")) = False Then
                    'cmbretenciones.Text = .Fields("RETENLLEVA").Value
                End If
                
                If IsNull(.Fields("listap")) = False Then
                    ComboLista.Text = .Fields("listap").Value
                End If
                
                
                Me.iddia.Caption = .Fields!DIA01
                Me.lblnombdia.Caption = Mostrardiacliente(Me.iddia.Caption)
                
                Dim Stream As ADODB.Stream
                Set Stream = New ADODB.Stream
                Stream.Type = adTypeBinary
                Stream.Open
                
                If Not IsNull(.Fields("logo").Value) Then
                    Stream.Write .Fields("logo").Value
                    Stream.SaveToFile "C:\temp.jpg", adSaveCreateOverWrite
                    Set ImgVISTA.Picture = LoadPicture("C:\temp.jpg")
                    Kill "C:\temp.jpg"
                End If
            
                If Stream.State = adStateOpen Then
                    Stream.Close
                End If
            
                If Not Stream Is Nothing Then
                    Set Stream = Nothing
                End If
                
                
                
                
                
                
                
                
                
                
                
                
                
                
                
                
                
                
                
            End With
        End If
End Function
















Private Sub ResetVars()



Lblcodigo.Caption = ""

txtCuit.Text = ""

TextRazSoc.Text = ""
TextRubroPpal.Text = ""
TextRubroSec.Text = ""
TextDomCom.Text = ""
txtdomfiscal.Text = ""
TextLocal.Text = ""
TextCodigoPos.Text = ""
TextEmail.Text = ""
TextTE.Text = ""
TextFax.Text = ""
TextHorario.Text = ""
TextPersTrat.Text = ""
txtLUGARDEENTREGA.Text = ""
txtcomision.Text = ""
TextNota.Text = ""

Me.txtfechadealta.Text = ""


Me.txtsucursales.Text = ""

Me.txtPaginaweb.Text = ""


lblIDprovincia.Caption = ""
lblprovincia.Caption = ""
lblIDPROVDEENTREGA.Caption = ""
LBLPROVDEENTREGA.Caption = ""
LBLIDTRANSPORTE.Caption = ""
lblTRANSPORTE.Caption = ""
LBLIDVENDEDOR.Caption = ""
lblvendedor.Caption = ""

Me.iddia.Caption = 0
Me.lblnombdia.Caption = ""

CheckRetIVA.Value = 0
CheckretIIBB.Value = 0
CheckGanancia.Value = 0

TxtPercIVA.Text = "0.00"
TxtPercIIBB.Text = "0.00"
txtPercGanancia.Text = "0.00"


Call cmbretencionescarga
Call Cargacmbcondpagos
Call cmblistaprecio
Call cmbcondiva
Call funcmbconvenio


Set ImgVISTA.Picture = Nothing





End Sub












'Private Function CargatipoHerramientas()
'rstipoherramientas.Open "SELECT TiposHerramientas.ID, TiposHerramientas.Desc From TiposHerramientas ORDER BY TiposHerramientas.Desc  ", Conn, adLockOptimistic
'rstipoherramientas.Requery
'If (rstipoherramientas.BOF And rstipoherramientas.EOF) = False Then
'    Me.cmbBusTipoEquipo.Clear
'    rstipoherramientas.MoveFirst
'    Do While Not rstipoherramientas.EOF
'        Me.cmbtipoherramienta.AddItem rstipoherramientas.Fields("Desc")
'        Me.cmbBusTipoEquipo.AddItem rstipoherramientas.Fields("Desc")
        
        
'        rstipoherramientas.MoveNext
'    Loop
'End If
'rstipoherramientas.Close
'End Function


Private Function cmbretencionescarga()
    'cmbretenciones.Clear
    'cmbretenciones.AddItem "1 - Si"
    'cmbretenciones.AddItem "2 - No"
End Function








    




Private Function cmbcondiva()
    Me.ComboIva.Clear
    ComboIva.AddItem "0 - Consumidor final"
    ComboIva.AddItem "1 - Inscripto"
    ComboIva.AddItem "2 - No Inscripto"
    ComboIva.AddItem "3 - Exento"
    ComboIva.AddItem "4 - Resp. Monotributo"
    ComboIva.AddItem "5 - Liberado"
End Function



Private Function Cargacmbcondpagos()

Dim rs As New ADODB.Recordset
'Set rscliente = New ADODB.Recordset
rs.Open " SELECT CondPago.Id, CondPago.Codigo, CondPago.Descripcion FROM CondPago ORDER BY  CondPago.Codigo  ", conn, adLockOptimistic
'rs.Requery

If (rs.BOF And rs.EOF) = False Then
    Me.cmbpagos.Clear
    rs.MoveFirst
    Do While Not rs.EOF
        Me.cmbpagos.AddItem rs.Fields("Codigo").Value & " - " & rs.Fields("Descripcion").Value
        rs.MoveNext
    Loop
End If

rs.Close
End Function



Private Function cmblistaprecio()
    Me.ComboLista.Clear
    Me.ComboLista.AddItem "1"
    Me.ComboLista.AddItem "2"
    Me.ComboLista.AddItem "3"
    Me.ComboLista.AddItem "4"
End Function








Function EnableEdit(lEdit As Boolean)
    lInEdit = lEdit
    
    
    Frameficha.Enabled = lEdit
    
    Framecomandos.Enabled = Not lEdit
    
    'Me.SSTab1.TabVisible(1) = Not lEdit
    'Me.SSTab1.TabVisible(2) = Not lEdit
    
    Me.SSTab1.TabVisible(3) = Not lEdit
    
    
    btnAlta.Enabled = Not lEdit
    btnBaja.Enabled = Not lEdit
    btnModificacion.Enabled = Not lEdit
    
    
    Me.btnExcelfile.Enabled = Not lEdit
    Me.btnwordfile.Enabled = Not lEdit
    Me.btncorreo.Enabled = Not lEdit
    
    
    'GrdDesc.Enabled = lEdit
    'GrdDescSubRubros.Enabled = lEdit
    
    BtnFijarRubro15.Enabled = lEdit
    BtnFijarRubro10.Enabled = lEdit
    BtnFijarRubroXX.Enabled = lEdit
    
    BtnFijarSubRubro15.Enabled = lEdit
    Me.BtnFijarSubRubro10.Enabled = lEdit
    Me.BtnFijarSubRubroXX.Enabled = lEdit
    
    
    
    
    
    
    
    
    
    
    
    
    
    
    
    btnGuardar.Enabled = lEdit
    btnCancelar.Caption = IIf(lEdit, "Cancelar", "Cerrar")

End Function





Private Function Provcliente(nro As Long) As String

Dim rs As New ADODB.Recordset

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

'rs.Open " SELECT Provincias.Descripcion, Clientes.prov, Clientes.id " & _
        " FROM Clientes INNER JOIN Provincias ON Clientes.prov = Provincias.Id " & _
        " WHERE  Clientes.id =" & nro, Conn, adLockOptimistic
        
rs.Open " SELECT Provincias.Descripcion, Clientes.id " & _
        " FROM Clientes INNER JOIN Provincias ON Clientes.ENT_PROV = Provincias.Codigo " & _
        " WHERE  Clientes.id =" & nro, conn, adLockOptimistic
        
If (rs.BOF And rs.EOF) = False Then
    ProvclienteDEENTREGA = rs.Fields("Descripcion").Value
End If
rs.Close

End Function





Private Function transpXcliente(nro As Long) As String
Dim rs As New ADODB.Recordset
rs.Open " SELECT Clientes.id, Transporte.Codigo, Transporte.RazonSocial " & _
        " FROM Clientes INNER JOIN Transporte ON Clientes.Transporte = Transporte.Codigo " & _
        " WHERE  Clientes.id =" & nro, conn, adLockOptimistic
If (rs.BOF And rs.EOF) = False Then
    transpXcliente = rs.Fields("RazonSocial").Value
End If
rs.Close
End Function



Private Function vendedorXcliente(nro As Long) As String
Dim rs As New ADODB.Recordset

rs.Open " SELECT Vendedor.Codigo, Vendedor.Nombre, Clientes.id " & _
        " FROM Clientes INNER JOIN Vendedor ON Clientes.Vendedor = Vendedor.Codigo " & _
        " WHERE  Clientes.id  =" & nro, conn, adLockOptimistic

If (rs.BOF And rs.EOF) = False Then
    vendedorXcliente = rs.Fields("Nombre").Value
End If
rs.Close
End Function

















Private Sub Form_Unload(Cancel As Integer)

rscliente.Close
conn.Close
Set rscliente = Nothing
Set conn = Nothing

End Sub

Private Sub GrdDesc_Click()

Call LoadGridDescSUBRubroseleccion

Call CargarDescPorClientesSubRubro(Id)




End Sub

Private Sub GrdDesc_DblClick()

    If lInEdit Then
        GrdDesc.Col = 2
        txtDesc.Text = Val(GrdDesc.TextMatrix(GrdDesc.Row, 2))
        txtDesc.Top = GrdDesc.Top + GrdDesc.CellTop
        txtDesc.Left = GrdDesc.Left + GrdDesc.CellLeft
        txtDesc.Width = GrdDesc.CellWidth
        txtDesc.Visible = True
        txtDesc.SelStart = 0
        txtDesc.SelLength = Len(txtDesc.Text)
        txtDesc.SetFocus
    End If


End Sub

Private Sub GrdDescSubRubros_DblClick()


If lInEdit Then
    GrdDescSubRubros.Col = 2
    With txtDescSubRubro
        .Text = Val(GrdDescSubRubros.TextMatrix(GrdDescSubRubros.Row, 2))
        .Top = GrdDescSubRubros.Top + GrdDescSubRubros.CellTop
        .Left = GrdDescSubRubros.Left + GrdDescSubRubros.CellLeft
        .Width = GrdDescSubRubros.CellWidth
        .Visible = True
        .SelStart = 0
        .SelLength = Len(.Text)
        .SetFocus
    End With
End If



End Sub





Private Sub menurubros_Click()
    frmAMBTIPODEPRODUCTO.Show vbModal
End Sub

Private Sub MOVERS_Click(Index As Integer)
    Call ResetVars
    Select Case Index
        Case 0
            If ADOFirst(rscliente) Then
                Call MostrarRegistro
            End If
        
        Case 1
            If ADOPrev(rscliente) Then
                MostrarRegistro
            End If
        
        Case 2
            If ADONext(rscliente) Then
                MostrarRegistro
            End If
        
        Case 3
            If ADOLast(rscliente) Then
                MostrarRegistro
            End If
    End Select

End Sub







Private Function Nrocodigonew() As String

rsAux.Open " SELECT Auxiliar.Tabla, Auxiliar.NroCod From Auxiliar  WHERE    Auxiliar.Tabla = 'Clientes'  ", conn, adOpenDynamic, adLockOptimistic
If (rsAux.BOF And rsAux.EOF) = False Then
    'Txtnroobra.Text = rsAux.Fields!NroCod + 1
    'Txtnroobra.Text = Format(Txtnroobra.Text, "00000000")
    'MsgBox Int(Txtnroobra.Text)
    'NrosNC = Format(rs!NroFact, "00000000")
    'Nrocodigonew = Format(rsAux.Fields("NroCod").Value + 1, "0000")
    
    
    Nrocodigonew = rsAux.Fields("NroCod").Value + 1

End If
rsAux.Close

End Function








Private Sub GuardarRegistro()
'Actuliza la base con los controles
'On Error GoTo UnError
Dim okrs As Boolean

If modif = False Then
    rscliente.AddNew
Else
    rscliente.Close
    rscliente.Open " SELECT * FROM Clientes  where Id =  " & Id, conn, adOpenDynamic, adLockOptimistic
    If (rscliente.BOF And rscliente.EOF) = False Then
        okrs = True
    End If
End If
    
If modif = True And okrs = False Then
    Exit Sub
End If
    
With rscliente
    Id = .Fields("id")
    .Fields("CodCli").Value = Lblcodigo.Caption
    If Not Len(Trim$(Me.txtCuit.Text)) = 0 Then
        .Fields("Cuit").Value = txtCuit.Text
    End If
    If Len(Trim$(Me.txtCuit.Text)) > 2 Then
        .Fields("CUITPADRON").Value = cuitarba(txtCuit.Text)
        'If Principal.lblFlato.BorderStyle = 0 Then
        '   .Fields("TASAPERCEPCION").Value = tasaclientenew(.Fields("CUITPADRON").Value)
            'If CDbl(.Fields("TASAPERCEPCION").Value) > 0 Then
                '    CheckRetIIBB.Value = 1
                '    padronSN = True
                'Else
                '    CheckRetIIBB.Value = 0
                '    padronSN = False
                'End If
                
            '    If padronSN Then
            '        CheckRetIIBB.Value = 1
            '        .Fields!RETIIBBSN = True
            '    Else
            '        'If .Fields("TASAPERCEPCION").Value = 0 Then
            '        If Left$(Me.ComboIva.Text, 1) = 1 Or Left$(Me.ComboIva.Text, 1) = 4 Then
            '            If Me.lblIDprovincia.Caption = 1 Then
            '                .Fields("TASAPERCEPCION").Value = 8
            '                .Fields!RETIIBBSN = True
            '                CheckRetIIBB.Value = 1
            '            End If
            '        End If
            '        'End If
            '    End If
            
            'End If
    End If
    
    .Fields("TASAPERCEPCION").Value = 0
    .Fields!RETIIBBSN = 0
    
    If IsNumeric(.Fields("TASAPERCEPCION").Value) Then TxtPercIIBB.Text = Format(.Fields("TASAPERCEPCION").Value, fmtIMPORTE)
    If modif = True Then
        If Me.CheckActivoSN.Value = 1 Then
            .Fields("Activo").Value = 1
        Else
            .Fields("Activo").Value = 0
        End If
    Else
        .Fields("Activo").Value = 1
    End If
    If Len(Trim$(TextRazSoc.Text)) > 0 Then .Fields("Razonsoc").Value = TextRazSoc.Text
    If Len(Trim$(TextRubroPpal.Text)) > 0 Then .Fields("RubroPpal").Value = TextRubroPpal.Text
    If Len(Trim$(Me.TextDomCom.Text)) > 0 Then .Fields("DomCom").Value = TextDomCom.Text
    If Len(Trim$(TextRubroSec.Text)) > 0 Then .Fields("RubroSec").Value = TextRubroSec.Text
    If Len(Trim$(txtdomfiscal.Text)) > 0 Then .Fields("DomFiscal").Value = txtdomfiscal.Text
    If Len(Trim$(TextLocal.Text)) > 0 Then .Fields("Localidad").Value = TextLocal.Text
    If Len(Trim$(TextCodigoPos.Text)) > 0 Then .Fields("CodigoPos").Value = TextCodigoPos.Text
    If Len(Trim$(TextEmail.Text)) > 0 Then .Fields("Email").Value = TextEmail.Text
    If Len(Trim$(TextTE.Text)) > 0 Then .Fields("Te").Value = TextTE.Text
    If Len(Trim$(TextFax.Text)) > 0 Then .Fields("Fax").Value = TextFax.Text
    If Len(Trim$(TextHorario.Text)) > 0 Then .Fields("Horario").Value = TextHorario.Text
    If Len(Trim$(TextPersTrat.Text)) > 0 Then .Fields("PersTrat").Value = TextPersTrat.Text
    .Fields("LUGARENTREGA").Value = txtLUGARDEENTREGA.Text
    If Len(Trim$(txtfechadealta.Text)) > 0 Then .Fields("FIngreso").Value = Me.txtfechadealta.Text
    .Fields("Nota").Value = TextNota.Text
    If Len(Trim$(lblIDprovincia.Caption)) > 0 Then .Fields("prov") = lblIDprovincia.Caption
    If Len(Trim$(lblIDPROVDEENTREGA.Caption)) > 0 Then .Fields("ENT_PROV") = lblIDPROVDEENTREGA.Caption
    If Len(Trim$(LBLIDTRANSPORTE.Caption)) > 0 Then .Fields("Transporte") = LBLIDTRANSPORTE.Caption
    If Len(Trim$(LBLIDVENDEDOR.Caption)) > 0 Then .Fields("Vendedor") = LBLIDVENDEDOR.Caption
    .Fields("Iva").Value = ComboIva.Text
    
    If Len(Trim$(cmbpagos.Text)) > 0 Then
        .Fields("condventa").Value = cmbpagos.Text
    Else
        .Fields("condventa").Value = "0" & " - " & "CONTADO"
    End If
    
    If Len(Trim$(ComboLista.Text)) > 0 Then
        .Fields("listap").Value = ComboLista.Text
    Else
        .Fields("listap").Value = 1
    End If
    
    If ChkABASTO.Value = 1 Then
        .Fields("ABASTO").Value = 1
    Else
        .Fields("ABASTO").Value = 0
    End If
    
'-------------------------------------------------------
'    Dim Stream As ADODB.Stream
'    'Nuevo objeto ADODB Stream
'    Set Stream = New ADODB.Stream
'    ' dato de tipo binario
'    Stream.Type = adTypeBinary
'    Stream.Open
'    ' verifica que la ruta del gráfico no sea una cadena vacía
'    ' lee la imagen desde el path
'    If rutaimg = "borrar" Then
'        .Fields("Logo").Value = ""
'    End If
'    If rutaimg <> "" And Not rutaimg = "borrar" Then
'        Stream.LoadFromFile rutaimg
'        ' La guarda en campo
'        .Fields("Logo").Value = Stream.Read
'    End If
'    ' actualiza los cambios
'    ' cierra el recordset y elimina la referencia
'    If rutaPDFAFIP <> "" Then
'        Stream.LoadFromFile rutaPDFAFIP
'        ' La guarda en campo
'        .Fields("docafip").Value = Stream.Read
'        'Else
'        '.Fields("docafip").Value = ""  'Stream.Read
'    End If
'    If rutaPDFARBA <> "" Then
'        Stream.LoadFromFile rutaPDFARBA
'        .Fields("DocArba").Value = Stream.Read
'    End If
'    If Stream.State = adStateOpen Then
'        Stream.Close
'    End If
'    If Not Stream Is Nothing Then
'        Set Stream = Nothing
'    End If
'-------------------------------------------------------
    
    If Len(Trim$(txtsucursales.Text)) > 0 Then .Fields("Sucursales").Value = txtsucursales.Text Else
    If Len(Trim$(Me.cmbconvenio.Text)) > 0 Then .Fields("SitdeIIBB").Value = cmbconvenio.Text
    If Len(Trim$(Me.txtPaginaweb.Text)) > 0 Then .Fields("Pagweb").Value = txtPaginaweb.Text
    
    .Fields("RETIVASN").Value = 0
    .Fields("RETGANSN").Value = 0
    
    .Update
    
End With
    
' Exit Sub
    
'UnError:
 '   MsgBox Err.Description, vbOKOnly + vbExclamation, "Error"
  '  ADOCancel sRs

End Sub

Private Function Busquedadatos()
    Dim ssql As String
    MousePointer = vbHourglass
    ssql = ""
    If Len(Trim$(Me.txtBusCli.Text)) > 0 Then
        ssql = " CodCli like'%" & txtBusCli.Text & "%' "
    End If
    If Len(Trim$(Me.txtBusRazon.Text)) > 0 Then
        ssql = IIf(Len(ssql) > 0, ssql & " AND ", "")
        ssql = ssql & " Razonsoc LIKE '%" & txtBusRazon.Text & "%'"
    End If
    If Len(Trim$(Me.txtbuscotelefono.Text)) > 0 Then
        ssql = IIf(Len(ssql) > 0, ssql & " AND ", "")
        ssql = ssql & " Te LIKE '%" & Trim$(Me.txtbuscotelefono.Text) & "%'"
    End If
    If Len(Trim$(Me.txtbuscocuit.Text)) > 0 Then
        ssql = IIf(Len(ssql) > 0, ssql & " AND ", "")
        ssql = ssql & " Cuit LIKE '%" & Trim$(txtbuscocuit.Text) & "%'"
    End If
    If Len(Trim$(Me.txtbusqlocalidad.Text)) > 0 Then
        ssql = IIf(Len(ssql) > 0, ssql & " AND ", "")
        ssql = ssql & " Localidad LIKE '%" & Trim$(txtbusqlocalidad.Text) & "%'"
    End If
    If Len(Trim$(txtBusDireccion.Text)) > 0 Then
        ssql = IIf(Len(ssql) > 0, ssql & " AND ", "")
        ssql = ssql & " DomFiscal LIKE '%" & Trim$(txtBusDireccion.Text) & "%'"
    End If
    AdoControlBus.ConnectionString = Connect
    AdoControlBus.RecordSource = " SELECT Clientes.id, Clientes.CodCli as Codigo, Clientes.Razonsoc as Nombre, " & _
                                 " Clientes.DomFiscal as Domicilio, Clientes.Localidad, Clientes.Cuit, Clientes.Te " & _
                                 " From Clientes " & IIf(Len(ssql) > 0, " WHERE " & ssql, "") & _
                                 " ORDER BY Clientes.Razonsoc "
    AdoControlBus.Refresh
    Set DataGrid1.DataSource = AdoControlBus.Recordset
    DataGrid1.Columns(0).Width = 0 ' iD
    DataGrid1.Columns(1).Width = 800 ' codigo
    DataGrid1.Columns(2).Width = 3500  ' nombre
    DataGrid1.Columns(3).Width = 3000   ' domicilio
    DataGrid1.Columns(4).Width = 2000   ' localidad
    DataGrid1.Columns(5).Width = 1300   ' cuit
    DataGrid1.Columns(6).Width = 1300   ' Tel
    
    'DataGrid1.Columns(5).Width = 1500   ' provincia
    'DataGrid1.Columns(6).Width = 1000   'Tel
    'DataGrid1.Columns(7).Width = 1000   'Cuit
    
    MousePointer = vbNormal
    DataGrid1.Col = 1
    DataGrid1.TabIndex = 0
End Function







Private Sub SSTab1_Click(PreviousTab As Integer)

If SSTab1.Tab = 3 Then
    If Me.btnGuardar.Enabled = False Then
        Call Busquedadatos
        'btnBuscar_Click
    Else
        MsgBox "Cancele la Operacion en la ficha antes de hacer una Busqueda", vbCritical, "Atencion"
        Me.SSTab1.Tab = 0
        Exit Sub
    End If
ElseIf SSTab1.Tab = 1 Then
    Call ConfGrid
    Call cargogrillaprecios
ElseIf SSTab1.Tab = 2 Then
    Call CargarDescuentrosPorClientes(Id)
    Call CargarDescPorClientesSubRubro(Id)
End If

End Sub

Private Sub TextCodigoPos_GotFocus()


TextCodigoPos.BackColor = &HC0FFC0



End Sub

Private Sub TextCodigoPos_KeyPress(KeyAscii As Integer)


If KeyAscii = 13 Then
    KeyAscii = 0
    btnaddprovincia.SetFocus
End If



End Sub

Private Sub TextCodigoPos_LostFocus()

TextCodigoPos.BackColor = &H80000005


End Sub

Private Sub TextDomCom_GotFocus()

Me.TextDomCom.BackColor = &HC0FFC0



End Sub

Private Sub TextDomCom_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then
        KeyAscii = 0
        cmbpagos.SetFocus
    End If



End Sub

Private Sub TextDomCom_LostFocus()

TextDomCom.BackColor = &H80000005


End Sub

Private Sub TextEmail_GotFocus()

TextEmail.BackColor = &HC0FFC0


End Sub

Private Sub TextEmail_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then
        KeyAscii = 0
        Me.txtPaginaweb.SetFocus
    End If


End Sub

Private Sub TextEmail_LostFocus()


TextEmail.BackColor = &H80000005




End Sub

Private Sub TextFax_GotFocus()

Me.TextFax.BackColor = &HC0FFC0



End Sub

Private Sub TextFax_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then
        KeyAscii = 0
        Me.TextRubroPpal.SetFocus
    End If


End Sub

Private Sub TextFax_LostFocus()


Me.TextFax.BackColor = &H80000005


End Sub

Private Sub TextHorario_GotFocus()

Me.TextHorario.BackColor = &HC0FFC0



End Sub

Private Sub TextHorario_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then
        KeyAscii = 0
        Me.txtsucursales.SetFocus
    End If


End Sub

Private Sub TextHorario_LostFocus()

TextHorario.BackColor = &H80000005



End Sub

Private Sub TextLocal_GotFocus()

TextLocal.BackColor = &HC0FFC0


End Sub

Private Sub TextLocal_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
    KeyAscii = 0
    Me.TextCodigoPos.SetFocus
End If

End Sub

Private Sub TextLocal_LostFocus()

TextLocal.BackColor = &H80000005


End Sub

Private Sub TextNota_GotFocus()


Me.TextNota.BackColor = &HC0FFC0




End Sub

Private Sub TextNota_LostFocus()

Me.TextNota.BackColor = &H80000005


End Sub

Private Sub TextPersTrat_GotFocus()

Me.TextPersTrat.BackColor = &HC0FFC0



End Sub

Private Sub TextPersTrat_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then
        KeyAscii = 0
        Me.TextHorario.SetFocus
    End If


End Sub

Private Sub TextPersTrat_LostFocus()

Me.TextPersTrat.BackColor = &H80000005

End Sub

Private Sub TextRazSoc_GotFocus()

TextRazSoc.BackColor = &HC0FFC0

End Sub

Private Sub TextRazSoc_KeyPress(KeyAscii As Integer)

'Dim f As String
'f = UCase(Chr(KeyAscii))
'KeyAscii = Asc(f)


    If KeyAscii = 13 Then
        KeyAscii = 0
        Me.txtCuit.SetFocus
    End If


End Sub

Private Sub TextRazSoc_LostFocus()

TextRazSoc.BackColor = &H80000005

End Sub

Private Sub TextRubroPpal_GotFocus()

Me.TextRubroPpal.BackColor = &HC0FFC0



End Sub

Private Sub TextRubroPpal_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then
        KeyAscii = 0
        Me.TextRubroSec.SetFocus
    End If


End Sub

Private Sub TextRubroPpal_LostFocus()

Me.TextRubroPpal.BackColor = &H80000005



End Sub

Private Sub TextRubroSec_GotFocus()

Me.TextRubroSec.BackColor = &HC0FFC0



End Sub

Private Sub TextRubroSec_KeyPress(KeyAscii As Integer)



    If KeyAscii = 13 Then
        KeyAscii = 0
        Me.txtLUGARDEENTREGA.SetFocus
    End If



End Sub

Private Sub TextRubroSec_LostFocus()

TextRubroSec.BackColor = &H80000005

End Sub

Private Sub TextTE_GotFocus()

TextTE.BackColor = &HC0FFC0



End Sub

Private Sub TextTE_KeyPress(KeyAscii As Integer)


    If KeyAscii = 13 Then
        KeyAscii = 0
        Me.TextFax.SetFocus
    End If



End Sub

Private Sub TextTE_LostFocus()


TextTE.BackColor = &H80000005


End Sub

Private Sub txtBusCli_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = 13 Then
        KeyAscii = 0
        Call Busquedadatos
        
        DataGrid1.SetFocus
        
        
    End If
    
    
End Sub

Private Sub txtbuscocuit_KeyPress(KeyAscii As Integer)


    If KeyAscii = 13 Then
        KeyAscii = 0
        Call Busquedadatos
        DataGrid1.SetFocus
    End If


End Sub

Private Sub txtBusRazon_KeyPress(KeyAscii As Integer)
    Dim f As String
    f = UCase(Chr(KeyAscii))
    KeyAscii = Asc(f)
    
    If KeyAscii = 13 Then
        KeyAscii = 0
        Call Busquedadatos
        DataGrid1.SetFocus
    End If

    
    
End Sub







Private Function SaveCodigonew()

rsAux.Open " SELECT Auxiliar.Tabla, Auxiliar.NroCod From Auxiliar  WHERE    Auxiliar.Tabla = 'Clientes'  ", conn, adOpenDynamic, adLockOptimistic
If (rsAux.BOF And rsAux.EOF) = False Then
    rsAux.Fields("NroCod").Value = rsAux.Fields("NroCod").Value + 1
    rsAux.Update
End If
rsAux.Close

End Function



Private Function ConfGrid()

Dim s As Integer

    With Grid
        .Clear
        .Cols = 7
        .Rows = 1
        
        .TextMatrix(0, 0) = ""
        .TextMatrix(0, 1) = ""
        .TextMatrix(0, 2) = "" 'idproducto
        .TextMatrix(0, 3) = "##"
        .TextMatrix(0, 4) = "Codigo"
        .TextMatrix(0, 5) = "Descripción"
        .TextMatrix(0, 6) = "Precio"
        
        
        .ColWidth(0) = 0
        .ColWidth(1) = 0
        .ColWidth(2) = 0
        .ColWidth(3) = 600
        .ColWidth(4) = 1600
        .ColWidth(5) = 4500
        .ColWidth(6) = 1200
        
        
        For s = 0 To 6
            .Row = 0
            .Col = s
            .CellFontBold = True
            .CellBackColor = vbCyan
        Next s

        
        '.ColAlignment(4) = 1
        '.ColAlignment(4) = 1
        
        
    End With
End Function








Private Function cargogrillaprecios()

Dim rs As New ADODB.Recordset


'Set rscliente = New ADODB.Recordset
'rs.Open " SELECT CondPago.Id, CondPago.Codigo, CondPago.Descripcion FROM CondPago ORDER BY  CondPago.Codigo  ", Conn, adLockOptimistic
'rs.Requery
'.TextMatrix(0, 0) = ""
'.TextMatrix(0, 1) = ""
'.TextMatrix(0, 2) = ""  'idproducto
'.TextMatrix(0, 3) = "##"
'.TextMatrix(0, 4) = "Codigo"
'.TextMatrix(0, 5) = "Descripción"
'.TextMatrix(0, 6) = "Precio"



rs.Open " SELECT FARTCLI.Id, Productos.Codigoart, Productos.Descripcion, Productos.UnidadVta, FARTCLI.PRECIO , FARTCLI.Codcliente , FARTCLI.Codproducto  " & _
        " FROM Clientes INNER JOIN (Productos INNER JOIN FARTCLI ON Productos.ID = FARTCLI.Codproducto) ON Clientes.id = FARTCLI.Codcliente " & _
        " Where (((Productos.Activo) = True))  AND  FARTCLI.Codcliente = " & Id & " ORDER BY Productos.Descripcion  ", conn, adLockOptimistic

If (rs.BOF And rs.EOF) = False Then
    rs.MoveFirst
    Do While Not rs.EOF
        Me.Grid.AddItem "" & vbTab & ""
        Me.Grid.TextMatrix(Me.Grid.Rows - 1, 2) = rs.Fields("Codproducto").Value
        Me.Grid.TextMatrix(Me.Grid.Rows - 1, 3) = Me.Grid.Rows - 1
        Me.Grid.TextMatrix(Me.Grid.Rows - 1, 4) = rs.Fields("Codigoart").Value
        Me.Grid.TextMatrix(Me.Grid.Rows - 1, 5) = rs.Fields("Descripcion").Value
        Me.Grid.TextMatrix(Me.Grid.Rows - 1, 6) = Format(rs.Fields("PRECIO").Value, fmtIMPORTE)
        rs.MoveNext
    Loop
End If

rs.Close
End Function










Private Function Savegridprodxcliente()

Dim ssql As String
Dim i As Integer
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

ssql = " DELETE  *  From FARTCLI WHERE  FARTCLI.Codcliente = " & Id
conn.Execute ssql

rs.Open " SELECT * FROM FARTCLI ", conn, adOpenDynamic, adLockOptimistic
For i = 1 To Me.Grid.Rows - 1
    rs.AddNew
      rs.Fields("Codcliente").Value = Id
      rs.Fields("Codproducto").Value = CLng(Grid.TextMatrix(i, 2))
      rs.Fields("PRECIO").Value = CDbl(Grid.TextMatrix(i, 6))
    rs.Update
Next i



End Function





Private Function numerargrid()
Dim i0 As Integer
    For i0 = 1 To Me.Grid.Rows - 1
        If Len(Trim$(Grid.TextMatrix(i0, 2))) > 0 Then
            Grid.TextMatrix(i0, 3) = i0
        End If
    Next i0
End Function







Private Function duplicacuit() As Boolean


Dim ssql As String
Dim rs As New ADODB.Recordset

Set rs = New ADODB.Recordset
ssql = " SELECT Clientes.Cuit From clientes WHERE  Clientes.Cuit =  '" & Me.txtCuit.Text & " '"
'rs.Open ssql, Conn, adOpenDynamic, adLockOptimistic

rs.Open ssql, conn, adLockOptimistic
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













Private Function tasaclientenew(cuitarbax As String) As Double

Dim ssql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

padronSN = False

ssql = " SELECT PadronRGSPer.Campo5, PadronRGSPer.Campo9 " & _
       " From PadronRGSPer WHERE  PadronRGSPer.Campo5= '" & cuitarbax & "' "

'rs.Open sSql, conn, adOpenDynamic, adLockOptimistic

rs.Open ssql, conn, adLockOptimistic
If (rs.BOF And rs.EOF) = False Then
    tasaclientenew = rs.Fields("Campo9").Value
    padronSN = True
Else
    tasaclientenew = 0
End If

rs.Close




End Function













Private Function Mostrardiacliente(nro As Long) As String

Dim rs As New ADODB.Recordset

rs.Open " SELECT Dias.Id, Dias.Descripcion From Dias WHERE  Dias.Id = " & nro, conn, adLockOptimistic

If (rs.BOF And rs.EOF) = False Then
    Mostrardiacliente = rs.Fields("Descripcion").Value
End If
rs.Close

End Function



Private Function duplicacodigo() As Boolean


Dim ssql As String
Dim rs As New ADODB.Recordset

Set rs = New ADODB.Recordset

ssql = " SELECT Clientes.CodCli From clientes WHERE   Clientes.CodCli =  " & Lblcodigo.Caption


'rs.Open ssql, Conn, adOpenDynamic, adLockOptimistic
rs.Open ssql, conn, adLockOptimistic


If (rs.BOF And rs.EOF) Then
    duplicacodigo = False
Else
    duplicacodigo = True
End If


rs.Close

End Function


Private Sub txtcuit_GotFocus()
   txtCuit.BackColor = &HC0FFC0
End Sub




Private Sub txtcuit_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
    KeyAscii = 0
    ComboIva.SetFocus
 ElseIf (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 8 Then
    KeyAscii = 0
End If

End Sub

Private Sub txtCuit_LostFocus()
 
    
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

Private Sub txtDesc_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call SaveValue
    ElseIf KeyAscii = 27 Then
        txtDesc.Visible = False
    End If
End Sub

Private Sub txtDesc_LostFocus()

Call SaveValue


End Sub

Private Sub txtDescSubRubro_KeyPress(KeyAscii As Integer)


If KeyAscii = 13 Then
    Call SaveValueSubRubro
ElseIf KeyAscii = 27 Then
    txtDescSubRubro.Visible = False
End If



End Sub

Private Sub txtDescSubRubro_LostFocus()

Call SaveValueSubRubro


End Sub

Private Sub txtdomfiscal_GotFocus()

txtdomfiscal.BackColor = &HC0FFC0


End Sub

Private Sub txtdomfiscal_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then
        KeyAscii = 0
        Me.TextLocal.SetFocus
    End If


End Sub

Private Sub txtdomfiscal_LostFocus()

txtdomfiscal.BackColor = &H80000005


End Sub

Private Sub txtfechadealta_KeyPress(KeyAscii As Integer)

     KeyAscii = fmtFecha(txtfechadealta, KeyAscii)


End Sub

Private Sub txtLUGARDEENTREGA_GotFocus()

Me.txtLUGARDEENTREGA.BackColor = &HC0FFC0



End Sub

Private Sub txtLUGARDEENTREGA_KeyPress(KeyAscii As Integer)


    If KeyAscii = 13 Then
        KeyAscii = 0
        Me.btnaddprodeentrega.SetFocus
    End If



End Sub

Private Sub txtLUGARDEENTREGA_LostFocus()

Me.txtLUGARDEENTREGA.BackColor = &H80000005



End Sub

Private Sub txtPaginaweb_GotFocus()


txtPaginaweb.BackColor = &HC0FFC0



End Sub

Private Sub txtPaginaweb_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then
        KeyAscii = 0
        Me.cmbconvenio.SetFocus
    End If


End Sub

Private Sub txtPaginaweb_LostFocus()

txtPaginaweb.BackColor = &H80000005


End Sub

Private Sub txtSucursales_GotFocus()

 Me.txtsucursales.BackColor = &HC0FFC0



End Sub

Private Sub txtsucursales_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then
        KeyAscii = 0
        Me.TextDomCom.SetFocus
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





Private Sub txtsucursales_LostFocus()

txtsucursales.BackColor = &H80000005

End Sub
















Private Sub CargarDescuentrosPorClientes(idcliente As Long)



Dim nMax As Long
Dim nDesp As Long
Dim nId As Long
Dim ssql As String

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

lblCargando.Visible = True
sttCargando.Max = GrdDesc.Rows - 1
sttCargando.Visible = True
DoEvents

'sSql = "SELECT * FROM Clientes_DescuentoPorRubro WHERE CodCli = " & idcliente
'rs.Open sSql, conn, adLockOptimistic

If GrdDesc.Rows > 2 Then
    nMax = GrdDesc.Rows - 1
    For nDesp = 1 To nMax
        sttCargando.Value = nDesp
        DoEvents
        nId = CLng(GrdDesc.TextMatrix(nDesp, 0))
        ssql = " SELECT  * From Clientes_DescuentoPorRubro WHERE Idcliente= " & idcliente & " AND  IdRubro=" & nId
        
        
        '  , adOpenDynamic, adLockOptimistic
        
        
        rs.Open ssql, conn, adOpenDynamic, adLockOptimistic
        
        
        
        If (rs.BOF And rs.EOF) Then
            rs.AddNew
                rs!idcliente = idcliente
                rs!IdRubro = nId
                rs!Descuento = 0
            rs.Update
            GrdDesc.TextMatrix(nDesp, 2) = 0
        Else
            GrdDesc.TextMatrix(nDesp, 2) = rs!Descuento
        End If
        
        
        rs.Close
    
    Next nDesp
End If
    
    
    
DoEvents
sttCargando.Visible = False
lblCargando.Visible = False

End Sub








Private Sub LoadGridDesc()

Dim ssql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset


Dim nLinea As Long
    
    With GrdDesc
        .Clear
        .Cols = 3
        .TextMatrix(0, 0) = "#"
        .TextMatrix(0, 1) = "Rubro"
        .TextMatrix(0, 2) = "Desc %"
        .ColWidth(0) = 500
        .ColWidth(1) = 3000
        .ColWidth(2) = 1000
        
        
        
        ssql = "SELECT * FROM Tipodeproductos ORDER BY   Descripcion "
        
        
        'rs.Open sSql, conn, adOpenDynamic, adLockOptimistic
        
        rs.Open ssql, conn, adLockOptimistic
        
        
        
        rs.MoveLast
        If Not (rs.BOF And rs.EOF) Then
            .Rows = rs.RecordCount + 1
            nLinea = 1
            rs.MoveFirst
            While Not rs.EOF
                .TextMatrix(nLinea, 0) = rs!codigo
                .TextMatrix(nLinea, 1) = rs!descripcion
                rs.MoveNext
                nLinea = nLinea + 1
            Wend
        End If
        rs.Close
    
    End With
    
End Sub





Private Sub LoadGridDescSUBRubro()

Dim ssql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim nLinea As Long
    
    
With Me.GrdDescSubRubros
    .Clear
    .Cols = 3
    .TextMatrix(0, 0) = "#"
    .TextMatrix(0, 1) = "Sub Rubro"
    .TextMatrix(0, 2) = "Desc %"
    .ColWidth(0) = 500
    .ColWidth(1) = 3000
    .ColWidth(2) = 1000

    If Me.GrdDesc.Rows > 2 Then
        
        ssql = " SELECT subtiposdeproductos.Codigo, subtiposdeproductos.Descripcion, SubtipoXtipo.Idtipo " & _
           " FROM subtiposdeproductos INNER JOIN (Tipodeproductos INNER JOIN SubtipoXtipo ON Tipodeproductos.Codigo = SubtipoXtipo.Idtipo) ON subtiposdeproductos.Codigo = SubtipoXtipo.Idsubtipo " & _
           " WHERE (((SubtipoXtipo.Idtipo)= " & CLng(Me.GrdDesc.TextMatrix(2, 0)) & "    ))"
        
        'rs.Open sSql, conn, adOpenDynamic, adLockOptimistic
        rs.Open ssql, conn, adLockOptimistic
        
        rs.MoveLast
        If Not (rs.BOF And rs.EOF) Then
            .Rows = rs.RecordCount + 1
            nLinea = 1
            rs.MoveFirst
            While Not rs.EOF
                .TextMatrix(nLinea, 0) = rs!codigo
                .TextMatrix(nLinea, 1) = rs!descripcion
                rs.MoveNext
                nLinea = nLinea + 1
            Wend
        End If
        rs.Close
    End If
End With
    
    
    
End Sub













Private Sub LoadGridDescSUBRubroseleccion()

Dim ssql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim nLinea As Long
    
    
With Me.GrdDescSubRubros
    .Clear
    .Cols = 3
    .TextMatrix(0, 0) = "#"
    .TextMatrix(0, 1) = "Sub Rubro"
    .TextMatrix(0, 2) = "Desc %"
    .ColWidth(0) = 500
    .ColWidth(1) = 3000
    .ColWidth(2) = 1000

    If Me.GrdDesc.Rows > 2 Then
        
        ssql = " SELECT subtiposdeproductos.Codigo, subtiposdeproductos.Descripcion, SubtipoXtipo.Idtipo " & _
           " FROM subtiposdeproductos INNER JOIN (Tipodeproductos INNER JOIN SubtipoXtipo ON Tipodeproductos.Codigo = SubtipoXtipo.Idtipo) ON subtiposdeproductos.Codigo = SubtipoXtipo.Idsubtipo " & _
           " WHERE (((SubtipoXtipo.Idtipo)= " & CLng(Me.GrdDesc.TextMatrix(Me.GrdDesc.RowSel, 0)) & "    ))"
        
        
        
        'rs.Open sSql, conn, adOpenDynamic, adLockOptimistic
        rs.Open ssql, conn, adLockOptimistic
        
        rs.MoveLast
        If Not (rs.BOF And rs.EOF) Then
            .Rows = rs.RecordCount + 1
            nLinea = 1
            rs.MoveFirst
            While Not rs.EOF
                .TextMatrix(nLinea, 0) = rs!codigo
                .TextMatrix(nLinea, 1) = rs!descripcion
                .TextMatrix(nLinea, 2) = 0
                
                rs.MoveNext
                nLinea = nLinea + 1
            Wend
        End If
        rs.Close
    End If
End With
    
    
    
End Sub











Private Sub FijarDescuento(nDescuento As Double)



Dim rsDesc As ADODB.Recordset

Set rsDesc = New ADODB.Recordset

Dim nMax As Long
Dim nDesp As Long
Dim nId As Long
Dim ssql As String

'sSql = "SELECT * FROM Clientes_DescuentoPorRubro WHERE   Idcliente  = " & Id
'rs.Open sSql, conn, adLockOptimistic
'rsDesc.Open sSql, conn, adOpenDynamic, adLockOptimistic

If GrdDesc.Rows > 2 Then
    nMax = GrdDesc.Rows - 1
    For nDesp = 1 To nMax
        
        nId = CLng(GrdDesc.TextMatrix(nDesp, 0))
        
        ssql = " SELECT * From Clientes_DescuentoPorRubro WHERE Idcliente = " & Id & " AND  IdRubro = " & nId
        
        rsDesc.Open ssql, conn, adOpenDynamic, adLockOptimistic
        
        
        'rscliente.Open Allcliente, conn, adOpenDynamic, adLockOptimistic
        
        
        
        
        
        
        If (rsDesc.BOF And rsDesc.EOF) Then
            rsDesc.AddNew
        End If
        
        rsDesc!idcliente = Id
        rsDesc!IdRubro = nId
        rsDesc!Descuento = nDescuento
        rsDesc.Update
        
        GrdDesc.TextMatrix(nDesp, 2) = nDescuento
        rsDesc.Close
    
    Next nDesp
End If
            

End Sub




















Private Sub CargarDescPorClientesSubRubro(idcliente As Long)



Dim nMax As Long
Dim nDesp As Long
Dim nId As Long
Dim ssql As String

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

lblCargando.Visible = True
sttCargando.Max = Me.GrdDescSubRubros.Rows - 1
sttCargando.Visible = True
DoEvents

'sSql = "SELECT * FROM Clientes_DescuentoPorRubro WHERE CodCli = " & idcliente
'rs.Open sSql, conn, adLockOptimistic

If Me.GrdDescSubRubros.Rows >= 2 Then
    nMax = GrdDescSubRubros.Rows - 1
    For nDesp = 1 To nMax
        sttCargando.Value = nDesp
        DoEvents
        nId = CLng(GrdDescSubRubros.TextMatrix(nDesp, 0))
        
        
        
      ssql = " SELECT  *  " & _
             " FROM ClientesDescuentosSubRubros " & _
            " WHERE Idcliente= " & idcliente & " AND  IdSubRubro = " & nId
        
        rs.Open ssql, conn, adOpenDynamic, adLockOptimistic
        
        
        
        If (rs.BOF And rs.EOF) Then
            rs.AddNew
                rs!idcliente = idcliente
                rs!IdSubRubro = nId
                rs!Descuento = 0
            rs.Update
            GrdDescSubRubros.TextMatrix(nDesp, 2) = 0
        Else
            GrdDescSubRubros.TextMatrix(nDesp, 2) = rs!Descuento
        End If
        
        
        rs.Close
    
    Next nDesp
End If
    
    
    
DoEvents
sttCargando.Visible = False
lblCargando.Visible = False

End Sub




























Private Sub FijarDescuentoSUBRubro(nDescuento As Double)



Dim rsDesc As ADODB.Recordset

Set rsDesc = New ADODB.Recordset

Dim nMax As Long
Dim nDesp As Long
Dim nId As Long
Dim ssql As String

'sSql = "SELECT * FROM Clientes_DescuentoPorRubro WHERE   Idcliente  = " & Id
'rs.Open sSql, conn, adLockOptimistic
'rsDesc.Open sSql, conn, adOpenDynamic, adLockOptimistic

If GrdDescSubRubros.Rows >= 2 Then
    nMax = GrdDescSubRubros.Rows - 1
     For nDesp = 1 To nMax
        nId = CLng(GrdDescSubRubros.TextMatrix(nDesp, 0))
        ssql = " SELECT *  From ClientesDescuentosSubRubros  WHERE  Idcliente =  " & Id & "   AND  IdSubRubro = " & nId
        rsDesc.Open ssql, conn, adOpenDynamic, adLockOptimistic
        
        If (rsDesc.BOF And rsDesc.EOF) Then
            rsDesc.AddNew
        End If
        
        rsDesc!idcliente = Id
        rsDesc!IdSubRubro = nId
        rsDesc!Descuento = nDescuento
        rsDesc.Update
        
        GrdDescSubRubros.TextMatrix(nDesp, 2) = nDescuento
        rsDesc.Close
    
    Next nDesp
End If
            



End Sub














Private Sub SaveValue()


Dim rsDesc As ADODB.Recordset
Set rsDesc = New ADODB.Recordset


Dim ssql As String
Dim nId As Long


ssql = " SELECT  *  From Clientes_DescuentoPorRubro WHERE  Idcliente= " & Id & " AND  IdRubro= " & CLng(GrdDesc.TextMatrix(GrdDesc.Row, 0))

rsDesc.Open ssql, conn, adOpenDynamic, adLockOptimistic


If (rsDesc.BOF And rsDesc.EOF) = False Then
    rsDesc!Descuento = Val(txtDesc.Text)
    rsDesc.Update
    GrdDesc.TextMatrix(GrdDesc.Row, 2) = Val(txtDesc.Text)
End If

    txtDesc.Visible = False
rsDesc.Close


End Sub























Private Sub SaveValueSubRubro()


Dim rsDesc As ADODB.Recordset
Set rsDesc = New ADODB.Recordset


Dim ssql As String
Dim nId As Long


ssql = " SELECT  *  From ClientesDescuentosSubRubros WHERE  Idcliente= " & Id & " AND  IdSubRubro= " & CLng(GrdDescSubRubros.TextMatrix(GrdDescSubRubros.Row, 0))

rsDesc.Open ssql, conn, adOpenDynamic, adLockOptimistic


If (rsDesc.BOF And rsDesc.EOF) = False Then
    rsDesc!Descuento = CDbl(Me.txtDescSubRubro.Text)
    rsDesc.Update
    GrdDescSubRubros.TextMatrix(GrdDescSubRubros.Row, 2) = CDbl(txtDescSubRubro.Text)
End If

txtDescSubRubro.Visible = False
rsDesc.Close




End Sub










Private Sub CompletarDatosClienteA5(ByRef datos As TPadronA5)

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

    TextRazSoc.Text = datos.RazonSocial

    txtdomfiscal.Text = datos.Domicilio

    TextLocal.Text = datos.Localidad

    TextCodigoPos.Text = datos.CodigoPostal

    ' -----------------------------------------
    ' Condicion frente al IVA
    ' -----------------------------------------

    ComboIva.ListIndex = datos.IndiceComboIVA

    ' -----------------------------------------
    ' Provincia
    ' -----------------------------------------

    If BuscarProvinciaA5( _
            conn, _
            datos.Provincia, _
            codigoProvincia, _
            descripcionProvincia) Then

        lblprovincia.Caption = descripcionProvincia
        lblIDprovincia.Caption = codigoProvincia
        
        If TextLocal.Text = "" And lblIDprovincia.Caption = 2 Then
            TextLocal.Text = "CAPITAL FEDERAL"
        End If
        
    Else

        lblprovincia.Caption = ""
        lblIDprovincia.Caption = ""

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
        Call CompletarDatosClienteA5(datos)
    Else
        MsgBox mensaje, vbExclamation
    End If



End Sub


