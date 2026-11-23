VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmABMFICHADEPRODUCTOS 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Actualización de Productos"
   ClientHeight    =   8520
   ClientLeft      =   2475
   ClientTop       =   1770
   ClientWidth     =   14055
   Icon            =   "frmABMFICHADEPRODUCTOS.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8520
   ScaleWidth      =   14055
   Begin TabDlg.SSTab SSTab1 
      Height          =   8055
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   13485
      _ExtentX        =   23786
      _ExtentY        =   14208
      _Version        =   393216
      Style           =   1
      Tabs            =   2
      TabHeight       =   520
      TabCaption(0)   =   "Datos"
      TabPicture(0)   =   "frmABMFICHADEPRODUCTOS.frx":0442
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Frame3"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Frame1"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Framecomandos"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).ControlCount=   3
      TabCaption(1)   =   "Busqueda"
      TabPicture(1)   =   "frmABMFICHADEPRODUCTOS.frx":045E
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Lblidbus"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).Control(1)=   "Label19"
      Tab(1).Control(1).Enabled=   0   'False
      Tab(1).Control(2)=   "lblcandadreg"
      Tab(1).Control(2).Enabled=   0   'False
      Tab(1).Control(3)=   "AdoControlBus"
      Tab(1).Control(3).Enabled=   0   'False
      Tab(1).Control(4)=   "DataGrid1"
      Tab(1).Control(4).Enabled=   0   'False
      Tab(1).Control(5)=   "Frame2"
      Tab(1).Control(5).Enabled=   0   'False
      Tab(1).ControlCount=   6
      Begin VB.Frame Framecomandos 
         Height          =   495
         Left            =   240
         TabIndex        =   37
         Top             =   360
         Width           =   1935
         Begin VB.CommandButton MOVERS 
            Height          =   315
            Index           =   2
            Left            =   1020
            Picture         =   "frmABMFICHADEPRODUCTOS.frx":047A
            Style           =   1  'Graphical
            TabIndex        =   41
            ToolTipText     =   "Proximo registro"
            Top             =   130
            Width           =   435
         End
         Begin VB.CommandButton MOVERS 
            Height          =   315
            Index           =   0
            Left            =   60
            Picture         =   "frmABMFICHADEPRODUCTOS.frx":05C4
            Style           =   1  'Graphical
            TabIndex        =   40
            ToolTipText     =   "Primer registro"
            Top             =   130
            Width           =   435
         End
         Begin VB.CommandButton MOVERS 
            Height          =   315
            Index           =   3
            Left            =   1440
            Picture         =   "frmABMFICHADEPRODUCTOS.frx":070E
            Style           =   1  'Graphical
            TabIndex        =   39
            ToolTipText     =   "Ultimo registro"
            Top             =   130
            Width           =   435
         End
         Begin VB.CommandButton MOVERS 
            Height          =   315
            Index           =   1
            Left            =   480
            Picture         =   "frmABMFICHADEPRODUCTOS.frx":0858
            Style           =   1  'Graphical
            TabIndex        =   38
            ToolTipText     =   "Anterior registro"
            Top             =   130
            Width           =   435
         End
      End
      Begin VB.Frame Frame2 
         Height          =   2295
         Left            =   -74760
         TabIndex        =   19
         Top             =   360
         Width           =   12855
         Begin VB.CheckBox CheckSStock 
            Caption         =   "Mostrar sin Stock"
            Height          =   255
            Left            =   7320
            TabIndex        =   95
            Top             =   1080
            Width           =   3135
         End
         Begin VB.TextBox txtCBarrasBusq 
            Height          =   285
            Left            =   2040
            TabIndex        =   92
            Top             =   1320
            Width           =   3375
         End
         Begin VB.CheckBox CheckInRubro 
            Caption         =   "Mostrar sin clasificacion de Rubros"
            Height          =   255
            Left            =   7320
            TabIndex        =   89
            Top             =   840
            Width           =   3135
         End
         Begin VB.CommandButton Command3 
            Height          =   315
            Left            =   8640
            Picture         =   "frmABMFICHADEPRODUCTOS.frx":09A2
            Style           =   1  'Graphical
            TabIndex        =   85
            Top             =   1920
            Width           =   375
         End
         Begin VB.CommandButton btnOrdenar 
            Caption         =   "Ordenar"
            Height          =   375
            Left            =   11160
            TabIndex        =   84
            Top             =   1320
            Width           =   1600
         End
         Begin VB.CheckBox CheckINActivos 
            Caption         =   "Mostrar solo articulos Inactivos"
            Height          =   255
            Left            =   7320
            TabIndex        =   83
            Top             =   600
            Width           =   2655
         End
         Begin VB.CheckBox CheckSINProveedor 
            Caption         =   "Mostrar solo articulos sin proveedor"
            Height          =   255
            Left            =   7320
            TabIndex        =   82
            Top             =   360
            Width           =   2895
         End
         Begin VB.ComboBox CmbBUSTIPOS 
            Height          =   315
            Left            =   120
            Style           =   2  'Dropdown List
            TabIndex        =   81
            Top             =   720
            Width           =   2775
         End
         Begin VB.ComboBox cmbSubTipo 
            Height          =   315
            Left            =   3000
            Style           =   2  'Dropdown List
            TabIndex        =   80
            Top             =   720
            Width           =   2415
         End
         Begin VB.CommandButton btnbusqquitarmedico 
            Height          =   285
            Left            =   5760
            Picture         =   "frmABMFICHADEPRODUCTOS.frx":0F2C
            Style           =   1  'Graphical
            TabIndex        =   75
            Top             =   360
            Width           =   375
         End
         Begin VB.CommandButton btnbusqaddmedico 
            Caption         =   "...."
            Height          =   285
            Left            =   5400
            TabIndex        =   74
            Top             =   360
            Width           =   375
         End
         Begin VB.TextBox txtbuscodigo 
            Height          =   285
            Left            =   120
            TabIndex        =   24
            Top             =   1320
            Width           =   1815
         End
         Begin VB.TextBox txtBusdescripcion 
            Height          =   285
            Left            =   120
            TabIndex        =   23
            Top             =   1920
            Width           =   4215
         End
         Begin VB.CommandButton btnBuscar 
            Caption         =   "Buscar"
            Height          =   585
            Left            =   12000
            Picture         =   "frmABMFICHADEPRODUCTOS.frx":14B6
            Style           =   1  'Graphical
            TabIndex        =   21
            Top             =   480
            Width           =   780
         End
         Begin VB.CommandButton Command1 
            Height          =   585
            Left            =   11160
            Picture         =   "frmABMFICHADEPRODUCTOS.frx":1A40
            Style           =   1  'Graphical
            TabIndex        =   20
            Top             =   480
            Width           =   780
         End
         Begin VB.Label Label23 
            AutoSize        =   -1  'True
            Caption         =   "Codigo Barras:"
            Height          =   195
            Left            =   2040
            TabIndex        =   93
            Top             =   1080
            Width           =   1035
         End
         Begin VB.Label lblOrdenar 
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   4440
            TabIndex        =   86
            Top             =   1920
            Width           =   4215
         End
         Begin VB.Label lblbusproveedor 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            Height          =   285
            Left            =   1200
            TabIndex        =   79
            Top             =   360
            Width           =   4215
         End
         Begin VB.Label lblIDProveeBUSSQ 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "0"
            Height          =   285
            Left            =   1920
            TabIndex        =   78
            Top             =   120
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label22 
            AutoSize        =   -1  'True
            Caption         =   "Proveedor"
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
            TabIndex        =   77
            Top             =   120
            Width           =   885
         End
         Begin VB.Label lblcodproveedbusqq 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            Height          =   285
            Left            =   120
            TabIndex        =   76
            Top             =   360
            Width           =   975
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Codigo:"
            Height          =   195
            Left            =   120
            TabIndex        =   26
            Top             =   1080
            Width           =   540
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            Caption         =   "Descripcion:"
            Height          =   195
            Left            =   120
            TabIndex        =   25
            Top             =   1680
            Width           =   885
         End
      End
      Begin VB.Frame Frame1 
         Height          =   3495
         Left            =   11280
         TabIndex        =   12
         Top             =   1560
         Width           =   1095
         Begin VB.CommandButton btnAlta 
            Caption         =   "Alta"
            Height          =   600
            Left            =   120
            Picture         =   "frmABMFICHADEPRODUCTOS.frx":2C8E
            Style           =   1  'Graphical
            TabIndex        =   17
            Top             =   240
            Width           =   870
         End
         Begin VB.CommandButton btnBaja 
            Caption         =   "Eliminar"
            Height          =   600
            Left            =   120
            Picture         =   "frmABMFICHADEPRODUCTOS.frx":3218
            Style           =   1  'Graphical
            TabIndex        =   16
            Top             =   1440
            Width           =   870
         End
         Begin VB.CommandButton btnModificacion 
            Caption         =   "Modificar"
            Height          =   600
            Left            =   120
            Picture         =   "frmABMFICHADEPRODUCTOS.frx":3362
            Style           =   1  'Graphical
            TabIndex        =   15
            Top             =   840
            Width           =   870
         End
         Begin VB.CommandButton btnGuardar 
            Caption         =   "Guardar"
            Height          =   600
            Left            =   120
            Picture         =   "frmABMFICHADEPRODUCTOS.frx":34AC
            Style           =   1  'Graphical
            TabIndex        =   14
            Top             =   2040
            Width           =   870
         End
         Begin VB.CommandButton btnCancelar 
            Cancel          =   -1  'True
            Caption         =   "Cerrar"
            Height          =   600
            Left            =   120
            Picture         =   "frmABMFICHADEPRODUCTOS.frx":35F6
            Style           =   1  'Graphical
            TabIndex        =   13
            Top             =   2640
            Width           =   870
         End
         Begin VB.Label lblFlato 
            BackStyle       =   0  'Transparent
            Height          =   255
            Left            =   7200
            TabIndex        =   18
            Top             =   480
            Width           =   975
         End
      End
      Begin VB.Frame Frame3 
         Height          =   5655
         Left            =   240
         TabIndex        =   1
         Top             =   840
         Width           =   10935
         Begin VB.CheckBox ChkSinStock 
            Caption         =   "Sin stock"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Left            =   9360
            TabIndex        =   94
            Top             =   7800
            Width           =   1575
         End
         Begin VB.TextBox txtcodigoBarra 
            BackColor       =   &H00C0E0FF&
            DataField       =   "Apellido"
            Height          =   315
            Left            =   5160
            MaxLength       =   30
            TabIndex        =   91
            Top             =   240
            Width           =   3615
         End
         Begin VB.TextBox txtprecioAnterior 
            Alignment       =   1  'Right Justify
            BackColor       =   &H008080FF&
            DataField       =   "Apellido"
            Height          =   315
            Left            =   6960
            Locked          =   -1  'True
            TabIndex        =   72
            Text            =   "0.00"
            Top             =   7920
            Width           =   1575
         End
         Begin VB.TextBox txtUbicacion 
            BackColor       =   &H00C0E0FF&
            DataField       =   "Apellido"
            Height          =   315
            Left            =   1560
            MaxLength       =   30
            TabIndex        =   70
            Top             =   2040
            Width           =   4575
         End
         Begin VB.TextBox txtidpeso 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0E0FF&
            DataField       =   "Nombres"
            Height          =   315
            Left            =   10800
            Locked          =   -1  'True
            TabIndex        =   66
            Text            =   "0"
            Top             =   5880
            Visible         =   0   'False
            Width           =   375
         End
         Begin VB.CommandButton btnaddpeso 
            Caption         =   "..."
            Height          =   315
            Left            =   8880
            TabIndex        =   65
            Top             =   6480
            Width           =   255
         End
         Begin VB.CommandButton btnDelImg 
            Caption         =   "-"
            Height          =   315
            Left            =   9840
            TabIndex        =   64
            Top             =   3240
            Width           =   315
         End
         Begin VB.CommandButton btnAddImg 
            Caption         =   "+"
            Height          =   315
            Left            =   9840
            TabIndex        =   63
            Top             =   2880
            Width           =   315
         End
         Begin VB.Frame Frame4 
            Caption         =   "Imagen"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2415
            Left            =   6480
            TabIndex        =   62
            Top             =   1320
            Width           =   3375
            Begin MSComDlg.CommonDialog Dlg 
               Left            =   2040
               Top             =   600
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
               Height          =   2055
               Left            =   120
               Stretch         =   -1  'True
               Top             =   240
               Width           =   3135
            End
         End
         Begin VB.TextBox txtdureza 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0E0FF&
            DataField       =   "Nombres"
            Height          =   315
            Left            =   2760
            TabIndex        =   60
            Top             =   7200
            Width           =   2415
         End
         Begin VB.TextBox txtcodrefdelproveedor 
            BackColor       =   &H00C0E0FF&
            DataField       =   "Nombres"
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
            Left            =   8880
            TabIndex        =   58
            Top             =   960
            Width           =   1935
         End
         Begin VB.TextBox txtimpuesto 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0E0FF&
            DataField       =   "Nombres"
            Height          =   315
            Left            =   3240
            TabIndex        =   56
            Top             =   7560
            Width           =   1215
         End
         Begin VB.TextBox txtpesodeproducto 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0E0FF&
            DataField       =   "Nombres"
            Height          =   315
            Left            =   7920
            Locked          =   -1  'True
            TabIndex        =   53
            Top             =   6600
            Width           =   1095
         End
         Begin VB.TextBox coeifdemedida 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0E0FF&
            DataField       =   "Nombres"
            Height          =   315
            Left            =   3240
            TabIndex        =   51
            Top             =   7920
            Width           =   1335
         End
         Begin VB.CommandButton Command2 
            Height          =   315
            Left            =   6000
            Picture         =   "frmABMFICHADEPRODUCTOS.frx":3740
            Style           =   1  'Graphical
            TabIndex        =   49
            Top             =   1320
            Width           =   375
         End
         Begin VB.CommandButton Command4 
            Caption         =   "..."
            Height          =   315
            Left            =   8040
            TabIndex        =   48
            Top             =   960
            Width           =   375
         End
         Begin VB.CommandButton btnquitarnombre 
            Height          =   315
            Left            =   8400
            Picture         =   "frmABMFICHADEPRODUCTOS.frx":3CCA
            Style           =   1  'Graphical
            TabIndex        =   47
            Top             =   960
            Width           =   375
         End
         Begin VB.CommandButton btnaddTPRODUCTO 
            Caption         =   "..."
            Height          =   315
            Left            =   5640
            TabIndex        =   28
            Top             =   1320
            Width           =   375
         End
         Begin VB.ComboBox cmbunidades 
            BackColor       =   &H00C0E0FF&
            Height          =   315
            Left            =   11640
            Style           =   2  'Dropdown List
            TabIndex        =   7
            Top             =   7440
            Width           =   1695
         End
         Begin VB.TextBox txtdescripcion 
            BackColor       =   &H00C0E0FF&
            DataField       =   "Apellido"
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
            Left            =   1560
            MaxLength       =   50
            TabIndex        =   6
            Top             =   600
            Width           =   7215
         End
         Begin VB.TextBox txtcodigo 
            BackColor       =   &H00C0E0FF&
            DataField       =   "Nombres"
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
            Left            =   1560
            TabIndex        =   5
            Top             =   240
            Width           =   1815
         End
         Begin VB.TextBox txtptodepedido 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0E0FF&
            DataField       =   "Apellido"
            Height          =   315
            Left            =   8400
            TabIndex        =   4
            Text            =   "0"
            Top             =   3840
            Width           =   975
         End
         Begin VB.TextBox txtobservaciones 
            BackColor       =   &H00C0E0FF&
            DataField       =   "Apellido"
            Height          =   915
            Left            =   1560
            MultiLine       =   -1  'True
            TabIndex        =   3
            Top             =   2400
            Width           =   4575
         End
         Begin VB.CheckBox ChkprovActivoSN 
            Caption         =   "Activo"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Left            =   6480
            TabIndex        =   2
            Top             =   4320
            Width           =   1215
         End
         Begin VB.PictureBox Picture1 
            BackColor       =   &H00C0FFFF&
            Height          =   1455
            Left            =   1560
            ScaleHeight     =   1395
            ScaleWidth      =   4515
            TabIndex        =   31
            Top             =   3360
            Width           =   4575
            Begin VB.TextBox txtPreciobase 
               Alignment       =   1  'Right Justify
               DataField       =   "Apellido"
               Height          =   315
               Left            =   1560
               TabIndex        =   35
               Text            =   "0"
               Top             =   120
               Width           =   1935
            End
            Begin VB.TextBox txtUtilidad 
               Alignment       =   1  'Right Justify
               DataField       =   "Apellido"
               Height          =   315
               Left            =   2400
               TabIndex        =   33
               Text            =   "0"
               Top             =   480
               Width           =   1095
            End
            Begin VB.Label LblprecioVTA 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "0"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   13.5
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   495
               Left            =   1560
               TabIndex        =   42
               Top             =   840
               Width           =   1935
            End
            Begin VB.Label Label4 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E0E0E0&
               Caption         =   "Precio Base:"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H000000FF&
               Height          =   240
               Left            =   120
               TabIndex        =   36
               Top             =   120
               Width           =   1350
            End
            Begin VB.Label Label3 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E0E0E0&
               Caption         =   "Utilidad:"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H000000FF&
               Height          =   240
               Left            =   120
               TabIndex        =   34
               Top             =   480
               Width           =   885
            End
            Begin VB.Label Label18 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E0E0E0&
               Caption         =   "Precio Vta.:"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H000000FF&
               Height          =   240
               Left            =   120
               TabIndex        =   32
               Top             =   960
               Width           =   1215
            End
         End
         Begin VB.Label Label25 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Descripcion:"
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
            Left            =   20
            TabIndex        =   97
            Top             =   600
            Width           =   1500
         End
         Begin VB.Label Label24 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Cod. de barras"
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
            Left            =   3480
            TabIndex        =   96
            Top             =   240
            Width           =   1545
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E0E0E0&
            Caption         =   "Precio anterior"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5760
            TabIndex        =   73
            Top             =   8040
            Width           =   1260
         End
         Begin VB.Label Label21 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Ubicacion:"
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
            Left            =   105
            TabIndex        =   71
            Top             =   2040
            Width           =   1395
         End
         Begin VB.Label lblcodigosubtipo 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0E0FF&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "0"
            Height          =   315
            Left            =   600
            TabIndex        =   69
            Top             =   3720
            Visible         =   0   'False
            Width           =   495
         End
         Begin VB.Label Label20 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Sub Rubro:"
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
            Left            =   330
            TabIndex        =   68
            Top             =   1680
            Width           =   1170
         End
         Begin VB.Label lblsubtipoproductos 
            BackColor       =   &H00C0E0FF&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   1560
            TabIndex        =   67
            Top             =   1680
            Width           =   4095
         End
         Begin VB.Label Label13 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Dureza:"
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
            TabIndex        =   61
            Top             =   7320
            Width           =   810
         End
         Begin VB.Label Label11 
            Caption         =   "Codigo del producto del proveedor:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   480
            Left            =   8880
            TabIndex        =   59
            Top             =   480
            Width           =   1815
         End
         Begin VB.Label lblcodigoproveedor 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0E0FF&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   1560
            TabIndex        =   57
            Top             =   960
            Width           =   735
         End
         Begin VB.Label Label17 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Impuesto"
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
            Left            =   2040
            TabIndex        =   55
            Top             =   7560
            Width           =   1035
            WordWrap        =   -1  'True
         End
         Begin VB.Label Label16 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Kg."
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
            Left            =   9600
            TabIndex        =   54
            Top             =   6480
            Width           =   345
         End
         Begin VB.Label Label15 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Peso:"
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
            Left            =   7320
            TabIndex        =   52
            Top             =   6480
            Width           =   675
            WordWrap        =   -1  'True
         End
         Begin VB.Label Label14 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Coefi. Unidad de Medida"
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
            Left            =   480
            TabIndex        =   50
            Top             =   7920
            Width           =   2640
            WordWrap        =   -1  'True
         End
         Begin VB.Label lbldesproveedor 
            BackColor       =   &H00C0E0FF&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   2280
            TabIndex        =   46
            Top             =   960
            Width           =   5895
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Proveedor:"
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
            Left            =   0
            TabIndex        =   45
            Top             =   960
            Width           =   1500
         End
         Begin VB.Label lblidproveedor 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0E0FF&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   6600
            TabIndex        =   44
            Top             =   6480
            Visible         =   0   'False
            Width           =   375
         End
         Begin VB.Label Lblcodtipo 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0E0FF&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "0"
            Height          =   315
            Left            =   600
            TabIndex        =   43
            Top             =   3240
            Visible         =   0   'False
            Width           =   495
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Rubro:"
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
            Left            =   795
            TabIndex        =   30
            Top             =   1320
            Width           =   705
         End
         Begin VB.Label Lbltipodeproducto 
            BackColor       =   &H00C0E0FF&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   1560
            TabIndex        =   29
            Top             =   1320
            Width           =   4095
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Codigo:"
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
            Left            =   20
            TabIndex        =   11
            Top             =   285
            Width           =   1500
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Punto de pedido:"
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
            Left            =   6480
            TabIndex        =   10
            Top             =   3840
            Width           =   1770
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "Unidad:"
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
            Left            =   11640
            TabIndex        =   9
            Top             =   7200
            Width           =   1035
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Obs.:"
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
            Left            =   105
            TabIndex        =   8
            Top             =   2640
            Width           =   1395
         End
      End
      Begin MSDataGridLib.DataGrid DataGrid1 
         Height          =   4695
         Left            =   -74760
         TabIndex        =   22
         Top             =   2760
         Width           =   12855
         _ExtentX        =   22675
         _ExtentY        =   8281
         _Version        =   393216
         AllowUpdate     =   0   'False
         AllowArrows     =   -1  'True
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
         Left            =   -60240
         Top             =   2280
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
      Begin VB.Label lblcandadreg 
         Alignment       =   1  'Right Justify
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
         Height          =   255
         Left            =   -63360
         TabIndex        =   88
         Top             =   7560
         Width           =   1215
      End
      Begin VB.Label Label19 
         Caption         =   "Cantidad de Articulos:"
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
         Left            =   -65640
         TabIndex        =   87
         Top             =   7560
         Width           =   2535
      End
      Begin VB.Label Lblidbus 
         Caption         =   "0"
         DataField       =   "IDp"
         DataSource      =   "AdoControlBus"
         Height          =   255
         Left            =   -60120
         TabIndex        =   27
         Top             =   1680
         Width           =   495
      End
   End
   Begin VB.Label lblcodigoautorizacion 
      Caption         =   "0"
      Height          =   495
      Left            =   14880
      TabIndex        =   90
      Top             =   2160
      Width           =   1215
   End
End
Attribute VB_Name = "frmABMFICHADEPRODUCTOS"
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

'Const fmtNro = "######0.00"

Const fmtNro = "####,##0.00"


Dim rutaimg As String

Dim xtipo As Long










Private Sub btnAddImg_Click()


On Error GoTo ImagenVacia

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

Private Sub btnaddpeso_Click()


frmAMBPESOPROD.lblestadodestino.Caption = "ABMPROD"

frmAMBPESOPROD.Show vbModal


End Sub

Private Sub btnaddTPRODUCTO_Click()


'frmAMBTIPODEPRODUCTO.Show vbModal

frmAMBSubTiposXTipos.lblDestino.Caption = "ABMProductos"

frmAMBSubTiposXTipos.Show vbModal




End Sub

Private Sub btnAlta_Click()

modif = False
Call ResetData

txtptodepedido.Text = "0"  'Format(0, fmtNro)
txtPreciobase.Text = Format(0, fmtNro)
Me.txtUtilidad.Text = Format(0, fmtNro)
Me.LblprecioVTA.Caption = Format(0, fmtNro)
coeifdemedida.Text = Format(0, fmtNro)
txtpesodeproducto.Text = Format(0, fmtNro)
txtimpuesto.Text = Format(0, fmtNro)

ChkprovActivoSN.Value = 1


ChkSinStock.Value = 0




Call EnableEdit(True)
Me.cmbunidades.Text = "u."

'Me.Lblcodtipo.Caption = ""
'Me.Lbltipodeproducto.Caption = ""

'Me.txtcodigo.Text = UltimoCodigo


Me.txtCodigo.SetFocus



End Sub

Private Sub btnBaja_Click()


Dim ssql As String
Dim sMsg As String
Dim rsa As New ADODB.Recordset









'sSql = "UPDATE Laboratorios SET " & _
               " Nombre = '" & txtNombre.Text & "' ," & _
               " Registro = '" & Me.txtRegistro.Text & "' ," & _
               " Deleted = 0, " & _
               " IdLastUser = '" & GL_UserID & "'" & _
               " WHERE id = " & nId
    
    







lblcodigoautorizacion.Caption = "0"
    
    
    
With frmLogOn_Inicial
    
    'frmABMFICHADEPRODUCTOS
    
    .lblDestino.Caption = "ABMPRODTOSDEL"
    .Show vbModal

End With
    
    

If lblcodigoautorizacion.Caption = "4007" Then

    

        'sSql = " UPDATE Productos SET Productos.Eliminado = True " & _
               " WHERE   Productos.Id  = " & id
        
        
        ssql = " SELECT Productos.ID, Productos.Codigoart, Productos.Descripcion, Tipodeproductos.Descripcion " & _
               " FROM Productos INNER JOIN Tipodeproductos ON Productos.Tipo = Tipodeproductos.Codigo " & _
               " WHERE (((Productos.ID)= " & Id & "))"
        
        
        rsa.Open ssql, sConn, adOpenStatic, adLockOptimistic

        If (rsa.BOF And rsa.EOF) = False Then
            
            sMsg = ""
            sMsg = sMsg & Chr(13) & " - " & rsa.Fields!Codigoart
            sMsg = sMsg & Chr(13) & " - " & rsa.Fields!Descripcion
            sMsg = sMsg & Chr(13) & " - " & rsa.Fields!Descripcion
            
            
            
            
        
        End If
        
        rsa.Close
        
        
    If MsgBox(sMsg & Chr(13) & "¿Confirma Eliminar?", vbYesNo + vbInformation, "Atencion") = vbYes Then
        
        
        
        
        ssql = " DELETE * From Productos WHERE  Productos.ID = " & Id
        sConn.Execute ssql

        sRs.Close
        allsql = " SELECT * From Productos where Eliminado = 0  ORDER BY  Codigoart "
        sRs.Open allsql, sConn, adOpenDynamic, adLockOptimistic
        Call ResetData
        Call EnableEdit(False)
        
        If (sRs.BOF And sRs.EOF) = False Then
            Call MostrarRegistro
        End If

    End If

End If




End Sub

Private Sub btnBuscar_Click()
    Call Busquedadatos
End Sub



Private Sub btnbusqaddmedico_Click()

With frmBUSPROVEEDORES
    .lblDestino.Caption = "BUSfichaPtos"
    .Show vbModal
End With



End Sub

Private Sub btnbusqquitarmedico_Click()
    
    lblIDProveeBUSSQ.Caption = 0
    lblcodproveedbusqq.Caption = ""
    lblbusproveedor.Caption = ""

End Sub

Private Sub btnCancelar_Click()
Dim idxt As Long

            If lInEdit Then
                
                'idxt = sRs.Fields!id
                
                
                Call ADOCancel(sRs)
                Call EnableEdit(False)
                
                If ADOLast(sRs) Then
                    'Call ResetData
                    'Call MostrarRegistro
                    'sRs.Find "Id= " & idxt
                    Call ResetData
                    Call MostrarRegistro
                
                End If
                
                'sRs.Find "Id= " & idxt
                'Call ResetData
                'Call Registroxcancel

                
            Else
                
                Unload Me
            
            End If


End Sub

Private Sub btnDelImg_Click()

    Set ImgVISTA.Picture = Nothing
    
    rutaimg = "Borrar"

End Sub

Private Sub btnGuardar_Click()
    Dim sMsg As String
    
    
    If modif = False Then
        If altaduplicadoSN(Me.txtCodigo.Text) = True Then
            MsgBox "El codigo ingresado ya existe ", vbInformation, "Atencion"
            Exit Sub
        End If
    End If
    
    
    sMsg = ""
    
    If Not Len(Trim$(txtCodigo.Text)) > 0 Then
        sMsg = sMsg & Chr(13) & "- Codigo "
    End If
    
    If Not Len(Trim$(Lbltipodeproducto.Caption)) > 0 Then
        sMsg = sMsg & Chr(13) & "- Tipo de Producto "
    End If
    
    
    If Not Len(Trim$(Me.lblcodigosubtipo.Caption)) > 0 Then
        sMsg = sMsg & Chr(13) & "- Sub Tipo de Producto "
    End If
    
    
    
    If Not Len(Trim$(txtDescripcion.Text)) > 0 Then
        sMsg = sMsg & Chr(13) & "- Descripcion "
    End If
    
    
    
    'If Not Len(Trim$(cmbunidades.Text)) > 0 Then
    '    sMsg = sMsg & Chr(13) & "- Unidad "
    'End If
    
    
    
    If lblidproveedor.Caption = 0 Then
        sMsg = sMsg & Chr(13) & "- Proveedor "
    End If
    
    
    
    
    
    
    
    
    
    If sMsg <> "" Then
        sMsg = "Faltan  datos " & sMsg
        MsgBox sMsg, vbInformation, "Atencion"
        Exit Sub
    Else
        Call GuardarRegistro
        Call EnableEdit(False)
    End If
    
    
    
    sRs.Close
    allsql = " SELECT * From Productos where  Eliminado = 0  ORDER BY  Codigoart "
    sRs.Open allsql, sConn, adOpenDynamic, adLockOptimistic
    If modif = False Then
        MsgBox "Producto Ingresado correctamente ", vbInformation
    End If





End Sub

Private Sub btnModificacion_Click()
    modif = True
    EnableEdit True

End Sub


Private Sub btnOrdenar_Click()

With frmBUS_ParaOrdenar
    .lblDestino.Caption = "Fichaproductos"
    .Show vbModal
End With

Call Busquedadatos


End Sub

Private Sub btnquitarnombre_Click()
    lblcodigoproveedor.Caption = ""
    lbldesproveedor.Caption = ""
    lblidproveedor.Caption = 0
End Sub

Private Sub CmbBUSTIPOS_Click()

xtipo = Me.CmbBUSTIPOS.ItemData(Me.CmbBUSTIPOS.ListIndex)
Call SubTiposscargo(xtipo)



End Sub

Private Sub coeifdemedida_GotFocus()


    coeifdemedida.SelStart = 0
    coeifdemedida.SelLength = Len(coeifdemedida.Text)


End Sub

Private Sub Command1_Click()
    
    lblIDProveeBUSSQ.Caption = 0
    lblcodproveedbusqq.Caption = ""
    lblbusproveedor.Caption = ""
    txtBusCodigo.Text = ""
    txtBusDescripcion.Text = ""
    CheckINActivos.Value = 0
    CheckSINProveedor.Value = 0
    
    
    txtCBarrasBusq.Text = ""
    
    
    CmbBUSTIPOS.Text = "Todos"

    
    Call Busquedadatos
End Sub





Private Sub Command3_Click()

lblOrdenar.Caption = ""


End Sub

Private Sub Command4_Click()

OPIMPRIMIR = ""
OPIMPRIMIR = "ADDPROVXPROD"
frmBUSPROVEEDORES.Show vbModal
OPIMPRIMIR = ""



End Sub

Private Sub DataGrid1_DblClick()
    sRs.Close
    sRs.Open " SELECT * FROM Productos  where Id =  " & Int(lblIDBUS.Caption), sConn, adOpenDynamic, adLockOptimistic
    
    Call limpiarcontrolesauto(Me)
    Set ImgVISTA.Picture = Nothing
    
    Call MostrarRegistro
    
    Me.SSTab1.Tab = 0
    sRs.Close
    sRs.Open " SELECT * From Productos where  Eliminado = 0  ORDER BY Codigoart ", sConn, adOpenDynamic, adLockOptimistic
End Sub

Private Sub DataGrid1_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        sRs.Close
        sRs.Open " SELECT * FROM Productos  where Id = " & Int(lblIDBUS.Caption), sConn, adOpenDynamic, adLockOptimistic
        Call limpiarcontrolesauto(Me)
        Set ImgVISTA.Picture = Nothing
        Call MostrarRegistro
        
        Me.SSTab1.Tab = 0
        sRs.Close
        sRs.Open " SELECT * From Productos where  Eliminado = 0  ORDER BY Codigoart ", sConn, adOpenDynamic, adLockOptimistic
    End If
End Sub

Private Sub Form_Activate()
    If lFirstActivate Then
        lFirstActivate = False
        EnableEdit False
        Call cargotipos
        
    End If
End Sub

Private Sub Form_Load()
    Call CenterWin(Me)
    
    lFirstActivate = True
    
    
    
    SSTab1.Tab = 0
    
    Set sConn = New ADODB.Connection
    sConn.ConnectionString = Connect
    sConn.Open
    
    Set sRs = New ADODB.Recordset
    
    'allsql = " SELECT * From Productos where Eliminado = false  ORDER BY  Descripcion "
    
    
    allsql = " SELECT * From Productos where Eliminado = 0  ORDER BY  Codigoart "
    
    sRs.Open allsql, sConn, adOpenDynamic, adLockOptimistic
    
    Call ResetData
    Call EnableEdit(False)
    If (sRs.BOF And sRs.EOF) = False Then
        Call MostrarRegistro
    End If
    
    
    
    Call Busquedadatos
    

    Call PieDeFormulario(Me)
End Sub

Function EnableEdit(lEdit As Boolean)
    
    lInEdit = lEdit
    
    
    
    Frame3.Enabled = lEdit
    
    
    Me.SSTab1.TabVisible(1) = Not lEdit
    'Me.SSTab1.TabVisible(2) = Not lEdit

    
    
    Framecomandos.Enabled = Not lEdit
    
    btnAlta.Enabled = Not lEdit
    btnBaja.Enabled = Not lEdit
    btnModificacion.Enabled = Not lEdit
    btnGuardar.Enabled = lEdit
    btnCancelar.Caption = IIf(lEdit, "Cancelar", "Cerrar")


End Function

Private Sub Form_Unload(Cancel As Integer)
    
    
    'Unload frmABMFICHADEPRODUCTOSMEMO
    
    sRs.Close
    sConn.Close
    Set sRs = Nothing
    Set sConn = Nothing
End Sub

Private Sub ResetData()
    'Tesetear los valores para un registro nuevo
    
    Me.Lblcodtipo.Caption = 0
    Me.Lbltipodeproducto.Caption = ""
    
    Me.lblcodigosubtipo.Caption = 0
    Me.lblsubtipoproductos.Caption = ""
    
    
    
    
    lblcodigoproveedor.Caption = ""
    lbldesproveedor.Caption = ""
    lblidproveedor.Caption = 0
    
    
    
    txtidpeso.Text = 0
    
    
    
    
    
    
    
    Call limpiarcontrolesauto(Me)
    Call unidades
    
    Set ImgVISTA.Picture = Nothing

    txtprecioAnterior.Text = "0.00"
    



End Sub

Private Sub DeleteData()
    'Borra el registro
End Sub

Private Sub MostrarRegistro()
    'Actualiza los controles de muestra de registyro
    On Local Error GoTo SalioError
    With sRs
        If Not .EOF And Not .BOF Then
            Id = .Fields("Id").Value
            txtCodigo.Text = .Fields("Codigoart").Value
            txtDescripcion.Text = .Fields("Descripcion").Value
            Lbltipodeproducto.Caption = Nombredetipo(.Fields("tipo").Value)
            Lblcodtipo.Caption = .Fields("tipo").Value
            Me.lblsubtipoproductos.Caption = NombredelSUB_tipo(.Fields("subtipo").Value)
            Me.lblcodigosubtipo.Caption = .Fields("subtipo").Value
            txtcodigoBarra.Text = IIf(IsNull(.Fields!CBarras), "", .Fields!CBarras)
            txtptodepedido.Text = NullVacio(.Fields("PuntodePedido").Value)
            txtobservaciones.Text = NullVacio(.Fields("Obs").Value)
            Me.txtUbicacion.Text = NullVacio(.Fields("Ubicacion").Value)
            txtPreciobase.Text = NullVacio(Format(.Fields("PrecioBase").Value, fmtNro))
            txtUtilidad.Text = NullVacio(Format(.Fields("Utilidad").Value, fmtNro))
            LblprecioVTA.Caption = NullVacio(Format(.Fields("PrecioVta").Value, fmtNro))
            txtprecioAnterior.Text = NullVacio(Format(.Fields("PVtaAnterior").Value, fmtNro))
            txtimpuesto.Text = NullVacio(Format(.Fields("ImpVTA").Value, fmtNro))
            coeifdemedida.Text = NullVacio(.Fields("CoefiUDM").Value)
            Me.txtcodrefdelproveedor.Text = NullVacio(.Fields!Claverefdelprov)
            Call proveedordelprod(.Fields!Proveedor)
            If .Fields("Activo").Value = True Then
                Me.ChkprovActivoSN.Value = 1
            Else
                Me.ChkprovActivoSN.Value = 0
            End If
            
            If .Fields!SinStock = True Then
                ChkSinStock.Value = 1
            Else
                ChkSinStock.Value = 0
            End If
            
            'Call pesoxprodver(.Fields!Idpeso)
            
            Dim Stream As ADODB.Stream
            ' Nuevo objeto Stream para poder leer el campo de imagen
            Set Stream = New ADODB.Stream
            ' Especifica el tipo de datos ( binario )
            Stream.Type = adTypeBinary
            Stream.Open
            ' verifica con la función IsNull que el campo no tenga _
            un valor Nulo ya que si no da error, en ese caso sale de la función
            If IsNull(.Fields("imagen").Value) Then
                'GoTo error_Function
            Else
                ' Graba los datos en el objeto stream
                Stream.Write .Fields("Imagen").Value
                Stream.SaveToFile Connectrpt & "temp.jpg", adSaveCreateOverWrite
                Set ImgVISTA.Picture = LoadPicture(Connectrpt & "temp.jpg")
                Kill Connectrpt & "temp.jpg"
            End If
            
            If Stream.State = adStateOpen Then
                Stream.Close
            End If
            
            If Not Stream Is Nothing Then
                Set Stream = Nothing
            End If
        End If
    End With
    
    
SalioError:


Exit Sub


    
    
End Sub


Private Sub GuardarRegistro()
    'Actuliza la base con los controles
    'On Error GoTo UnError
    Dim okrs As Boolean
    If modif = False Then
        sRs.Close
        sRs.Open "SELECT * FROM Productos ", sConn, adOpenKeyset, adLockOptimistic
        sRs.AddNew
    Else
        sRs.Close
        sRs.Open "  SELECT  *  From Productos WHERE ID  = " & Id, sConn, adOpenDynamic, adLockOptimistic
        If (sRs.BOF And sRs.EOF) = False Then
            okrs = True
        End If
    End If
    
    If modif = True And okrs = False Then
        Exit Sub
    End If
    
    sRs.Fields("Codigoart").Value = txtCodigo.Text
    sRs.Fields("Descripcion").Value = txtDescripcion.Text
    sRs.Fields!CBarras = Me.txtcodigoBarra.Text
    sRs.Fields("tipo").Value = Lblcodtipo.Caption
    sRs.Fields("UnidadVta").Value = "UN"
    sRs.Fields("PuntodePedido").Value = IIf(IsNumeric(txtptodepedido.Text) = True, CDbl(txtptodepedido.Text), 0)
    sRs.Fields("PrecioBase").Value = IIf(IsNumeric(txtPreciobase.Text) = True, CDbl(txtPreciobase.Text), 0)
    sRs.Fields("Utilidad").Value = IIf(IsNumeric(txtUtilidad.Text) = True, CDbl(txtUtilidad.Text), 0)
    sRs.Fields("PrecioVta").Value = IIf(IsNumeric(LblprecioVTA.Caption) = True, CDbl(LblprecioVTA.Caption), 0)
    sRs.Fields!CoefiUDM = IIf(IsNumeric(coeifdemedida.Text) = True, CDbl(coeifdemedida.Text), 0)
    sRs.Fields!ImpVTA = IIf(IsNumeric(txtimpuesto.Text) = True, CDbl(txtimpuesto.Text), 0)
    
    'sRs.Fields!PESO = IIf(IsNumeric(txtpesodeproducto.Text) = True, CDbl(txtpesodeproducto.Text), 0)

    sRs.Fields!Proveedor = IIf(IsNumeric(Me.lblidproveedor.Caption) = True, Me.lblidproveedor.Caption, 0)
    sRs.Fields!Claverefdelprov = Me.txtcodrefdelproveedor.Text
        
        
    
    Dim Stream As ADODB.Stream
    'Nuevo objeto ADODB Stream
    Set Stream = New ADODB.Stream
    ' dato de tipo binario
    Stream.Type = adTypeBinary
    Stream.Open
    ' verifica que la ruta del gráfico no sea una cadena vacía
    ' lee la imagen desde el path

    If rutaimg <> "" And rutaimg <> "Borrar" Then
        Stream.LoadFromFile rutaimg
        ' La guarda en campo
        sRs.Fields("Imagen").Value = Stream.Read
    ElseIf rutaimg = "Borrar" Then
        sRs.Fields("Imagen").Value = ""  'Stream.Read
    End If
    ' actualiza los cambios
    ' cierra el recordset y elimina la referencia

    If Stream.State = adStateOpen Then
        Stream.Close
    End If

    If Not Stream Is Nothing Then
        Set Stream = Nothing
    End If
    
    
    If Me.ChkprovActivoSN.Value = 1 Then
        sRs.Fields("Activo").Value = 1
    Else
        sRs.Fields("Activo").Value = 0
    End If
    
    If ChkSinStock.Value = 1 Then
        sRs.Fields!SinStock = 1
    Else
        sRs.Fields!SinStock = 0
    End If
    
    sRs.Fields!subtipo = Me.lblcodigosubtipo.Caption
    sRs!Obs = Trim$(txtobservaciones)
    sRs!Ubicacion = Trim$(txtUbicacion)
    sRs.Fields("Eliminado").Value = 0
    
    sRs.Update
    
    
    
    'Exit Sub
    
'UnError:
  '  MsgBox Err.Description, vbOKOnly + vbExclamation, "Error"
  '  ADOCancel sRs
End Sub



Private Function UltimoCodigo() As Long



'Dim sSql As String
'Dim sRsA As New ADODB.Recordset

''sSql = "SELECT Codigo From Proveedores ORDER BY Codigo "
''sRsA.Open ssql, sConn, adOpenDynamic, adLockOptimistic

'sSql = " SELECT Productos.Codigoart From Productos ORDER BY Productos.Codigoart "


'sRsA.Open sSql, sConn, adOpenStatic, adLockOptimistic
'If (sRsA.BOF And sRsA.EOF) = False Then
'    sRsA.MoveLast
'    UltimoCodigo = CLng(sRsA.Fields("Codigoart").Value) + 1
'End If
'sRsA.Close


End Function




Private Sub SSTab1_Click(PreviousTab As Integer)
If SSTab1.Tab = 1 Then
    If Me.btnGuardar.Enabled = False Then
        'btnBuscar_Click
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












Private Function Busquedadatos()




    Dim ssql As String
    
    MousePointer = vbHourglass
    
    ssql = ""
    
    If Len(Trim$(Me.txtBusCodigo.Text)) > 0 Then
        ssql = " WHERE Codigoart LIKE '%" & Trim$(Me.txtBusCodigo.Text) & "%' "
    End If
    
    
    If Len(Trim$(Me.txtBusDescripcion.Text)) > 0 Then
        ssql = IIf(Len(ssql) > 0, ssql & " AND ", " WHERE ")
        ssql = ssql & " Descripcion LIKE '%" & Trim$(Me.txtBusDescripcion.Text) & "%' "
    End If
    
    
    
    If Len(Trim$(Me.txtCBarrasBusq.Text)) > 0 Then
        ssql = IIf(Len(ssql) > 0, ssql & " AND ", " WHERE ")
        ssql = ssql & " CBarras  = '" & Trim$(txtCBarrasBusq.Text) & "'  "
    End If
    
    
    
    
    If Len(Trim$(Me.CmbBUSTIPOS.Text)) > 0 And CmbBUSTIPOS.Text <> "Todos" Then
        ssql = IIf(Len(ssql) > 0, ssql & " AND ", " where ")
        ssql = ssql & " Tipodeproductos.Descripcion LIKE '%" & Trim$(CmbBUSTIPOS.Text) & "%' "
    End If
    
    
    
    
    If lblIDProveeBUSSQ.Caption > 0 Then
        ssql = IIf(Len(ssql) > 0, ssql & " AND ", " where  ")
        ssql = ssql & " Productos.Proveedor = " & lblIDProveeBUSSQ.Caption
    End If
    
    
    
    If Len(Trim$(Me.cmbSubTipo.Text)) > 0 And cmbSubTipo.Text <> "Todos" Then
        ssql = IIf(Len(ssql) > 0, ssql & " AND ", " WHERE ")
        ssql = ssql & " subtiposdeproductos.Descripcion  LIKE '%" & Trim$(Me.cmbSubTipo.Text) & "%'"
    End If
    
    
    
    
    
    If Me.CheckINActivos.Value = 1 Then
        ssql = IIf(Len(ssql) > 0, ssql & " AND ", " where  ")
        ssql = ssql & " Productos.Activo = 0 "
    End If
    
    
    
    If Me.CheckSINProveedor.Value = 1 Then
        ssql = IIf(Len(ssql) > 0, ssql & " AND ", " where  ")
        ssql = ssql & " Productos.Proveedor =  0  "
    End If
    
    
    
    
    If CheckSStock.Value = 1 Then
        ssql = IIf(Len(ssql) > 0, ssql & " AND ", " where  ")
        ssql = ssql & " Productos.SinStock = 1   "
    End If

    
    
    
    
    
    
    
    
    
    AdoControlBus.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0; " & _
                                     Connect

    
    
    
    
    
    
    
    
    
    
    'Me.AdoControlBus.RecordSource = " SELECT Productos.ID as ID , Productos.Codigoart as Codigo  , Productos.Descripcion as Detalle ,  Tipodeproductos.Descripcion as Tipo ,    Productos.ELIMINADO  " & _
                                    " FROM Productos INNER JOIN Tipodeproductos ON Productos.tipo = Tipodeproductos.Codigo " & _
                                    " Where   Eliminado = False  " &   IIf(Len(sSql) > 0, " AND " & sSql, "") & "  ORDER BY   Productos.Codigoart   "
    
    
    
    
    
    
    
    If CheckInRubro.Value = 0 Then
        AdoControlBus.RecordSource = " SELECT Productos.ID AS IDp, Productos.Codigoart AS Codigo, Productos.Descripcion AS Des, Tipodeproductos.Descripcion AS Rubro, subtiposdeproductos.Descripcion AS SubRubro, Proveedores.Id AS IDProvee, Proveedores.Codigo AS CodP, Proveedores.RazonSoc AS Provee  , Productos.Activo AS act  ,    Productos.CBarras AS CB    " & _
                                     " FROM ((Productos INNER JOIN Tipodeproductos ON Productos.Tipo = Tipodeproductos.Codigo) INNER JOIN subtiposdeproductos ON Productos.subtipo = subtiposdeproductos.Codigo) LEFT JOIN Proveedores ON Productos.Proveedor = Proveedores.Id  " & _
                                     IIf(Len(ssql) > 0, ssql, "") & "  ORDER BY " & IIf(Len(Trim$(Me.lblOrdenar.Caption)) > 0, Me.lblOrdenar.Caption, " Productos.Codigoart ")
    
    Else
        
        ssql = ""
    
        If Len(Trim$(Me.txtBusCodigo.Text)) > 0 Then
            ssql = "   WHERE Codigoart  LIKE '%" & Trim$(Me.txtBusCodigo.Text) & "%' "
        
        End If
        
        
        
        
        If Len(Trim$(Me.txtCBarrasBusq.Text)) > 0 Then
            ssql = IIf(Len(Trim$(ssql)) > 0, ssql & " AND ", " Where ") & " CBarras   = '" & Trim$(Me.txtCBarrasBusq.Text) & "'"
        
        End If

        
        
        
        
        
        
        
        
        
        
        
        AdoControlBus.RecordSource = " SELECT Productos.ID AS IDp, Productos.Codigoart AS Codigo, Productos.Descripcion AS Des   ,  Productos.Activo AS act   ,    Productos.CBarras AS CB    " & _
                                     " FROM  Productos  " & _
                                     IIf(Len(ssql) > 0, ssql, "") & "  ORDER BY " & IIf(Len(Trim$(Me.lblOrdenar.Caption)) > 0, Me.lblOrdenar.Caption, " Productos.Codigoart ")
    
    
    End If
    
    
    If CheckInRubro.Value = 0 Then
        AdoControlBus.Refresh
        Set DataGrid1.DataSource = AdoControlBus.Recordset
        DataGrid1.Columns(0).Width = 0 ' iD
        DataGrid1.Columns(1).Width = 1400 ' COD
        DataGrid1.Columns(2).Width = 3500  ' DES
        DataGrid1.Columns(3).Width = 1500   ' RUBRO
        DataGrid1.Columns(4).Width = 1500   ' SUB RUBRO
        DataGrid1.Columns(5).Width = 0   ' ID PROV
        DataGrid1.Columns(6).Width = 800   ' COD PROVEE
        DataGrid1.Columns(7).Width = 2000   ' NOMBRE PROVEED
        DataGrid1.Columns(8).Width = 0   ' ACTIVO ESTADO
    
        DataGrid1.Columns(9).Width = 1500   ' ACTIVO ESTADO
        
        
    
    Else
        AdoControlBus.Refresh
        Set DataGrid1.DataSource = AdoControlBus.Recordset
        DataGrid1.Columns(0).Width = 0 ' iD
        DataGrid1.Columns(1).Width = 1400 ' COD
        DataGrid1.Columns(2).Width = 3500  ' DES
        
        DataGrid1.Columns(3).Width = 0   ' RUBRO
        DataGrid1.Columns(4).Width = 1500   ' SUB RUBRO
        
        
        'DataGrid1.Columns(5).Width = 0   ' ID PROV
        'DataGrid1.Columns(6).Width = 800   ' COD PROVEE
        'DataGrid1.Columns(7).Width = 2000   ' NOMBRE PROVEED
        'DataGrid1.Columns(8).Width = 0   ' ACTIVO ESTADO
    End If
    
    
    
    Me.lblcandadreg.Caption = Me.AdoControlBus.Recordset.RecordCount
    
    
    MousePointer = vbNormal
    
    
    DataGrid1.Col = 1
    DataGrid1.TabIndex = 0

    



End Function






Private Function Nombredetipo(n As Long) As String
Dim ssql As String
Dim sRsA As New ADODB.Recordset
ssql = " SELECT Tipodeproductos.Codigo, Tipodeproductos.Descripcion From Tipodeproductos WHERE  Tipodeproductos.Codigo = " & n
'sRsA.Open ssql, sConn, adOpenDynamic, adLockOptimistic
sRsA.Open ssql, sConn, adOpenStatic, adLockOptimistic
If (sRsA.BOF And sRsA.EOF) = False Then
    Nombredetipo = sRsA.Fields("Descripcion").Value
End If
sRsA.Close

End Function










Private Function unidades()

Dim rs As New ADODB.Recordset
rs.Open " SELECT unidades.Descripcion From unidades ORDER BY unidades.Descripcion ", sConn, adLockOptimistic
rs.Requery
If (rs.BOF And rs.EOF) = False Then
    rs.MoveFirst
    cmbunidades.Clear
    Do While Not rs.EOF
        Me.cmbunidades.AddItem rs.Fields("Descripcion").Value
        rs.MoveNext
    Loop
End If
rs.Close

End Function




Private Sub txtbuscodigo_KeyPress(KeyAscii As Integer)

Dim f As String
f = UCase(Chr(KeyAscii))
KeyAscii = Asc(f)


If KeyAscii = 13 Then
    KeyAscii = 0
    'Me.txtobservaciones2.SetFocus
    
    'btnBuscar.SetFocus
    
    Call Busquedadatos
    
    DataGrid1.SetFocus

    
    
    
    
    
    
    

End If




End Sub

Private Sub txtBusdescripcion_KeyPress(KeyAscii As Integer)

Dim f As String
f = UCase(Chr(KeyAscii))
KeyAscii = Asc(f)

If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    Call Busquedadatos
End If

End Sub

Private Sub txtCodigo_KeyPress(KeyAscii As Integer)

Dim f As String
f = UCase(Chr(KeyAscii))
KeyAscii = Asc(f)

End Sub

Private Sub txtcodrefdelproveedor_KeyPress(KeyAscii As Integer)


Dim f As String
f = UCase(Chr(KeyAscii))
KeyAscii = Asc(f)


End Sub

Private Sub txtdescripcion_KeyPress(KeyAscii As Integer)

Dim f As String

'f = UCase(Chr(KeyAscii))
'KeyAscii = Asc(f)



End Sub

Private Sub txtimpuesto_GotFocus()


txtimpuesto.SelStart = 0
txtimpuesto.SelLength = Len(txtimpuesto.Text)


End Sub

Private Sub txtpesodeproducto_GotFocus()

txtpesodeproducto.SelStart = 0
txtpesodeproducto.SelLength = Len(txtpesodeproducto.Text)



End Sub

Private Sub txtprecioAnterior_GotFocus()



With txtprecioAnterior
    .SelStart = 0
    .SelLength = Len(.Text)
End With



End Sub

Private Sub txtprecioAnterior_KeyPress(KeyAscii As Integer)

If InStr("0123456789.,-+" & Chr(8), Chr(KeyAscii)) = 0 Then KeyAscii = 0


End Sub

Private Sub txtprecioAnterior_LostFocus()

With txtprecioAnterior
    If Not IsNumeric(.Text) Then
        MsgBox "Error de dato"
        Exit Sub
    End If
End With

End Sub

Private Sub txtPreciobase_Change()
Call RecalcularPrecios
End Sub

Private Sub txtPreciobase_GotFocus()
    txtPreciobase.SelStart = 0
    txtPreciobase.SelLength = Len(txtPreciobase.Text)
End Sub

Private Sub txtptodepedido_GotFocus()
    txtptodepedido.SelStart = 0
    txtptodepedido.SelLength = Len(txtptodepedido.Text)
End Sub

Private Sub txtutilidad_Change()
    Call RecalcularPrecios
End Sub

Private Sub txtutilidad_GotFocus()

Me.txtUtilidad.SelStart = 0
Me.txtUtilidad.SelLength = Len(Me.txtUtilidad.Text)

End Sub





Private Sub RecalcularPrecios()
    Dim nRecargo As Double
    
    If IsNumeric(Me.txtUtilidad.Text) = False Then
        txtUtilidad.Text = 0
    End If
    
    If IsNumeric(Me.txtPreciobase.Text) = False Then
        txtPreciobase.Text = 0
    End If
    
    nRecargo = 1 + (CDbl(txtUtilidad.Text) / 100)
    LblprecioVTA.Caption = (CDbl(Me.txtPreciobase.Text) * nRecargo)
End Sub





Private Function altaduplicadoSN(SS As String) As Boolean
Dim ssql As String
Dim sRsA As New ADODB.Recordset

'sSql = " SELECT Tipodeproductos.Codigo, Tipodeproductos.Descripcion From Tipodeproductos WHERE  Tipodeproductos.Codigo = " & n
'sSql = " SELECT Productos.Codigoart From Productos WHERE   Productos.Codigoart= '" & SS & "' "
'sRsA.Open ssql, sConn, adOpenDynamic, adLockOptimistic


ssql = " SELECT Productos.Codigoart From Productos WHERE   Productos.Codigoart= '" & SS & "'"

sRsA.Open ssql, sConn, adOpenStatic, adLockOptimistic

If (sRsA.BOF And sRsA.EOF) = False Then
    altaduplicadoSN = True
Else
    altaduplicadoSN = False
End If

sRsA.Close

End Function





Public Function proveedordelprod(n As Long)

Dim ssql As String
Dim sRsA As New ADODB.Recordset


'sSql = " SELECT Tipodeproductos.Codigo, Tipodeproductos.Descripcion From Tipodeproductos WHERE  Tipodeproductos.Codigo = " & n
'sRsA.Open ssql, sConn, adOpenDynamic, adLockOptimistic


ssql = "  SELECT  * From Proveedores  WHERE  Proveedores.Id = " & n

sRsA.Open ssql, sConn, adOpenStatic, adLockOptimistic

If (sRsA.BOF And sRsA.EOF) = False Then
    Me.lblidproveedor.Caption = sRsA.Fields!Id
    Me.lblcodigoproveedor.Caption = sRsA.Fields!Codigo
    Me.lbldesproveedor.Caption = sRsA.Fields!RazonSoc




Else
    
    
    Me.lblidproveedor.Caption = 0
    Me.lblcodigoproveedor.Caption = ""
    Me.lbldesproveedor.Caption = ""



End If
sRsA.Close




End Function









Private Sub Registroxcancel()


'Actualiza los controles de muestra de registyro
With sRs
    'Id
    'Codigoart
    'Descripcion
    'Codbarras
    'Cantxpack
    'tipo
    'PrecioBase
    'Utilidad
    'PrecioVta
    'UnidadVta
    'PuntodePedido
    'Minimo
    'Activo
    'ELIMINADO
    'Obs
    Id = .Fields("Id").Value
    
    txtCodigo.Text = .Fields("Codigoart").Value
    txtDescripcion.Text = .Fields("Descripcion").Value
    
    
    txtcodigoBarra.Text = .Fields!CBarras
    
    
    
    
    Lbltipodeproducto.Caption = Nombredetipo(.Fields("tipo").Value)
    Lblcodtipo.Caption = .Fields("tipo").Value
    
    'cmbunidades.Text = .Fields("UnidadVta").Value
    
    txtptodepedido.Text = NullVacio(.Fields("PuntodePedido").Value)
    txtobservaciones.Text = NullVacio(.Fields("Obs").Value)
    txtPreciobase.Text = NullVacio(Format(.Fields("PrecioBase").Value, fmtNro))
    txtUtilidad.Text = NullVacio(Format(.Fields("Utilidad").Value, fmtNro))
    LblprecioVTA.Caption = NullVacio(Format(.Fields("PrecioVta").Value, fmtNro))
    txtpesodeproducto.Text = NullVacio(.Fields("Peso").Value)
    txtimpuesto.Text = NullVacio(Format(.Fields("ImpVTA").Value, fmtNro))
    coeifdemedida.Text = NullVacio(.Fields("CoefiUDM").Value)
    Me.txtcodrefdelproveedor.Text = NullVacio(.Fields!Claverefdelprov)
    
    Call proveedordelprod(.Fields!Proveedor)
    Dim Stream As ADODB.Stream
    ' Nuevo objeto Stream para poder leer el campo de imagen
    Set Stream = New ADODB.Stream
    ' Especifica el tipo de datos ( binario )
    Stream.Type = adTypeBinary
    Stream.Open
    ' verifica con la función IsNull que el campo no tenga _
    un valor Nulo ya que si no da error, en ese caso sale de la función
    
    If IsNull(.Fields("imagen").Value) Then
        'GoTo error_Function
    Else
        ' Graba los datos en el objeto stream
        Stream.Write .Fields("Imagen").Value
        ' este método graba un  archivo temporal  en disco _
        ( en el app.path que luego se elimina )
        'Stream.SaveToFile App.Path & "\temp.jpg", adSaveCreateOverWrite
        Stream.SaveToFile "C:\temp.jpg", adSaveCreateOverWrite
        'Set ImgVISTA.Picture = LoadPicture(App.Path & "\temp.jpg")
        Set ImgVISTA.Picture = LoadPicture("C:\temp.jpg")
        ' Elimina el archivo temporal
        'C:\
        'Kill App.Path & "\temp.jpg"
        Kill "C:\temp.jpg"
    End If
    
    If Stream.State = adStateOpen Then
        Stream.Close
    End If
    
    If Not Stream Is Nothing Then
        Set Stream = Nothing
    End If
    
    If .Fields("Activo").Value = True Then
        Me.ChkprovActivoSN.Value = 1
    Else
        Me.ChkprovActivoSN.Value = 0
    End If

    
    If .Fields!SinStock = True Then
        ChkSinStock.Value = 1
    Else
        ChkSinStock.Value = 0
    End If
    
    


End With

End Sub








Private Function pesoxprodver(n As Long)

Dim ssql As String
Dim sRsA As New ADODB.Recordset


'sSql = " SELECT Tipodeproductos.Codigo, Tipodeproductos.Descripcion From Tipodeproductos WHERE  Tipodeproductos.Codigo = " & n
'sRsA.Open ssql, sConn, adOpenDynamic, adLockOptimistic


'sSql = "  SELECT  * From Proveedores  WHERE  Proveedores.Id = " & n



ssql = " SELECT PesoKG.Id, PesoKG.PESOENGRAMOS From PesoKG WHERE  PesoKG.Id  = " & n

sRsA.Open ssql, sConn, adOpenStatic, adLockOptimistic

If (sRsA.BOF And sRsA.EOF) = False Then
    Me.txtidpeso.Text = sRsA.Fields!Id
    Me.txtpesodeproducto.Text = sRsA.Fields!PESOENGRAMOS


End If
sRsA.Close




End Function














Private Function NombredelSUB_tipo(n As Long) As String

Dim ssql As String
Dim sRsA As New ADODB.Recordset
ssql = " SELECT subtiposdeproductos.Codigo, subtiposdeproductos.Descripcion From subtiposdeproductos WHERE  subtiposdeproductos.Codigo = " & n



'sRsA.Open ssql, sConn, adOpenDynamic, adLockOptimistic
sRsA.Open ssql, sConn, adOpenStatic, adLockOptimistic
If (sRsA.BOF And sRsA.EOF) = False Then
    NombredelSUB_tipo = sRsA.Fields("Descripcion").Value
End If
sRsA.Close

End Function







Private Function cargomemo(n As Long)

'Dim sSql As String
'Dim sRsA As New ADODB.Recordset


'sSql = " SELECT Productos.ID, Productos.Codigoart, Productos.Notapresu From Productos WHERE  Productos.ID = " & n

'sRsA.Open sSql, sConn, adOpenStatic, adLockOptimistic

'If (sRsA.BOF And sRsA.EOF) = False Then
    
    
'    With frmABMFICHADEPRODUCTOSMEMO
        
'        .lbldestino.Caption = "AMBProd"
'        .RichTextBox.text = ""
'        .RichTextBox.text = IIf(IsNull(sRsA.Fields!Notapresu), "", sRsA.Fields!Notapresu)
'        .Show vbModal
'    End With

'End If

'sRsA.Close




End Function










'Private Sub GetLinesText(ByRef Lines() As String, ByRef RTB As RichTextBox)
  
'  Dim cnt As Long, p1 As Long, p2 As Long
'  p1 = 1
'  Do
'    p2 = InStr(p1 + 1, RTB.text, vbCrLf)
'    p1 = IIf(p1 = 1, 1, p1 + 2)
'    ReDim Preserve Lines(cnt)
'    Lines(cnt) = Mid(RTB.text, p1, IIf(p2 = 0, Len(RTB.text) + 1, p2) - p1)
'    cnt = cnt + 1
'    If p2 = 0 Then Exit Do
'    p1 = p2
'  Loop

'End Sub

















Private Function cargotipos()





Dim sql As String

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset


sql = " SELECT Codigo, Descripcion From Tipodeproductos ORDER BY  Descripcion "

rs.Open sql, sConn, adLockOptimistic
If (rs.BOF And rs.EOF) = False Then
    rs.MoveFirst
    CmbBUSTIPOS.Clear
    Me.CmbBUSTIPOS.AddItem "Todos"
    Do While Not rs.EOF
        CmbBUSTIPOS.AddItem rs.Fields("Descripcion").Value
        CmbBUSTIPOS.ItemData(CmbBUSTIPOS.ListCount - 1) = rs.Fields!Codigo
        rs.MoveNext
    Loop
    
    
    Me.CmbBUSTIPOS.Text = "Todos"

End If
rs.Close





End Function




















Private Function SubTiposscargo(idtipo As Long)


Dim sql As String

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset


sql = " SELECT SubtipoXtipo.Idtipo, subtiposdeproductos.Codigo, subtiposdeproductos.Descripcion " & _
      " FROM SubtipoXtipo INNER JOIN subtiposdeproductos ON SubtipoXtipo.Idsubtipo = subtiposdeproductos.Codigo " & _
      " Where (((SubtipoXtipo.idtipo) = " & idtipo & ")) " & _
      " ORDER BY subtiposdeproductos.Descripcion "


rs.Open sql, sConn, adLockOptimistic
If (rs.BOF And rs.EOF) = False Then
    rs.MoveFirst
    
    
    With cmbSubTipo
        .Clear
        
        .AddItem "Todos"
        Do While Not rs.EOF
            .AddItem rs.Fields("Descripcion").Value
            .ItemData(.ListCount - 1) = rs.Fields!Codigo
            rs.MoveNext
        Loop
    
    
    End With
    
    
End If
rs.Close





End Function





Public Function ProveeBUS(n As Long)

Dim ssql As String
Dim rs As New ADODB.Recordset




ssql = "  SELECT  * From Proveedores  WHERE  Proveedores.Id = " & n

rs.Open ssql, sConn, adOpenStatic, adLockOptimistic

If (rs.BOF And rs.EOF) = False Then
    
    lblIDProveeBUSSQ.Caption = rs.Fields!Id
    lblcodproveedbusqq.Caption = rs.Fields!Codigo
    lblbusproveedor.Caption = rs.Fields!RazonSoc

End If

rs.Close




End Function




