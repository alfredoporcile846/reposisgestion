VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmABMFICHADEPRODUCTOS 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Actualización de Productos"
   ClientHeight    =   6330
   ClientLeft      =   4830
   ClientTop       =   2385
   ClientWidth     =   10665
   Icon            =   "frmABMFICHADEPRODUCTOS.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6330
   ScaleWidth      =   10665
   Begin TabDlg.SSTab SSTab1 
      Height          =   6135
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   10485
      _ExtentX        =   18494
      _ExtentY        =   10821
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
      Tab(1).Control(1)=   "AdoControlBus"
      Tab(1).Control(2)=   "DataGrid1"
      Tab(1).Control(3)=   "Frame2"
      Tab(1).ControlCount=   4
      Begin VB.Frame Framecomandos 
         Height          =   495
         Left            =   240
         TabIndex        =   38
         Top             =   360
         Width           =   1935
         Begin VB.CommandButton MOVERS 
            Height          =   315
            Index           =   2
            Left            =   1020
            Picture         =   "frmABMFICHADEPRODUCTOS.frx":047A
            Style           =   1  'Graphical
            TabIndex        =   42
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
            TabIndex        =   41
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
            TabIndex        =   40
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
            TabIndex        =   39
            ToolTipText     =   "Anterior registro"
            Top             =   130
            Width           =   435
         End
      End
      Begin VB.Frame Frame2 
         Height          =   975
         Left            =   -74880
         TabIndex        =   20
         Top             =   360
         Width           =   9975
         Begin VB.TextBox txtbuscodigo 
            Height          =   285
            Left            =   120
            TabIndex        =   25
            Top             =   480
            Width           =   1215
         End
         Begin VB.TextBox txtBusdescripcion 
            Height          =   285
            Left            =   1440
            TabIndex        =   24
            Top             =   480
            Width           =   4935
         End
         Begin VB.CommandButton btnBuscar 
            Caption         =   "Buscar"
            Height          =   585
            Left            =   9000
            Picture         =   "frmABMFICHADEPRODUCTOS.frx":09A2
            Style           =   1  'Graphical
            TabIndex        =   22
            Top             =   240
            Width           =   780
         End
         Begin VB.CommandButton Command1 
            Height          =   585
            Left            =   8040
            Picture         =   "frmABMFICHADEPRODUCTOS.frx":0F2C
            Style           =   1  'Graphical
            TabIndex        =   21
            Top             =   240
            Width           =   780
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Codigo:"
            Height          =   195
            Left            =   120
            TabIndex        =   27
            Top             =   240
            Width           =   540
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            Caption         =   "Descripcion:"
            Height          =   195
            Left            =   1440
            TabIndex        =   26
            Top             =   240
            Width           =   885
         End
      End
      Begin VB.Frame Frame1 
         Height          =   5055
         Left            =   9240
         TabIndex        =   13
         Top             =   840
         Width           =   1095
         Begin VB.CommandButton btnAlta 
            Caption         =   "Alta"
            Height          =   600
            Left            =   120
            Picture         =   "frmABMFICHADEPRODUCTOS.frx":217A
            Style           =   1  'Graphical
            TabIndex        =   18
            Top             =   240
            Width           =   870
         End
         Begin VB.CommandButton btnBaja 
            Caption         =   "Eliminar"
            Height          =   600
            Left            =   120
            Picture         =   "frmABMFICHADEPRODUCTOS.frx":2704
            Style           =   1  'Graphical
            TabIndex        =   17
            Top             =   1440
            Width           =   870
         End
         Begin VB.CommandButton btnModificacion 
            Caption         =   "Modificar"
            Height          =   600
            Left            =   120
            Picture         =   "frmABMFICHADEPRODUCTOS.frx":284E
            Style           =   1  'Graphical
            TabIndex        =   16
            Top             =   840
            Width           =   870
         End
         Begin VB.CommandButton btnGuardar 
            Caption         =   "Guardar"
            Height          =   600
            Left            =   120
            Picture         =   "frmABMFICHADEPRODUCTOS.frx":2998
            Style           =   1  'Graphical
            TabIndex        =   15
            Top             =   2040
            Width           =   870
         End
         Begin VB.CommandButton btnCancelar 
            Cancel          =   -1  'True
            Caption         =   "Cerrar"
            Height          =   600
            Left            =   120
            Picture         =   "frmABMFICHADEPRODUCTOS.frx":2AE2
            Style           =   1  'Graphical
            TabIndex        =   14
            Top             =   2640
            Width           =   870
         End
         Begin VB.Label lblFlato 
            BackStyle       =   0  'Transparent
            Height          =   255
            Left            =   7200
            TabIndex        =   19
            Top             =   480
            Width           =   975
         End
      End
      Begin VB.Frame Frame3 
         Height          =   5055
         Left            =   240
         TabIndex        =   1
         Top             =   840
         Width           =   8895
         Begin VB.TextBox txtcodrefdelproveedor 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0E0FF&
            DataField       =   "Nombres"
            Height          =   315
            Left            =   6840
            TabIndex        =   59
            Top             =   240
            Width           =   1695
         End
         Begin VB.TextBox txtimpuesto 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0E0FF&
            DataField       =   "Nombres"
            Height          =   315
            Left            =   5280
            TabIndex        =   57
            Top             =   2040
            Width           =   1215
         End
         Begin VB.TextBox txtpesodeproducto 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0E0FF&
            DataField       =   "Nombres"
            Height          =   315
            Left            =   2280
            TabIndex        =   54
            Top             =   2040
            Width           =   1335
         End
         Begin VB.TextBox coeifdemedida 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0E0FF&
            DataField       =   "Nombres"
            Height          =   315
            Left            =   7200
            TabIndex        =   52
            Top             =   1320
            Width           =   1335
         End
         Begin VB.CommandButton Command2 
            Height          =   315
            Left            =   6840
            Picture         =   "frmABMFICHADEPRODUCTOS.frx":2C2C
            Style           =   1  'Graphical
            TabIndex        =   50
            Top             =   600
            Width           =   375
         End
         Begin VB.CommandButton Command4 
            Caption         =   "..."
            Height          =   315
            Left            =   6480
            TabIndex        =   49
            Top             =   1680
            Width           =   375
         End
         Begin VB.CommandButton btnquitarnombre 
            Height          =   315
            Left            =   6840
            Picture         =   "frmABMFICHADEPRODUCTOS.frx":31B6
            Style           =   1  'Graphical
            TabIndex        =   48
            Top             =   1680
            Width           =   375
         End
         Begin VB.CommandButton btnaddTPRODUCTO 
            Caption         =   "..."
            Height          =   315
            Left            =   6480
            TabIndex        =   29
            Top             =   600
            Width           =   375
         End
         Begin VB.ComboBox cmbunidades 
            BackColor       =   &H00C0E0FF&
            Height          =   315
            Left            =   2280
            Style           =   2  'Dropdown List
            TabIndex        =   7
            Top             =   1320
            Width           =   1215
         End
         Begin VB.TextBox txtdescripcion 
            BackColor       =   &H00C0E0FF&
            DataField       =   "Apellido"
            Height          =   315
            Left            =   2280
            TabIndex        =   6
            Top             =   960
            Width           =   6255
         End
         Begin VB.TextBox txtcodigo 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0E0FF&
            DataField       =   "Nombres"
            Height          =   315
            Left            =   2280
            Locked          =   -1  'True
            TabIndex        =   5
            Top             =   240
            Width           =   1695
         End
         Begin VB.TextBox txtptodepedido 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0E0FF&
            DataField       =   "Apellido"
            Height          =   315
            Left            =   6120
            TabIndex        =   4
            Text            =   "0"
            Top             =   5400
            Width           =   1455
         End
         Begin VB.TextBox txtobservaciones 
            BackColor       =   &H00C0E0FF&
            DataField       =   "Apellido"
            Height          =   795
            Left            =   2280
            TabIndex        =   3
            Top             =   2400
            Width           =   6255
         End
         Begin VB.CheckBox ChkprovActivoSN 
            Caption         =   "Activo"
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
            Left            =   7560
            TabIndex        =   2
            Top             =   600
            Width           =   1095
         End
         Begin VB.PictureBox Picture1 
            BackColor       =   &H00C0FFFF&
            Height          =   1695
            Left            =   3840
            ScaleHeight     =   1635
            ScaleWidth      =   4635
            TabIndex        =   32
            Top             =   3240
            Width           =   4695
            Begin VB.TextBox txtPreciobase 
               Alignment       =   1  'Right Justify
               DataField       =   "Apellido"
               Height          =   315
               Left            =   2160
               TabIndex        =   36
               Text            =   "0"
               Top             =   240
               Width           =   2295
            End
            Begin VB.TextBox txtUtilidad 
               Alignment       =   1  'Right Justify
               DataField       =   "Apellido"
               Height          =   315
               Left            =   2160
               TabIndex        =   34
               Text            =   "0"
               Top             =   600
               Width           =   2295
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
               Left            =   2160
               TabIndex        =   43
               Top             =   1080
               Width           =   2295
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
               Left            =   600
               TabIndex        =   37
               Top             =   240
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
               Left            =   1080
               TabIndex        =   35
               Top             =   600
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
               Left            =   720
               TabIndex        =   33
               Top             =   1200
               Width           =   1215
            End
         End
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Cod. Ref. del Prov."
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
            Left            =   4680
            TabIndex        =   60
            Top             =   240
            Width           =   1965
         End
         Begin VB.Label lblcodigoproveedor 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0E0FF&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   2280
            TabIndex        =   58
            Top             =   1680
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
            Left            =   4080
            TabIndex        =   56
            Top             =   2040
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
            Left            =   3720
            TabIndex        =   55
            Top             =   2040
            Width           =   345
         End
         Begin VB.Label Label15 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Peso del producto:"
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
            Left            =   120
            TabIndex        =   53
            Top             =   2040
            Width           =   1995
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
            Left            =   4440
            TabIndex        =   51
            Top             =   1320
            Width           =   2640
            WordWrap        =   -1  'True
         End
         Begin VB.Label lbldesproveedor 
            BackColor       =   &H00C0E0FF&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   3000
            TabIndex        =   47
            Top             =   1680
            Width           =   3495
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
            Left            =   120
            TabIndex        =   46
            Top             =   1680
            Width           =   1995
         End
         Begin VB.Label lblidproveedor 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0E0FF&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   7320
            TabIndex        =   45
            Top             =   1680
            Visible         =   0   'False
            Width           =   375
         End
         Begin VB.Label Lblcodtipo 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0E0FF&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   2280
            TabIndex        =   44
            Top             =   600
            Width           =   735
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Tipo de Producto:"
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
            Left            =   120
            TabIndex        =   31
            Top             =   600
            Width           =   2000
         End
         Begin VB.Label Lbltipodeproducto 
            BackColor       =   &H00C0E0FF&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   3000
            TabIndex        =   30
            Top             =   600
            Width           =   3495
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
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
            Height          =   240
            Left            =   120
            TabIndex        =   12
            Top             =   960
            Width           =   2000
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
            Left            =   120
            TabIndex        =   11
            Top             =   285
            Width           =   2000
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Pto. Pedido:"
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
            Left            =   4590
            TabIndex        =   10
            Top             =   5400
            Width           =   1290
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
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
            Left            =   120
            TabIndex        =   9
            Top             =   1320
            Width           =   2000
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
            Left            =   1485
            TabIndex        =   8
            Top             =   2520
            Width           =   555
         End
      End
      Begin MSDataGridLib.DataGrid DataGrid1 
         Height          =   4215
         Left            =   -74880
         TabIndex        =   23
         Top             =   1440
         Width           =   9975
         _ExtentX        =   17595
         _ExtentY        =   7435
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
         Left            =   -66120
         Top             =   5760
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
      Begin VB.Label Lblidbus 
         Caption         =   "Label9"
         DataField       =   "ID"
         DataSource      =   "AdoControlBus"
         Height          =   255
         Left            =   -74880
         TabIndex        =   28
         Top             =   5760
         Width           =   6255
      End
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

Dim ID As Long
Dim modif As Boolean

'Const fmtNro = "######0.00"

Const fmtNro = "####,##0.00"





Private Sub btnaddTPRODUCTO_Click()


frmAMBTIPODEPRODUCTO.Show vbModal




End Sub

Private Sub btnAlta_Click()

modif = False
Call ResetData

txtptodepedido.Text = Format(0, fmtNro)
txtPreciobase.Text = Format(0, fmtNro)
Me.txtUtilidad.Text = Format(0, fmtNro)
Me.LblprecioVTA.Caption = Format(0, fmtNro)
coeifdemedida.Text = Format(0, fmtNro)
txtpesodeproducto.Text = Format(0, fmtNro)
txtimpuesto.Text = Format(0, fmtNro)






EnableEdit True
Me.cmbunidades.Text = "u."

'Me.Lblcodtipo.Caption = ""
'Me.Lbltipodeproducto.Caption = ""

Me.txtCodigo.Text = UltimoCodigo




End Sub

Private Sub btnBaja_Click()


Dim sSql As String


'sSql = "UPDATE Laboratorios SET " & _
               " Nombre = '" & txtNombre.Text & "' ," & _
               " Registro = '" & Me.txtRegistro.Text & "' ," & _
               " Deleted = 0, " & _
               " IdLastUser = '" & GL_UserID & "'" & _
               " WHERE id = " & nId
    
    



If MsgBox("¿Confirma Eliminar?", vbYesNo + vbInformation, "Atencion") = vbYes Then

    'sSql = " UPDATE Productos SET Productos.Eliminado = True " & _
           " WHERE   Productos.Id  = " & id
    sSql = " DELETE * From Productos WHERE  Productos.ID = " & ID
    sConn.Execute sSql

    sRs.Close
    allsql = " SELECT * From Productos where Eliminado = false  ORDER BY  Codigoart "
    sRs.Open allsql, sConn, adOpenDynamic, adLockOptimistic
    Call ResetData
    EnableEdit False
    If (sRs.BOF And sRs.EOF) = False Then
        Call MostrarRegistro
    End If

End If




End Sub

Private Sub btnBuscar_Click()
    Call Busquedadatos
End Sub



Private Sub btncancelar_Click()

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
        sMsg = sMsg & Chr(13) & "- Tipo de producto "
    End If
    
    If Not Len(Trim$(txtDescripcion.Text)) > 0 Then
        sMsg = sMsg & Chr(13) & "- Descripcion "
    End If
    
    If Not Len(Trim$(cmbunidades.Text)) > 0 Then
        sMsg = sMsg & Chr(13) & "- Unidad "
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
        allsql = " SELECT * From Productos where  Eliminado = false  ORDER BY  Codigoart "
        sRs.Open allsql, sConn, adOpenDynamic, adLockOptimistic
    
    Else
        MsgBox "Producto Ingresado correctamente ", vbInformation
    End If





End Sub

Private Sub btnModificacion_Click()
    modif = True
    EnableEdit True

End Sub

Private Sub cmbIVA_KeyPress(KeyAscii As Integer)

KeyAscii = 0

End Sub

Private Sub btnquitarnombre_Click()
    lblcodigoproveedor.Caption = ""
    lbldesproveedor.Caption = ""
    lblidproveedor.Caption = 0
End Sub

Private Sub coeifdemedida_GotFocus()


    coeifdemedida.SelStart = 0
    coeifdemedida.SelLength = Len(coeifdemedida.Text)


End Sub

Private Sub Command1_Click()
    txtbuscodigo.Text = ""
    txtBusdescripcion.Text = ""
    Call Busquedadatos
End Sub

Private Sub Command4_Click()

OPIMPRIMIR = ""
OPIMPRIMIR = "ADDPROVXPROD"
frmBUSPROVEEDORES.Show vbModal
OPIMPRIMIR = ""



End Sub

Private Sub DataGrid1_DblClick()
    sRs.Close
    sRs.Open " SELECT * FROM Productos  where Id =  " & Int(Lblidbus.Caption), sConn, adOpenDynamic, adLockOptimistic
    Call limpiarcontrolesauto(Me)
    Call MostrarRegistro
    Me.SSTab1.Tab = 0
    sRs.Close
    sRs.Open " SELECT * From Productos where  Eliminado = false  ORDER BY Codigoart ", sConn, adOpenDynamic, adLockOptimistic
End Sub

Private Sub DataGrid1_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        sRs.Close
        sRs.Open " SELECT * FROM Productos  where Id = " & Int(Lblidbus.Caption), sConn, adOpenDynamic, adLockOptimistic
        Call limpiarcontrolesauto(Me)
        Call MostrarRegistro
        Me.SSTab1.Tab = 0
        sRs.Close
        sRs.Open " SELECT * From Productos where  Eliminado = false  ORDER BY Codigoart ", sConn, adOpenDynamic, adLockOptimistic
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
    
    'allsql = " SELECT * From Productos where Eliminado = false  ORDER BY  Descripcion "
    
    
    allsql = " SELECT * From Productos where Eliminado = false  ORDER BY  Codigoart "
    
    sRs.Open allsql, sConn, adOpenDynamic, adLockOptimistic
    
    Call ResetData
    EnableEdit False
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
    btnguardar.Enabled = lEdit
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
    
    Me.Lblcodtipo.Caption = 0
    Me.Lbltipodeproducto.Caption = ""
    
    
    
    lblcodigoproveedor.Caption = ""
    lbldesproveedor.Caption = ""
    lblidproveedor.Caption = 0
    
    
    
    
    
    
    
    Call limpiarcontrolesauto(Me)
    Call unidades
    
    



End Sub

Private Sub DeleteData()
    'Borra el registro
End Sub

Private Sub MostrarRegistro()
    'Actualiza los controles de muestra de registyro
    With sRs
        If Not .EOF And Not .BOF Then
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
            
            ID = .Fields("Id").Value
            
            txtCodigo.Text = .Fields("Codigoart").Value
            txtDescripcion.Text = .Fields("Descripcion").Value
            Lbltipodeproducto.Caption = Nombredetipo(.Fields("tipo").Value)
            Lblcodtipo.Caption = .Fields("tipo").Value
            cmbunidades.Text = .Fields("UnidadVta").Value
            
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
            
            
            
            
            If .Fields("Activo").Value = True Then
                Me.ChkprovActivoSN.Value = 1
            Else
                Me.ChkprovActivoSN.Value = 0
            End If
        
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
        sRs.Open "  SELECT  *  From Productos WHERE ID  = " & ID, sConn, adOpenDynamic, adLockOptimistic
        If (sRs.BOF And sRs.EOF) = False Then
            okrs = True
        End If
    
    End If
    
    If modif = True And okrs = False Then
        Exit Sub
    End If
    
    sRs.Fields("Codigoart").Value = txtCodigo.Text
    sRs.Fields("Descripcion").Value = txtDescripcion.Text
    sRs.Fields("tipo").Value = Lblcodtipo.Caption
    sRs.Fields("UnidadVta").Value = cmbunidades.Text
    sRs.Fields("PuntodePedido").Value = IIf(IsNumeric(txtptodepedido.Text) = True, CDbl(txtptodepedido.Text), 0)
    
    'If Not Len(Trim$(Me.txtobservaciones.Text)) = 0 Then
        sRs.Fields("Obs").Value = Me.txtobservaciones.Text
    'End If
    
    
    sRs.Fields("PrecioBase").Value = IIf(IsNumeric(txtPreciobase.Text) = True, CDbl(txtPreciobase.Text), 0)
    sRs.Fields("Utilidad").Value = IIf(IsNumeric(txtUtilidad.Text) = True, CDbl(txtUtilidad.Text), 0)
    sRs.Fields("PrecioVta").Value = IIf(IsNumeric(LblprecioVTA.Caption) = True, CDbl(LblprecioVTA.Caption), 0)
    
    
    'coeifdemedida
    'txtpesodeproducto
    'txtimpuesto
    
    
    sRs.Fields!CoefiUDM = IIf(IsNumeric(coeifdemedida.Text) = True, CDbl(coeifdemedida.Text), 0)
    sRs.Fields!ImpVTA = IIf(IsNumeric(txtimpuesto.Text) = True, CDbl(txtimpuesto.Text), 0)
    sRs.Fields!Peso = IIf(IsNumeric(txtpesodeproducto.Text) = True, CDbl(txtpesodeproducto.Text), 0)

    sRs.Fields!Proveedor = IIf(IsNumeric(Me.lblidproveedor.Caption) = True, Me.lblidproveedor.Caption, 0)
    
    sRs.Fields!Claverefdelprov = Me.txtcodrefdelproveedor.Text
        
        

    
    
    
    
    
    
    
    
    
    
    
    
    
    
    
    
    
    If Me.ChkprovActivoSN.Value = 1 Then
        sRs.Fields("Activo").Value = True
    Else
        sRs.Fields("Activo").Value = False
    End If
    
    sRs.Fields("Eliminado").Value = False
    
    sRs.Update
    
    
    
    'Exit Sub
    
'UnError:
  '  MsgBox Err.Description, vbOKOnly + vbExclamation, "Error"
  '  ADOCancel sRs
End Sub



Private Function UltimoCodigo() As Long
Dim sSql As String
Dim sRsA As New ADODB.Recordset

'sSql = "SELECT Codigo From Proveedores ORDER BY Codigo "
'sRsA.Open ssql, sConn, adOpenDynamic, adLockOptimistic

sSql = " SELECT Productos.Codigoart From Productos ORDER BY Productos.Codigoart "


sRsA.Open sSql, sConn, adOpenStatic, adLockOptimistic
If (sRsA.BOF And sRsA.EOF) = False Then
    sRsA.MoveLast
    UltimoCodigo = CLng(sRsA.Fields("Codigoart").Value) + 1
End If
sRsA.Close

End Function




Private Sub SSTab1_Click(PreviousTab As Integer)
If SSTab1.Tab = 1 Then
    If Me.btnguardar.Enabled = False Then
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




    Dim sSql As String
    
    MousePointer = vbHourglass
    
    sSql = ""
    
    If Len(Trim$(Me.txtbuscodigo.Text)) > 0 Then
        sSql = " trim(Ucase(Codigoart)) LIKE '%" & UCase(Me.txtbuscodigo.Text) & "%'"
    End If
    
    
    If Len(Trim$(Me.txtBusdescripcion.Text)) > 0 Then
        sSql = IIf(Len(sSql) > 0, sSql & " AND ", "")
        sSql = sSql & " TRIM(UCASE(Productos.Descripcion)) LIKE   '%" & UCase(Trim(Me.txtBusdescripcion.Text)) & "%'"
    End If
    
    
    
    AdoControlBus.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0; " & _
                                     Connect

    
    
    
    
    
    
    
    
    
    
    Me.AdoControlBus.RecordSource = " SELECT Productos.ID as ID , Productos.Codigoart as Codigo  , Productos.Descripcion as Detalle ,  Tipodeproductos.Descripcion as Tipo ,    Productos.ELIMINADO  " & _
                                    " FROM Productos INNER JOIN Tipodeproductos ON Productos.tipo = Tipodeproductos.Codigo " & _
                                    " Where   Eliminado = False  " & IIf(Len(sSql) > 0, " AND " & sSql, "") & "  ORDER BY   Productos.Codigoart   "
    
    
    
    AdoControlBus.Refresh
    Set DataGrid1.DataSource = AdoControlBus.Recordset
    DataGrid1.Columns(0).Width = 0 ' iD
    DataGrid1.Columns(1).Width = 1500 ' tipo
    DataGrid1.Columns(2).Width = 4500  ' codigo
    DataGrid1.Columns(3).Width = 3100   ' Detalle
    DataGrid1.Columns(4).Width = 0   ' localidad
    
    'DataGrid1.Columns(5).Width = 0   ' Eliminado
    'DataGrid1.Columns(6).Width = 1600   'provincia
    'DataGrid1.Columns(7).Width = 1200   'combustible
    
    
    
    
    MousePointer = vbNormal
    
    
    DataGrid1.Col = 1
    DataGrid1.TabIndex = 0

    



End Function






Private Function Nombredetipo(n As Long) As String
Dim sSql As String
Dim sRsA As New ADODB.Recordset
sSql = " SELECT Tipodeproductos.Codigo, Tipodeproductos.Descripcion From Tipodeproductos WHERE  Tipodeproductos.Codigo = " & n
'sRsA.Open ssql, sConn, adOpenDynamic, adLockOptimistic
sRsA.Open sSql, sConn, adOpenStatic, adLockOptimistic
If (sRsA.BOF And sRsA.EOF) = False Then
    Nombredetipo = sRsA.Fields("Descripcion").Value
End If
sRsA.Close

End Function








Private Function unidades()

Dim Rs As New ADODB.Recordset
Rs.Open " SELECT unidades.Descripcion From unidades ORDER BY unidades.Descripcion ", sConn, adLockOptimistic
Rs.Requery
If (Rs.BOF And Rs.EOF) = False Then
    Rs.MoveFirst
    cmbunidades.Clear
    Do While Not Rs.EOF
        Me.cmbunidades.AddItem Rs.Fields("Descripcion").Value
        Rs.MoveNext
    Loop
End If
Rs.Close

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


End Sub

Private Sub txtcodigo_KeyPress(KeyAscii As Integer)

Dim f As String
f = UCase(Chr(KeyAscii))
KeyAscii = Asc(f)

End Sub

Private Sub txtdescripcion_KeyPress(KeyAscii As Integer)
Dim f As String
f = UCase(Chr(KeyAscii))
KeyAscii = Asc(f)

End Sub

Private Sub txtimpuesto_GotFocus()


txtimpuesto.SelStart = 0
txtimpuesto.SelLength = Len(txtimpuesto.Text)


End Sub

Private Sub txtpesodeproducto_GotFocus()

txtpesodeproducto.SelStart = 0
txtpesodeproducto.SelLength = Len(txtpesodeproducto.Text)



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

Private Sub txtUtilidad_Change()
    Call RecalcularPrecios
End Sub

Private Sub txtUtilidad_GotFocus()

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





Private Function altaduplicadoSN(SS As Long) As Boolean
Dim sSql As String
Dim sRsA As New ADODB.Recordset

'sSql = " SELECT Tipodeproductos.Codigo, Tipodeproductos.Descripcion From Tipodeproductos WHERE  Tipodeproductos.Codigo = " & n
'sSql = " SELECT Productos.Codigoart From Productos WHERE   Productos.Codigoart= '" & SS & "' "
'sRsA.Open ssql, sConn, adOpenDynamic, adLockOptimistic


sSql = " SELECT Productos.Codigoart From Productos WHERE   Productos.Codigoart= " & SS

sRsA.Open sSql, sConn, adOpenStatic, adLockOptimistic

If (sRsA.BOF And sRsA.EOF) = False Then
    altaduplicadoSN = True
Else
    altaduplicadoSN = False
End If

sRsA.Close

End Function





Public Function proveedordelprod(n As Long)

Dim sSql As String
Dim sRsA As New ADODB.Recordset


'sSql = " SELECT Tipodeproductos.Codigo, Tipodeproductos.Descripcion From Tipodeproductos WHERE  Tipodeproductos.Codigo = " & n
'sRsA.Open ssql, sConn, adOpenDynamic, adLockOptimistic


sSql = "  SELECT  * From Proveedores  WHERE  Proveedores.Id = " & n

sRsA.Open sSql, sConn, adOpenStatic, adLockOptimistic

If (sRsA.BOF And sRsA.EOF) = False Then
    Me.lblidproveedor.Caption = sRsA.Fields!ID
    Me.lblcodigoproveedor.Caption = sRsA.Fields!Codigo
    Me.lbldesproveedor.Caption = sRsA.Fields!RazonSoc

End If
sRsA.Close




End Function







