VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form FormREMITOS 
   BackColor       =   &H00C0E0FF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "R E M I T O S "
   ClientHeight    =   7050
   ClientLeft      =   1935
   ClientTop       =   1995
   ClientWidth     =   11280
   Icon            =   "FormREMITOS.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7050
   ScaleWidth      =   11280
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
      Left            =   10035
      Picture         =   "FormREMITOS.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   6360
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
      Left            =   7800
      Picture         =   "FormREMITOS.frx":058C
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   6360
      Width           =   1050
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
      Left            =   6600
      Picture         =   "FormREMITOS.frx":0D5A
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   6360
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
      Left            =   8880
      Picture         =   "FormREMITOS.frx":0EA4
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   6360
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
      Left            =   5400
      Picture         =   "FormREMITOS.frx":142E
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   6360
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
      Left            =   3000
      Picture         =   "FormREMITOS.frx":1870
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   6360
      Width           =   1170
   End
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
      Left            =   4200
      Picture         =   "FormREMITOS.frx":1DFA
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   6360
      Width           =   1170
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   6255
      Left            =   0
      TabIndex        =   7
      Top             =   0
      Width           =   11205
      _ExtentX        =   19764
      _ExtentY        =   11033
      _Version        =   393216
      Style           =   1
      TabHeight       =   520
      TabCaption(0)   =   "Datos de cliente"
      TabPicture(0)   =   "FormREMITOS.frx":1F44
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Label33"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Label29"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "txttasaiibb"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Frame1"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Framecliente"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Frameencabezado"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "BtnSiguiente"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).ControlCount=   7
      TabCaption(1)   =   "Detalle"
      TabPicture(1)   =   "FormREMITOS.frx":1F60
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Btnotrosdatos"
      Tab(1).Control(1)=   "Btncargapresu"
      Tab(1).Control(2)=   "txtbusquedaxcodigo"
      Tab(1).Control(3)=   "btnquitartodo"
      Tab(1).Control(4)=   "btnquitaritem"
      Tab(1).Control(5)=   "Command1"
      Tab(1).Control(6)=   "Command3"
      Tab(1).Control(7)=   "gridDetalle"
      Tab(1).ControlCount=   8
      TabCaption(2)   =   "Busqueda"
      TabPicture(2)   =   "FormREMITOS.frx":1F7C
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "grdbusqueda"
      Tab(2).Control(1)=   "Frame3"
      Tab(2).ControlCount=   2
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
         TabIndex        =   69
         Top             =   4440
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
         Left            =   -67350
         Picture         =   "FormREMITOS.frx":1F98
         TabIndex        =   67
         ToolTipText     =   "Quitar item seleccionado"
         Top             =   4440
         Width           =   1215
      End
      Begin VB.CommandButton Btncargapresu 
         Caption         =   "Presupuesto"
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
         Left            =   -74880
         Picture         =   "FormREMITOS.frx":25F6
         TabIndex        =   66
         ToolTipText     =   "Quitar item seleccionado"
         Top             =   4800
         Width           =   1575
      End
      Begin VB.Frame Frameencabezado 
         Height          =   1215
         Left            =   360
         TabIndex        =   53
         Top             =   360
         Width           =   10455
         Begin VB.TextBox txtnroremito 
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
            Height          =   315
            Left            =   8400
            TabIndex        =   64
            Top             =   240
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
            Left            =   1440
            TabIndex        =   56
            Top             =   315
            Width           =   1455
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
            Height          =   315
            Left            =   8400
            TabIndex        =   55
            Top             =   600
            Width           =   1575
         End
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
            Height          =   315
            Left            =   1440
            TabIndex        =   54
            Top             =   720
            Width           =   1455
         End
         Begin VB.Label Label23 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Remito Nro.:"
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
            Left            =   6810
            TabIndex        =   65
            Top             =   300
            Width           =   1305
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
            TabIndex        =   59
            Top             =   300
            Width           =   1605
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
            Left            =   6315
            TabIndex        =   58
            Top             =   700
            Width           =   1995
         End
         Begin VB.Label Label32 
            Alignment       =   1  'Right Justify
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
            Height          =   600
            Left            =   360
            TabIndex        =   57
            Top             =   600
            Width           =   1005
         End
      End
      Begin VB.Frame Framecliente 
         Height          =   1815
         Left            =   360
         TabIndex        =   34
         Top             =   1560
         Width           =   10455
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
            TabIndex        =   43
            Text            =   "ComboIva"
            Top             =   1320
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
            TabIndex        =   42
            Top             =   960
            Width           =   2175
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
            TabIndex        =   41
            Top             =   600
            Width           =   2175
         End
         Begin VB.CommandButton Command2 
            Caption         =   "..."
            Height          =   315
            Left            =   7680
            TabIndex        =   40
            Top             =   240
            Width           =   375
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
            TabIndex        =   39
            Top             =   1320
            Width           =   3735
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
            TabIndex        =   38
            Top             =   600
            Width           =   3735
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
            TabIndex        =   37
            Top             =   960
            Width           =   975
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
            TabIndex        =   36
            Top             =   960
            Width           =   2175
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
            Left            =   2400
            TabIndex        =   35
            Top             =   240
            Width           =   5295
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
            TabIndex        =   52
            Top             =   600
            Width           =   1500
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
            TabIndex        =   51
            Top             =   960
            Width           =   900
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
            TabIndex        =   50
            Top             =   1320
            Width           =   1860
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
            TabIndex        =   49
            Top             =   960
            Width           =   1260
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
            TabIndex        =   48
            Top             =   960
            Width           =   375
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
            TabIndex        =   47
            Top             =   1320
            Width           =   630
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
            TabIndex        =   46
            Top             =   600
            Width           =   1260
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
            TabIndex        =   45
            Top             =   240
            Width           =   900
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
            TabIndex        =   44
            Top             =   240
            Width           =   975
         End
      End
      Begin VB.Frame Frame3 
         Height          =   1455
         Left            =   -74880
         TabIndex        =   24
         Top             =   480
         Width           =   10815
         Begin VB.CommandButton btnquitarnombre 
            Height          =   315
            Left            =   7320
            Picture         =   "FormREMITOS.frx":2C54
            Style           =   1  'Graphical
            TabIndex        =   29
            Top             =   840
            Width           =   375
         End
         Begin VB.CommandButton btnaddcliente 
            Caption         =   "...."
            Height          =   315
            Left            =   6960
            TabIndex        =   28
            Top             =   840
            Width           =   375
         End
         Begin VB.TextBox txtbusconrofact 
            Height          =   285
            Left            =   5040
            MaxLength       =   8
            TabIndex        =   27
            Top             =   360
            Width           =   1935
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
            Picture         =   "FormREMITOS.frx":31DE
            Style           =   1  'Graphical
            TabIndex        =   26
            Top             =   360
            Width           =   1020
         End
         Begin VB.TextBox txtbuscofecha 
            Height          =   285
            Left            =   840
            TabIndex        =   25
            Top             =   360
            Width           =   1215
         End
         Begin VB.Label lblclientebusqueda 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   840
            TabIndex        =   33
            Top             =   840
            Width           =   6135
         End
         Begin VB.Label label100 
            Caption         =   "Remito:"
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
            Left            =   4200
            TabIndex        =   32
            Top             =   360
            Width           =   855
         End
         Begin VB.Label Label28 
            Caption         =   "Fecha"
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
            TabIndex        =   31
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
            TabIndex        =   30
            Top             =   840
            Width           =   600
         End
      End
      Begin VB.TextBox txtbusquedaxcodigo 
         Height          =   315
         Left            =   -74880
         TabIndex        =   23
         Top             =   4440
         Width           =   1575
      End
      Begin VB.CommandButton btnquitartodo 
         Height          =   315
         Left            =   -64320
         Picture         =   "FormREMITOS.frx":37DB
         Style           =   1  'Graphical
         TabIndex        =   22
         ToolTipText     =   "Quita todos los item cargados"
         Top             =   4440
         Width           =   375
      End
      Begin VB.CommandButton btnquitaritem 
         Height          =   315
         Left            =   -64700
         Picture         =   "FormREMITOS.frx":3E39
         Style           =   1  'Graphical
         TabIndex        =   21
         ToolTipText     =   "Quitar item seleccionado"
         Top             =   4440
         Width           =   375
      End
      Begin VB.Frame Frame1 
         Height          =   975
         Left            =   360
         TabIndex        =   11
         Top             =   3360
         Width           =   10455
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
            TabIndex        =   14
            Top             =   120
            Width           =   3735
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
            TabIndex        =   13
            Top             =   120
            Width           =   3855
         End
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
            TabIndex        =   12
            Top             =   480
            Width           =   2775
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
            TabIndex        =   20
            Top             =   120
            Width           =   1500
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
            TabIndex        =   19
            Top             =   480
            Width           =   720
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
            TabIndex        =   18
            Top             =   480
            Width           =   1260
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
            TabIndex        =   17
            Top             =   480
            Width           =   3120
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
            TabIndex        =   16
            Top             =   120
            Width           =   450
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
            TabIndex        =   15
            Top             =   480
            Width           =   1500
         End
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
         Picture         =   "FormREMITOS.frx":4497
         TabIndex        =   10
         ToolTipText     =   "Quitar item seleccionado"
         Top             =   4440
         Width           =   855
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
         Left            =   1290
         TabIndex        =   9
         Text            =   "0.00"
         Top             =   4440
         Visible         =   0   'False
         Width           =   1095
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
         Picture         =   "FormREMITOS.frx":4AF5
         TabIndex        =   8
         ToolTipText     =   "Quitar item seleccionado"
         Top             =   4440
         Width           =   1335
      End
      Begin MSFlexGridLib.MSFlexGrid grdbusqueda 
         Height          =   3495
         Left            =   -74880
         TabIndex        =   60
         Top             =   2040
         Width           =   10815
         _ExtentX        =   19076
         _ExtentY        =   6165
         _Version        =   393216
         BackColorBkg    =   -2147483633
      End
      Begin MSFlexGridLib.MSFlexGrid gridDetalle 
         Height          =   3975
         Left            =   -74880
         TabIndex        =   61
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
      Begin VB.Label Label29 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "%"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   2370
         TabIndex        =   63
         Top             =   4440
         Visible         =   0   'False
         Width           =   255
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
         Left            =   360
         TabIndex        =   62
         Top             =   4440
         Visible         =   0   'False
         Width           =   855
      End
   End
   Begin VB.Label lblflato 
      BackStyle       =   0  'Transparent
      Height          =   495
      Left            =   0
      TabIndex        =   68
      Top             =   6600
      Width           =   735
   End
End
Attribute VB_Name = "FormREMITOS"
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





Private Sub btnaddcliente_Click()

OPIMPRIMIR = ""
OPIMPRIMIR = "BUSQREMIXCLIENTES"
frmBUSCLIENTES.Show vbModal
OPIMPRIMIR = ""


End Sub

Private Sub btnAlta_Click()



Call LimpioPantalla
modif = False
EnableEdit True
Call cargocombostodos

Me.txtordendecompra.Text = 0
Me.txtordendecompra.Text = Format(txtordendecompra.Text, "00000000")

Me.txtnrodeliquidacion.Text = 0
Me.txtnrodeliquidacion.Text = Format(txtnrodeliquidacion.Text, "00000000")

textFecha.Text = Date
ComboIva.Text = "0 - Consumidor Final"

Call Nroremitoenfac


Command2.SetFocus




End Sub

Private Sub btnanular_Click()

Dim sql As String

If idcomprobante > 0 Then
    
    
    
    
    'sql = "UPDATE Ctacte SET Ctacte.Total = 0, Ctacte.Neto = 0, Ctacte.IVA21 = 0, Ctacte.[IVA10,5] = 0, Ctacte.[Desc] = 0, Ctacte.TotSinRet = 0, Ctacte.ImpReci = 0, Ctacte.TotComis = 0, Ctacte.EFECTIVO = 0, Ctacte.CHEQUES = 0, Ctacte.Reteniva = 0, Ctacte.Retengan = 0, Ctacte.Retenibr = 0, Ctacte.Retensuss = 0, Ctacte.valorDesc = 0, Ctacte.Neto2desc = 0, Ctacte.TotalCdesCtacte = 0, Ctacte.Pesototal = '0', Ctacte.ValorAsegurado = '0' ,  Ctacte.BANCOENT = '0'  " & _
          "WHERE  Ctacte.id  = " & id
    'sql = "update ctacte set anulado= True" & " where id=" & id
    ', CtaCte.Anulado = 'S'
    'sql = " UPDATE CtaCte SET CtaCte.Total = 0, CtaCte.Neto = 0, CtaCte.IVA21 = 0, CtaCte.[IVA10,5] = 0 , CtaCte.[Desc] = 0, CtaCte.NetoSD = 0, CtaCte.TotSinRet = 0, CtaCte.RetIva = 0, CtaCte.RetIBr = 0, CtaCte.Ganancias = 0, CtaCte.ImpReci = 0, CtaCte.TotComis = 0, CtaCte.EFECTIVO = 0, CtaCte.CHEQUES = 0 " & _
    '      " WHERE  CtaCte.ID = " & IdComprobante
    'Conn.Execute (sql)
    
    
    
    
    
    
    sql = " UPDATE Ctacte SET Ctacte.Anulado = True  " & _
          " WHERE  CtaCte.ID = " & idcomprobante
    conn.Execute (sql)
    
    sql = "delete from stock where idcomprobante=" & idcomprobante
    conn.Execute (sql)

    sql = "delete from artxfact where idcompbte=" & idcomprobante
    conn.Execute (sql)
    
    
    
    sql = "delete from FactXRem where Idrem =" & idcomprobante
    conn.Execute sql

    
    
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
    
    
    
    
    MsgBox "El comprobante ha sido anulado exitosamente", vbInformation, "Aviso"
    Call LimpioPantalla
    EnableEdit False
End If







End Sub

Private Sub btnBuscar_Click()



Dim sql As String

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset



Dim Fecha As Date
sql = ""
grdbusqueda.Rows = 1

If txtbuscofecha.Text <> "" Then
    Fecha = Format(txtbuscofecha, "mm/dd/yyyy")
End If


If txtbuscofecha.Text <> "" Then
    sql = sql & " and fecha=#" & CVDate(Fecha) & "#"
End If

If txtbusconrofact.Text <> "" Then
    sql = sql & " and nrocompbte='" & txtbusconrofact.Text & "'"
End If

If Not Me.lblclientebusqueda.Caption = "" Then
    sql = sql & " and nombre='" & GetLeftCode(Me.lblclientebusqueda.Caption) & "'"
End If

sql = "select * from ctacte where  tipo=5 " & IIf(sql <> "", sql, "") & "  order by  Fecha , NroCompbte "

If Principal.lblflato.BorderStyle = 1 Then
    rs.Open sql, conn, adLockOptimistic
Else
    rs.Open sql, conn, adLockOptimistic
End If

If (rs.BOF And rs.EOF) = False Then
    Do While Not rs.EOF
        With grdbusqueda
            .Rows = .Rows + 1
            .TextMatrix(.Rows - 1, 0) = rs!Id
            .TextMatrix(.Rows - 1, 1) = IIf(IsNull(rs!Fecha), "", rs!Fecha)
            .TextMatrix(.Rows - 1, 3) = IIf(IsNull(rs!NroCompbte), "", rs!NroCompbte)
            '.TextMatrix(.Rows - 1, 4) = IIf(IsNull(rs!CondVta), "", rs!CondVta)
            
            
            If rs!Anulado = True Then
                .TextMatrix(.Rows - 1, 2) = IIf(IsNull(rs!Nombre), "Anulado", rs!Nombre & " - Anulado")
            Else
                .TextMatrix(.Rows - 1, 2) = IIf(IsNull(rs!Nombre), "", rs!Nombre)
            End If
            
            
            
            'If rs!Anulado = False Then
            '    .TextMatrix(.Rows - 1, 5) = IIf(IsNull(rs!total), 0, rs!total)
            'Else
            '    .TextMatrix(.Rows - 1, 5) = "0.00"
            'End If
            
            rs.MoveNext
        End With
    Loop
End If





End Sub

Private Sub btnGuardar_Click()

Dim i As Integer
Dim halt As Boolean
Dim i1 As Integer

Call Valido(halt)

If halt = False Then
    
    Call ArchivarDatos
    
    'frmOpImprecionfact.Show vbModal
    For i1 = 1 To CANTIMPRIMIR
        'Call ImprimirFactTJMROPA
        'Call ImprimirFactLPT1
    Next i1
        
    Call LimpioPantalla
    Call InitGrid
    fccliente = False
    EnableEdit False
Else
    Exit Sub
End If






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
'Call SumarTotales
'txtCodigo.SetFocus
Call numerargrid




End Sub

Private Sub btnquitarnombre_Click()
    txtbuscofecha.Text = ""
    txtbusconrofact.Text = ""
    lblclientebusqueda.Caption = ""

End Sub

Private Sub btnquitartodo_Click()

    Dim strMsg As String
    strMsg = "¿Está seguro que desea anular todos lo datos" & Chr(13) & " cargados en el comprobante?"
    If MsgBox(strMsg, vbYesNo + vbQuestion, "Atención") = vbYes Then
        Call ClearGrid
        
    
    End If




End Sub

Private Sub BtnSiguiente_Click()

Me.SSTab1.Tab = 1
txtbusquedaxcodigo.SetFocus


End Sub

Private Sub Command1_Click()

OPIMPRIMIR = "REMITOSBUSQ"
Aux1 = 0
'frmBUSPRODUCTOSparafacturar.Show vbModal
OPIMPRIMIR = ""


End Sub

Private Sub Command2_Click()
    
    OPIMPRIMIR = "REMITOSBUSQ"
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



idclientefc = 0

Me.SSTab1.Tab = 0




    Call PieDeFormulario(Me)
End Sub

Private Sub LimpioPantalla()


textFecha.Text = ""





txtnroremito.Text = ""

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
    
    Btncargapresu.Enabled = lEdit
    
    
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

    btnAlta.Enabled = Not lEdit
    btnGuardar.Enabled = lEdit
    btnquit.Caption = IIf(lEdit, "Cancelar", "Salir")
    
    
    SSTab1.TabVisible(2) = Not lEdit
    
    
    
    
    
    If lEdit = True Then
        'ComboCli.SetFocus
    End If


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
    .ColWidth(3) = 1000
    .Text = "Número"
    .Col = 4
    .ColWidth(4) = 0
    .Text = "Cond. Vta."
    .Col = 5
    .ColWidth(5) = 0
    .Text = "Importe"
 End With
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















Private Sub Form_Unload(Cancel As Integer)

    On Error Resume Next
    conn.Close


End Sub








Private Function Nroremitoenfac()

Dim sql As String
Dim rs As New ADODB.Recordset

Set rs = New ADODB.Recordset

    sql = " SELECT Nrofact.Tipo, Nrofact.Sucursal, Nrofact.Compbte, Nrofact.NroFact, Nrofact.Flato " & _
          " From Nrofact WHERE  Nrofact.Tipo=4  AND  Nrofact.Flato = 0  "
    
    If Principal.lblflato.BorderStyle = 1 Then
        sql = " SELECT * From Nrofact WHERE  Nrofact.Tipo=27 "
    End If
    
    rs.Open sql, conn, adLockOptimistic
    
    If (rs.EOF And rs.BOF) = False Then
        Me.txtnroremito.Text = Format(rs.Fields("NroFact").Value, "00000000")
    End If
    rs.Close
    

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


Public Function Nrofilalibre() As Integer
Dim i0 As Integer
    For i0 = 1 To Me.gridDetalle.Rows - 1
        If Len(Trim$(gridDetalle.TextMatrix(i0, 2))) = 0 Then
            Nrofilalibre = i0
            Exit For
        End If
    Next i0
End Function











Private Sub grdbusqueda_DblClick()

If grdbusqueda.Rows > 0 Then
    Call LimpioPantalla
    Call cargocombostodos
    Call VolcarDatosAPantalla
    Call EnableEdit(False)

End If


End Sub

Private Sub gridDetalle_DblClick()

'If Not gridDetalle.TextMatrix(gridDetalle.RowSel, 1) = "" Then
    OPIMPRIMIR = "REMITOSBUSQ"
    Aux1 = Me.gridDetalle.RowSel
    'frmDETALLEDEITEMPORCOMPROBANTE.Show vbModal
    
    
    frmDETALLEDEITEMFACTCAPERCO.Show vbModal
    
    OPIMPRIMIR = ""
    'frmcargamanualarticulos.Show vbModal
'End If


End Sub

Private Sub textFecha_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
    KeyAscii = 0
    textFecha.Text = Format(Date, "dd/mm/yyyy")
    textFecha.SelStart = Len(Me.textFecha.Text)
Else
    KeyAscii = fmtFecha(textFecha, KeyAscii)
End If


End Sub

Private Sub txtbuscofecha_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
    KeyAscii = 0
    txtbuscofecha.Text = Format(Date, "dd/mm/yyyy")
    txtbuscofecha.SelStart = Len(Me.txtbuscofecha.Text)
Else
    KeyAscii = fmtFecha(txtbuscofecha, KeyAscii)
End If


End Sub

Private Sub txtbusconrofact_LostFocus()

    txtbusconrofact.Text = Format(txtbusconrofact.Text, "00000000")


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
    OPIMPRIMIR = "REMITOSBUSQ"
    'frmBUSPRODUCTOSparafacturar.Show vbModal
    OPIMPRIMIR = ""
End If

f = UCase(Chr(KeyAscii))
KeyAscii = Asc(f)


End Sub




Private Sub Valido(halt As Boolean)



If textFecha.Text = "" Then
    MsgBox "Introduzca la fecha del comprobante", vbInformation, "Aviso"
    SSTab1.Tab = 0
    textFecha.SetFocus
    halt = True
    Exit Sub
End If

If Me.txtnombredecliente.Text = "" Then
    MsgBox "Introduzca el cliente del comprobante", vbInformation, "Aviso"
    SSTab1.Tab = 0
    txtnombredecliente.SetFocus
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


If ComboIva.Text = "1 - Inscripto" And Me.TextCuit.Text = "" Then
    MsgBox "Introduzca un Numero de Cuit valido", vbInformation, "Aviso"
    SSTab1.Tab = 0
    TextCuit.SetFocus
    halt = True
    Exit Sub
End If


If modif = False Then
    If validNrofact = True Then
        MsgBox "Nro de comprobante Duplicado", vbCritical, "Atencion"
        halt = True
        Exit Sub
    End If
End If






End Sub




Private Function validNrofact() As Boolean

Dim sql As String
Dim rs As New ADODB.Recordset

Set rs = New ADODB.Recordset

sql = " SELECT NroCompbte From Ctacte WHERE  Tipo = 5 and  NroCompbte = '" & txtnroremito.Text & "'"
rs.Open sql, conn, adLockOptimistic

If (rs.BOF And rs.EOF) = False Then
    validNrofact = True
Else
    validNrofact = False
End If


rs.Close
End Function



Private Sub ArchivarDatos()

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
        !Codigo = codigo2
        !Nombre = IIf(Me.txtnombredecliente.Text <> "", Me.txtnombredecliente.Text, "SN")
    Else
        !idcliente = idclientefc
        !Codigo = Me.lblcodcliente.Caption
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
    
    .Fields("Fecha").Value = IIf(textFecha.Text = "", "", textFecha.Text)
    .Fields("Teleffact").Value = IIf(Texttelefono.Text = "", "", Texttelefono.Text)
    .Fields("NroSuc").Value = "0001"
    
    If modif = False Then
        .Fields("NroCompbte").Value = aplicaNrosegunivaenfactura
    Else
        .Fields("NroCompbte").Value = IIf(Me.txtnroremito.Text = "", "0", Me.txtnroremito.Text)
    End If
    
    .Fields("NroRemit").Value = IIf(txtnroremito.Text = "", "0", txtnroremito.Text)
    
    .Fields("LugEnt").Value = IIf(TextEntrega.Text = "", ".", TextEntrega.Text)
    .Fields("Bultos").Value = IIf(FormOTROSDATOSFACTREMITO.TextBultos.Text = "", "0", FormOTROSDATOSFACTREMITO.TextBultos.Text)
    .Fields("Observ").Value = IIf(FormOTROSDATOSFACTREMITO.txtobservaciones.Text = "", "", FormOTROSDATOSFACTREMITO.txtobservaciones.Text)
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
    
    
    
    
    
    'If ComboCondVta.Text = "Contado" Then
    '    .Fields("efectivo").Value = CDbl(Me.lblTotal.Caption)
    'End If
    
    .Fields("flato").Value = IIf(Principal.lblflato.BorderStyle = 1, 1, 0)
    .Fields("Anulado").Value = False
    
    '.Fields("EMPRESA").Value = "PQS"
    
    .Update

End With

Call ArtXFact(idcomprobante)
Call detalleRemiXfact(idcomprobante)

'If Me.CheckStock.Value = 1 Then
Call stock(idcomprobante)
'End If
'Call MarcoPresupuestoFacturado

Call Proximoremito

MousePointer = vbNormal
MsgBox "EL Remito ha sido Ingresado ", vbInformation, "Aviso"

End Sub





Private Sub ArtXFact(Id As Long)

Dim nDesp As Long
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim sql As String

sql = "delete from artxfact where idcompbte=" & Id
conn.Execute sql

sql = "select * from artxfact"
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
                !Fecha = Me.textFecha.Text
                !NroCompbte = Me.txtnroremito.Text
                !Tipo = 5
                '!Letra = UCase(Me.TextLetra.Text)
                !Idart = IIf(gridDetalle.TextMatrix(nDesp, 0) <> "", CLng(gridDetalle.TextMatrix(nDesp, 0)), 0)
                !CodigoArt = IIf(gridDetalle.TextMatrix(nDesp, 2) <> "", gridDetalle.TextMatrix(nDesp, 2), " ")
                !Descripcion = gridDetalle.TextMatrix(nDesp, 3)
                
                !Unidfact = IIf(gridDetalle.TextMatrix(nDesp, 4) = "", "", gridDetalle.TextMatrix(nDesp, 4))
                !Cantidad = IIf(gridDetalle.TextMatrix(nDesp, 5) = "", 0, CDbl(gridDetalle.TextMatrix(nDesp, 5)))
                !Impcaperco = IIf(IsNumeric(gridDetalle.TextMatrix(nDesp, 6)) = False, 0, gridDetalle.TextMatrix(nDesp, 6))
                
                !PU = CDbl(gridDetalle.TextMatrix(nDesp, 7))
                
                If Len(Trim$(gridDetalle.TextMatrix(nDesp, 8))) = 0 Then
                    gridDetalle.TextMatrix(nDesp, 8) = 0
                End If
                
                !Bonif = CDbl(gridDetalle.TextMatrix(nDesp, 8))
                !Iva = IIf(gridDetalle.TextMatrix(nDesp, 9) = "", 0, gridDetalle.TextMatrix(nDesp, 9))
                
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
                
                !Anulado = False
                !eliminado = "N"
                
                '!EMPRESA = "1 - TODOMOTOR"
                '!FLATO = IIf(Principal.lblflato.BorderStyle = 1, 1, 0)
                
                !flato = IIf(Me.lblflato.BorderStyle = 1, 1, 0)
                
                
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
                    !Fecha = Me.textFecha.Text
                    !Tipo = 5
                    !NroCpbte = Me.txtnroremito.Text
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
                    !Descripcion = gridDetalle.TextMatrix(nDesp, 3)
                    !Cantidad = IIf(gridDetalle.TextMatrix(nDesp, 4) = "", 0, gridDetalle.TextMatrix(nDesp, 4))
                    !EOS = "S"
                    '!EMPRESA = "PQS"
                    !flato = IIf(Principal.lblflato.BorderStyle = 1, 1, 0)
                .Update
            End With
        End If
    Next nDesp
rs.Close

End Sub







Private Sub Proximoremito()

Dim sql As String

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

If modif = False Then
    If Me.txtnroremito.Enabled = True Then
        sql = "select * from nrofact where tipo=4"
        
        If Principal.lblflato.BorderStyle = 1 Then
            sql = " SELECT * From Nrofact WHERE  Nrofact.Tipo=27 "
        End If
        
        rs.Open sql, conn, adOpenDynamic, adLockOptimistic
        If (rs.BOF And rs.EOF) = False Then
            rs.Fields("Nrofact").Value = rs!Nrofact + 1
            rs.Update
        End If
        rs.Close
    End If
End If

End Sub




Private Function aplicaNrosegunivaenfactura() As String

Dim sql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

sql = " SELECT Nrofact.Tipo, Nrofact.Sucursal, Nrofact.Compbte, Nrofact.NroFact, Nrofact.Flato " & _
      " From Nrofact WHERE (((Nrofact.Tipo)=4)  AND ((Nrofact.Flato)=0))"

If Principal.lblflato.BorderStyle = 1 Then
    sql = " SELECT * From Nrofact WHERE  Nrofact.Tipo=27 "
End If

rs.Open sql, conn, adLockOptimistic
If (rs.EOF And rs.BOF) = False Then
    aplicaNrosegunivaenfactura = Format(rs.Fields("NroFact").Value, "00000000")
End If
rs.Close


End Function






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









Private Sub VolcarDatosAPantalla()

Dim sql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

If grdbusqueda.Rows > 1 Then
    sql = "select * from ctacte where id=" & grdbusqueda.TextMatrix(grdbusqueda.Row, 0)
    rs.Open sql, conn, adLockOptimistic
    If (rs.BOF And rs.EOF) = False Then
        Me.txtnombredecliente.Text = IIf(IsNull(rs!Nombre), "", rs!Nombre)
        codigo2 = 0
        idclientefc = rs!idcliente
        codigo2 = rs!Codigo
        Me.lblcodcliente.Caption = rs!Codigo
        txtdomicilio.Text = IIf(IsNull(rs!Domicilio), "", rs!Domicilio)
        Textlocalidad.Text = IIf(IsNull(rs!Localidad), "", rs!Localidad)
        TextCodigoPos.Text = IIf(IsNull(rs!CodigoPos), "", rs!CodigoPos)
        TextProvin.Text = IIf(IsNull(rs!Provincia), "", rs!Provincia)
        
        If Len(Trim$(rs!NroCuit)) = 13 Then
            TextCuit.Text = rs!NroCuit     'IIf(IsNull(rs!NroCuit), "  -        - ", Format(rs!NroCuit, "##-########-##"))
        End If
        
        ComboIva.Text = IIf(IsNull(rs!condIVA), "", rs!condIVA)
        textFecha.Text = IIf(IsNull(rs!Fecha), "", rs!Fecha)
        
        'txtnrofact.Text = IIf(IsNull(rs!nrocompbte), "", rs!nrocompbte)
        'txtnroremito.Text = IIf(IsNull(rs!NroRemit), "", rs!NroRemit)
        
        txtnroremito.Text = IIf(IsNull(rs!NroCompbte), "", rs!NroCompbte)
        
        
        
        'TextLetra.Text = IIf(IsNull(rs!Letra), "", rs!Letra)
        
        Texttelefono.Text = IIf(IsNull(rs!Teleffact), "", rs!Teleffact)
        
        'ComboCondVta.Text = IIf(IsNull(rs!CondVta), "", rs!CondVta)
        'ComboCondPago.Text = IIf(IsNull(rs!CondPago), "", rs!CondPago)
        
        
        
        'TextNroTarj.Text = IIf(IsNull(rs!nrotarj), "", rs!nrotarj)
        
        TextEntrega.Text = IIf(IsNull(rs!lugent), "", rs!lugent)
        
        
        
        FormOTROSDATOSFACTREMITO.TextBultos.Text = IIf(IsNull(rs!Bultos), "0", rs!Bultos)
        FormOTROSDATOSFACTREMITO.txtkilos.Text = IIf(IsNull(rs!Kilos), "0", rs!Kilos)
        FormOTROSDATOSFACTREMITO.txtvalorseguro.Text = IIf(IsNull(rs!ValorAsegurado), "0", rs!ValorAsegurado)
        FormOTROSDATOSFACTREMITO.txtobservaciones.Text = IIf(IsNull(rs!Observ), "", rs!Observ)

        
        
        
        
        
        
        
        
        
        'TextBultos.Text = IIf(IsNull(rs!Bultos), "", rs!Bultos)
        
        
        'lblTotal.Caption = IIf(IsNull(rs!total), 0, rs!total)
        'lblTotal.Caption = Format(lblTotal.Caption, fmtNro)
        'lblSubTotal1.Caption = IIf(IsNull(rs.Fields("Neto2desc")), 0, rs.Fields("Neto2desc"))
        'lblSubTotal1.Caption = Format(lblSubTotal1.Caption, fmtNro)
        'lblSubtotal2.Caption = IIf(IsNull(rs.Fields("Neto")), 0, rs.Fields("Neto"))
        'lblSubtotal2.Caption = Format(lblSubtotal2.Caption, fmtNro)
        'lblIva21.Caption = rs.Fields("iva21").Value
        'lblIva21.Caption = Format(lblIva21.Caption, fmtNro)
        'lblIva105.Caption = rs.Fields("IVA10,5").Value
        'lblIva105.Caption = Format(lblIva105.Caption, fmtNro)
        'lblDescuento.Caption = rs.Fields("Desc").Value
        'lblDescuento.Caption = Format(lblDescuento.Caption, fmtNro)
        
        'If IsNull(rs!NroRemit) = True Or rs!NroRemit = "0" Or rs!NroRemit = "00000000" Then
        '    CmbTipo.Text = "Factura"
        'Else
        '    CmbTipo.Text = "Factura/Remito"
        'End If
        
        
        Call muestravend(rs.Fields("VendFact").Value)
        Call muestraTransporte(rs.Fields("TranspFact").Value)
        Call muestrachofer(rs.Fields("chofer").Value)
        
        txtprovdeentrega.Text = IIf(IsNull(rs!ProvEnt), "", rs!ProvEnt)
        txtlocdeentrega.Text = IIf(IsNull(rs!LocEnt), "", rs!LocEnt)
        frmTRANSPORTEPORFACTURA.txtpatente.Text = IIf(IsNull(rs!patente), "", rs!patente)
        
        txtordendecompra.Text = IIf(IsNull(rs!Orddecompra), "", rs!Orddecompra)
        txtnrodeliquidacion.Text = IIf(IsNull(rs!Nroliquidacion), "", rs!Nroliquidacion)
        idcomprobante = grdbusqueda.TextMatrix(grdbusqueda.Row, 0)
        
        'Call CargoArticulos(rs!Idfact)
        
        Call CargoArticulos(idcomprobante)
        
        
        SSTab1.Tab = 0
    End If
    rs.Close
End If


End Sub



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
        gridDetalle.TextMatrix(i, 2) = rs!CodigoArt
        gridDetalle.TextMatrix(i, 3) = rs!Descripcion
        gridDetalle.TextMatrix(i, 4) = IIf(rs!Unidfact = 0, "", rs!Unidfact)
        gridDetalle.TextMatrix(i, 5) = rs!Cantidad
        gridDetalle.TextMatrix(i, 6) = IIf(rs!Impcaperco = 0, "", rs!Impcaperco)
        gridDetalle.TextMatrix(i, 7) = rs!PU
        gridDetalle.TextMatrix(i, 7) = Format(gridDetalle.TextMatrix(i, 7), fmtNro)
        gridDetalle.TextMatrix(i, 8) = rs!Bonif
        gridDetalle.TextMatrix(i, 8) = Format(gridDetalle.TextMatrix(i, 8), fmtNro)
        gridDetalle.TextMatrix(i, 9) = rs!Iva
        gridDetalle.TextMatrix(i, 10) = rs!Importe
        gridDetalle.TextMatrix(i, 10) = Format(gridDetalle.TextMatrix(i, 10), fmtNro)
        gridDetalle.TextMatrix(i, 11) = IIf(IsNull(rs.Fields("Bultos").Value) = False, rs.Fields("Bultos").Value, "")
        gridDetalle.TextMatrix(i, 12) = IIf(IsNull(rs.Fields("Lote").Value) = False, rs.Fields("Lote").Value, "")
        gridDetalle.TextMatrix(i, 13) = IIf(IsNull(rs.Fields("Partida").Value) = False, rs.Fields("Partida").Value, "")
        gridDetalle.TextMatrix(i, 14) = IIf(IsNull(rs.Fields("UnidadVta").Value) = False, rs.Fields("UnidadVta").Value, "")
        gridDetalle.TextMatrix(i, 15) = IIf(IsNull(rs.Fields("idr").Value) = False, rs.Fields("idr").Value, 0)
        gridDetalle.TextMatrix(i, 16) = rs!Impcaperco2
        gridDetalle.TextMatrix(i, 17) = rs!Pesoaxf

        rs.MoveNext
    Loop
End If
SSTab1.TabEnabled(1) = True


End Sub



Private Function numerargrid()
Dim i0 As Integer
    For i0 = 1 To Me.gridDetalle.Rows - 1
        If Len(Trim$(gridDetalle.TextMatrix(i0, 2))) > 0 Then
            gridDetalle.TextMatrix(i0, 1) = i0
        End If
    Next i0
End Function






Private Sub detalleRemiXfact(Id As Long)

Dim nDesp As Long
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim sql As String

sql = "delete from FactXRem where Idrem=" & Id
conn.Execute sql

sql = "select * from FactXRem"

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
                
                !idfac = 0
                !Idrem = Id
                !Idcli = idclientefc
                !Idart = IIf(gridDetalle.TextMatrix(nDesp, 0) <> "", CLng(gridDetalle.TextMatrix(nDesp, 0)), 0)
                !CantS = IIf(gridDetalle.TextMatrix(nDesp, 5) = "", 0, CDbl(gridDetalle.TextMatrix(nDesp, 5)))
            
            .Update
        End With
    End If
Next
rs.Close

End Sub






Private Sub txtkilos_Change()

End Sub

