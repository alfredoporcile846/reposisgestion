VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form FormRECIBOS 
   Appearance      =   0  'Flat
   BorderStyle     =   1  'Fixed Single
   Caption         =   "R E C I B O S "
   ClientHeight    =   8820
   ClientLeft      =   3135
   ClientTop       =   1665
   ClientWidth     =   13125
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
   Icon            =   "RECIBO.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   8820
   ScaleWidth      =   13125
   Begin VB.CommandButton BtnPrintrpt 
      Caption         =   "Print Rpt"
      Height          =   615
      Left            =   14280
      Picture         =   "RECIBO.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   91
      Top             =   1800
      Width           =   1215
   End
   Begin VB.CommandButton btncompensaciones 
      Caption         =   "Compensaciones"
      Height          =   615
      Left            =   120
      Picture         =   "RECIBO.frx":0884
      Style           =   1  'Graphical
      TabIndex        =   74
      Top             =   7800
      Width           =   1695
   End
   Begin VB.CommandButton btnModificacion 
      Caption         =   "Modificar"
      Height          =   615
      Left            =   8160
      Picture         =   "RECIBO.frx":0E0E
      Style           =   1  'Graphical
      TabIndex        =   68
      Top             =   7800
      Width           =   1170
   End
   Begin VB.CommandButton cmdborrareci 
      Caption         =   "Anular"
      Height          =   615
      Left            =   9300
      Picture         =   "RECIBO.frx":0F58
      Style           =   1  'Graphical
      TabIndex        =   63
      Top             =   7800
      Width           =   1215
   End
   Begin VB.CommandButton btnfin 
      Cancel          =   -1  'True
      Caption         =   "Cerrar"
      Height          =   615
      Left            =   11640
      Picture         =   "RECIBO.frx":195A
      Style           =   1  'Graphical
      TabIndex        =   62
      Top             =   7800
      Width           =   1215
   End
   Begin VB.CommandButton btnReimprimir 
      Caption         =   "Reimprimir"
      Height          =   615
      Left            =   10440
      Picture         =   "RECIBO.frx":1AA4
      Style           =   1  'Graphical
      TabIndex        =   61
      Top             =   7800
      Width           =   1215
   End
   Begin VB.CommandButton cmdnuevo 
      Caption         =   "Nuevo"
      Height          =   615
      Left            =   6960
      Picture         =   "RECIBO.frx":1EE6
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   7800
      Width           =   1215
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      Height          =   1095
      Left            =   15120
      TabIndex        =   50
      Top             =   4800
      Width           =   615
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   7575
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   12735
      _ExtentX        =   22463
      _ExtentY        =   13361
      _Version        =   393216
      Style           =   1
      TabHeight       =   520
      TabCaption(0)   =   "Datos del Cliente"
      TabPicture(0)   =   "RECIBO.frx":2470
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "lbladelanto"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Label4"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Grd"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Frame1"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "TextACobrar"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "BtnSiguiente"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "Frameterceros"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "Frame3"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).ControlCount=   8
      TabCaption(1)   =   "Detalle"
      TabPicture(1)   =   "RECIBO.frx":248C
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "CmbTipoCheq"
      Tab(1).Control(1)=   "BtnSoloCheques"
      Tab(1).Control(2)=   "txtcuitcheq"
      Tab(1).Control(3)=   "BtnBcoDEP"
      Tab(1).Control(4)=   "btnobs"
      Tab(1).Control(5)=   "cmdguardar"
      Tab(1).Control(6)=   "cmdretenciones"
      Tab(1).Control(7)=   "cmdlimpiar"
      Tab(1).Control(8)=   "txtfecha"
      Tab(1).Control(9)=   "txtimporte"
      Tab(1).Control(10)=   "txtnrocheque"
      Tab(1).Control(11)=   "txtbanco"
      Tab(1).Control(12)=   "txtdiferido"
      Tab(1).Control(13)=   "cmdeliminar"
      Tab(1).Control(14)=   "GridCheques"
      Tab(1).Control(15)=   "Label22"
      Tab(1).Control(16)=   "lblECheq"
      Tab(1).Control(17)=   "Label17"
      Tab(1).Control(18)=   "lblCheqTerceros"
      Tab(1).Control(19)=   "idctabanco"
      Tab(1).Control(20)=   "idbanco"
      Tab(1).Control(21)=   "lblnombbanco"
      Tab(1).Control(22)=   "Label15"
      Tab(1).Control(23)=   "Etibanco"
      Tab(1).Control(24)=   "lblnombprovincia"
      Tab(1).Control(25)=   "EtiSalAfavor"
      Tab(1).Control(26)=   "Label18"
      Tab(1).Control(27)=   "Label14"
      Tab(1).Control(28)=   "Label13"
      Tab(1).Control(29)=   "Label12"
      Tab(1).Control(30)=   "lbltotal"
      Tab(1).Control(31)=   "EtiEfectivo"
      Tab(1).Control(32)=   "EtiCheques"
      Tab(1).Control(33)=   "Label9"
      Tab(1).Control(34)=   "Label5"
      Tab(1).Control(35)=   "Label6"
      Tab(1).Control(36)=   "Label7"
      Tab(1).Control(37)=   "lbliva"
      Tab(1).Control(38)=   "lblgan"
      Tab(1).Control(39)=   "lbliibb"
      Tab(1).Control(40)=   "lblsuss"
      Tab(1).ControlCount=   41
      TabCaption(2)   =   "Búsqueda de Comprobantes"
      TabPicture(2)   =   "RECIBO.frx":24A8
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "Frame5"
      Tab(2).Control(1)=   "Frame4"
      Tab(2).ControlCount=   2
      Begin VB.ComboBox CmbTipoCheq 
         BackColor       =   &H80000018&
         Height          =   315
         Left            =   -71640
         Style           =   2  'Dropdown List
         TabIndex        =   94
         Top             =   6360
         Width           =   735
      End
      Begin VB.CommandButton BtnSoloCheques 
         Caption         =   "Ing. solo cheques"
         Height          =   375
         Left            =   -61080
         TabIndex        =   90
         Top             =   6120
         Width           =   975
      End
      Begin VB.TextBox txtcuitcheq 
         BackColor       =   &H80000018&
         Height          =   285
         Left            =   -73320
         MaxLength       =   13
         TabIndex        =   89
         Top             =   6480
         Visible         =   0   'False
         Width           =   255
      End
      Begin VB.CommandButton BtnBcoDEP 
         Caption         =   "Banco"
         Height          =   375
         Left            =   -70560
         TabIndex        =   82
         Top             =   7080
         Width           =   1335
      End
      Begin VB.Frame Frame3 
         Height          =   615
         Left            =   8880
         TabIndex        =   75
         Top             =   1560
         Width           =   3615
         Begin VB.TextBox txtINGTotalRC 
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
            Height          =   375
            Left            =   120
            TabIndex        =   77
            Text            =   "0.00"
            Top             =   120
            Width           =   2175
         End
         Begin VB.CommandButton btnADDINGTOTAL 
            Caption         =   "&Confirma"
            Height          =   375
            Left            =   2400
            TabIndex        =   76
            Top             =   120
            Width           =   975
         End
      End
      Begin VB.Frame Frameterceros 
         Height          =   3255
         Left            =   120
         TabIndex        =   71
         Top             =   2160
         Width           =   12375
         Begin MSComctlLib.ListView ListView1 
            Height          =   3015
            Left            =   120
            TabIndex        =   72
            Top             =   120
            Width           =   12135
            _ExtentX        =   21405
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
      End
      Begin VB.CommandButton btnobs 
         Caption         =   "Observaciones"
         Height          =   375
         Left            =   -69240
         TabIndex        =   69
         Top             =   7080
         Width           =   1455
      End
      Begin VB.CommandButton BtnSiguiente 
         Caption         =   "&Siguiente >>"
         Height          =   495
         Left            =   10920
         TabIndex        =   67
         Top             =   6240
         Width           =   1575
      End
      Begin VB.CommandButton cmdguardar 
         Caption         =   "Guardar e Imprimir"
         Height          =   735
         Left            =   -64440
         Picture         =   "RECIBO.frx":24C4
         Style           =   1  'Graphical
         TabIndex        =   66
         Top             =   6720
         Width           =   1815
      End
      Begin VB.TextBox TextACobrar 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   480
         Left            =   10080
         Locked          =   -1  'True
         TabIndex        =   64
         Text            =   "0.00"
         Top             =   5520
         Width           =   2415
      End
      Begin VB.CommandButton cmdretenciones 
         Caption         =   "Retenciones"
         Height          =   375
         Left            =   -71880
         TabIndex        =   47
         Top             =   7080
         Width           =   1335
      End
      Begin VB.Frame Frame4 
         Height          =   1215
         Left            =   -74880
         TabIndex        =   38
         Top             =   480
         Width           =   12255
         Begin VB.TextBox txtBusNroSUCRC 
            Height          =   285
            Left            =   1320
            TabIndex        =   93
            Top             =   240
            Width           =   735
         End
         Begin VB.CommandButton btnaddcliente 
            Caption         =   "...."
            Height          =   315
            Left            =   6240
            TabIndex        =   59
            Top             =   720
            Width           =   375
         End
         Begin VB.CommandButton btnquitarnombre 
            Height          =   315
            Left            =   6600
            Picture         =   "RECIBO.frx":2A4E
            Style           =   1  'Graphical
            TabIndex        =   58
            Top             =   720
            Width           =   375
         End
         Begin VB.CommandButton btnBuscar 
            Caption         =   "Buscar"
            Height          =   825
            Left            =   10560
            Picture         =   "RECIBO.frx":2FD8
            Style           =   1  'Graphical
            TabIndex        =   57
            Top             =   240
            Width           =   1020
         End
         Begin VB.TextBox txtbuscofecha 
            Height          =   285
            Left            =   5040
            TabIndex        =   40
            Top             =   240
            Width           =   1215
         End
         Begin VB.TextBox txtbuscoop 
            Height          =   285
            Left            =   2160
            TabIndex        =   39
            Top             =   240
            Width           =   1215
         End
         Begin VB.Label LBLnombclientebusq 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   1320
            TabIndex        =   60
            Top             =   720
            Width           =   4935
         End
         Begin VB.Label Label16 
            Caption         =   "Fecha:"
            Height          =   240
            Left            =   4200
            TabIndex        =   42
            Top             =   240
            Width           =   855
         End
         Begin VB.Label Label10 
            Caption         =   "Recibo Nº:"
            Height          =   240
            Left            =   120
            TabIndex        =   41
            Top             =   240
            Width           =   975
         End
      End
      Begin VB.Frame Frame5 
         Height          =   5415
         Left            =   -74880
         TabIndex        =   36
         Top             =   1680
         Width           =   12255
         Begin MSFlexGridLib.MSFlexGrid grdbusqueda 
            Height          =   4575
            Left            =   120
            TabIndex        =   37
            Top             =   120
            Width           =   11895
            _ExtentX        =   20981
            _ExtentY        =   8070
            _Version        =   393216
         End
         Begin VB.Label lblresultados 
            BorderStyle     =   1  'Fixed Single
            Height          =   255
            Left            =   8280
            TabIndex        =   43
            Top             =   4920
            Width           =   3735
         End
      End
      Begin VB.Frame Frame1 
         Height          =   1815
         Left            =   120
         TabIndex        =   25
         Top             =   360
         Width           =   12375
         Begin VB.ComboBox CmbNroSuc 
            Height          =   315
            Left            =   1560
            Style           =   2  'Dropdown List
            TabIndex        =   99
            Top             =   480
            Width           =   1215
         End
         Begin VB.OptionButton optAdelanto 
            Caption         =   "Adelanto"
            Height          =   375
            Left            =   8760
            TabIndex        =   80
            Top             =   600
            Width           =   1215
         End
         Begin VB.OptionButton optprorateado 
            Caption         =   "Prorrateo del total"
            Height          =   375
            Left            =   15000
            TabIndex        =   79
            Top             =   1080
            Width           =   2175
         End
         Begin VB.OptionButton optxrecibo 
            Caption         =   "Imputa por compbte."
            Height          =   375
            Left            =   14400
            TabIndex        =   78
            Top             =   360
            Value           =   -1  'True
            Width           =   2535
         End
         Begin VB.CommandButton Command2 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   315
            Left            =   5160
            TabIndex        =   54
            Top             =   960
            Width           =   450
         End
         Begin VB.CheckBox chtiporecibo 
            Caption         =   "Recibo Oficial"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   10320
            TabIndex        =   53
            Top             =   240
            Visible         =   0   'False
            Width           =   1455
         End
         Begin VB.CheckBox CheckAplicarSaldoAfavor 
            Caption         =   "Aplicar Saldo a Favor"
            Enabled         =   0   'False
            Height          =   375
            Left            =   480
            TabIndex        =   46
            Top             =   2400
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Frame Frame2 
            Caption         =   "Saldo Actual"
            Height          =   255
            Left            =   1800
            TabIndex        =   30
            Top             =   2280
            Visible         =   0   'False
            Width           =   2535
            Begin VB.Label lblsaldo 
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   12
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   495
               Left            =   480
               TabIndex        =   31
               Top             =   240
               Width           =   1695
            End
         End
         Begin VB.ComboBox ComboND 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   5520
            TabIndex        =   29
            Tag             =   "id"
            Top             =   2640
            Visible         =   0   'False
            Width           =   2295
         End
         Begin VB.TextBox TextNroSuc 
            Height          =   315
            Left            =   6840
            TabIndex        =   28
            Top             =   960
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.TextBox TextFecha 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   120
            TabIndex        =   27
            Top             =   480
            Width           =   1335
         End
         Begin VB.TextBox TextNroRecibo 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   2760
            TabIndex        =   26
            Top             =   480
            Width           =   1695
         End
         Begin VB.Label Label3 
            Caption         =   "Punto  9999, recibos a Notas de Debito"
            BeginProperty Font 
               Name            =   "Times New Roman"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   735
            Left            =   6000
            TabIndex        =   92
            Top             =   240
            Width           =   2775
         End
         Begin VB.Label lblcuitprov 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   120
            TabIndex        =   70
            Top             =   1320
            Width           =   1695
         End
         Begin VB.Label lblcodigocliente 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   120
            TabIndex        =   56
            Top             =   960
            Width           =   855
         End
         Begin VB.Label lblnombrecliente 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   960
            TabIndex        =   55
            Top             =   960
            Width           =   4215
         End
         Begin VB.Label Label19 
            BackStyle       =   0  'Transparent
            Caption         =   "Vendedor:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   8760
            TabIndex        =   52
            Top             =   -240
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label lblVendedor 
            AutoSize        =   -1  'True
            Caption         =   "Vendedor"
            Height          =   195
            Left            =   6480
            TabIndex        =   51
            Top             =   2640
            Visible         =   0   'False
            Width           =   825
         End
         Begin VB.Label Label21 
            BackStyle       =   0  'Transparent
            Caption         =   "Notas de Débito:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   7680
            TabIndex        =   35
            Top             =   2640
            Visible         =   0   'False
            Width           =   1455
         End
         Begin VB.Label Label11 
            BackStyle       =   0  'Transparent
            Caption         =   "Cliente:"
            Height          =   255
            Left            =   10320
            TabIndex        =   34
            Top             =   360
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Fecha:"
            ForeColor       =   &H80000008&
            Height          =   195
            Left            =   120
            TabIndex        =   33
            Top             =   240
            Width           =   600
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "Nº Recibo:"
            Height          =   255
            Left            =   1560
            TabIndex        =   32
            Top             =   240
            Width           =   975
         End
      End
      Begin VB.CommandButton cmdlimpiar 
         Caption         =   "&Limpiar Grilla"
         Height          =   375
         Left            =   -73320
         TabIndex        =   23
         Top             =   7080
         Width           =   1455
      End
      Begin VB.TextBox txtfecha 
         BackColor       =   &H80000018&
         Height          =   285
         Left            =   -74400
         TabIndex        =   22
         Top             =   6480
         Visible         =   0   'False
         Width           =   255
      End
      Begin VB.TextBox txtimporte 
         BackColor       =   &H80000018&
         Height          =   285
         Left            =   -72600
         TabIndex        =   21
         Top             =   6480
         Visible         =   0   'False
         Width           =   255
      End
      Begin VB.TextBox txtnrocheque 
         BackColor       =   &H80000018&
         Height          =   285
         Left            =   -73680
         TabIndex        =   20
         Top             =   6480
         Visible         =   0   'False
         Width           =   255
      End
      Begin VB.TextBox txtbanco 
         BackColor       =   &H80000018&
         Height          =   285
         Left            =   -72960
         TabIndex        =   19
         Top             =   6480
         Visible         =   0   'False
         Width           =   255
      End
      Begin VB.TextBox txtdiferido 
         BackColor       =   &H80000018&
         Height          =   285
         Left            =   -74040
         TabIndex        =   18
         Top             =   6480
         Visible         =   0   'False
         Width           =   255
      End
      Begin VB.CommandButton cmdeliminar 
         Caption         =   "&Eliminar Fila"
         Height          =   375
         Left            =   -74880
         TabIndex        =   2
         Top             =   7080
         Width           =   1575
      End
      Begin MSFlexGridLib.MSFlexGrid GridCheques 
         Height          =   4335
         Left            =   -74880
         TabIndex        =   3
         Top             =   2280
         Width           =   12255
         _ExtentX        =   21616
         _ExtentY        =   7646
         _Version        =   393216
         Cols            =   7
         BackColor       =   -2147483644
         BackColorBkg    =   16777215
         SelectionMode   =   1
         BorderStyle     =   0
      End
      Begin MSFlexGridLib.MSFlexGrid Grd 
         Height          =   735
         Left            =   13560
         TabIndex        =   45
         Top             =   3000
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   1296
         _Version        =   393216
         Rows            =   3
         FixedCols       =   0
         RowHeightMin    =   285
         MergeCells      =   1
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
      Begin VB.Label Label22 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         Caption         =   "ECheq:"
         ForeColor       =   &H80000008&
         Height          =   285
         Left            =   -69120
         TabIndex        =   98
         Top             =   840
         Width           =   615
      End
      Begin VB.Label lblECheq 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   -68400
         TabIndex        =   97
         Top             =   840
         Width           =   1575
      End
      Begin VB.Label Label17 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         Caption         =   "Cheques Terceros Tradicional:"
         ForeColor       =   &H80000008&
         Height          =   285
         Left            =   -74950
         TabIndex        =   96
         Top             =   840
         Width           =   2700
      End
      Begin VB.Label lblCheqTerceros 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   -72120
         TabIndex        =   95
         Top             =   840
         Width           =   1455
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
         Left            =   -61560
         TabIndex        =   86
         Top             =   2520
         Visible         =   0   'False
         Width           =   855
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
         Left            =   -61560
         TabIndex        =   85
         Top             =   2160
         Visible         =   0   'False
         Width           =   855
      End
      Begin VB.Label lblnombbanco 
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   -67320
         TabIndex        =   84
         Top             =   1560
         Width           =   4455
      End
      Begin VB.Label Label15 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "Banco Transferencia:"
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   -66585
         TabIndex        =   83
         Top             =   1200
         Width           =   1935
      End
      Begin VB.Label Etibanco 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   -64560
         TabIndex        =   81
         Top             =   1200
         Width           =   1695
      End
      Begin VB.Label lblnombprovincia 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   -70560
         TabIndex        =   73
         Top             =   1200
         Width           =   3735
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total a cobrar:"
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
         Left            =   7440
         TabIndex        =   65
         Top             =   5520
         Width           =   2535
      End
      Begin VB.Label EtiSalAfavor 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   -68880
         TabIndex        =   49
         Top             =   1560
         Visible         =   0   'False
         Width           =   1455
      End
      Begin VB.Label Label18 
         AutoSize        =   -1  'True
         Caption         =   "Valores a Favor:"
         Height          =   285
         Left            =   -70440
         TabIndex        =   48
         Top             =   1560
         Visible         =   0   'False
         Width           =   1410
      End
      Begin VB.Label lbladelanto 
         BorderStyle     =   1  'Fixed Single
         Caption         =   "3333"
         Height          =   255
         Left            =   720
         TabIndex        =   44
         Top             =   6000
         Visible         =   0   'False
         Width           =   1695
      End
      Begin VB.Label Label14 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "Total cobrado:"
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   -66950
         TabIndex        =   17
         Top             =   1920
         Width           =   2300
      End
      Begin VB.Label Label13 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "Efectivo:"
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   -66225
         TabIndex        =   16
         Top             =   480
         Width           =   1575
      End
      Begin VB.Label Label12 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Caption         =   "Cheques Total:"
         ForeColor       =   &H80000008&
         Height          =   285
         Left            =   -66585
         TabIndex        =   15
         Top             =   840
         Width           =   1935
      End
      Begin VB.Label lbltotal 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   -64560
         TabIndex        =   14
         Top             =   1920
         Width           =   1695
      End
      Begin VB.Label EtiEfectivo 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   -64560
         TabIndex        =   13
         Top             =   480
         Width           =   1695
      End
      Begin VB.Label EtiCheques 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   -64560
         TabIndex        =   12
         Top             =   840
         Width           =   1695
      End
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
         Caption         =   "Ret. SUSS"
         Height          =   255
         Left            =   -74950
         TabIndex        =   11
         Top             =   1920
         Width           =   2700
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         Caption         =   "Ret. IIBB"
         Height          =   255
         Left            =   -74950
         TabIndex        =   10
         Top             =   1200
         Width           =   2700
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         Caption         =   "Ret. IVA"
         Height          =   255
         Left            =   -74950
         TabIndex        =   9
         Top             =   480
         Width           =   2700
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         Caption         =   "Ret. Ganancias"
         Height          =   255
         Left            =   -74950
         TabIndex        =   8
         Top             =   1560
         Width           =   2700
      End
      Begin VB.Label lbliva 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   -72120
         TabIndex        =   7
         Top             =   480
         Width           =   1455
      End
      Begin VB.Label lblgan 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   -72120
         TabIndex        =   6
         Top             =   1560
         Width           =   1455
      End
      Begin VB.Label lbliibb 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   -72120
         TabIndex        =   5
         Top             =   1200
         Width           =   1455
      End
      Begin VB.Label lblsuss 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   -72120
         TabIndex        =   4
         Top             =   1920
         Width           =   1455
      End
   End
   Begin VB.Label lblOrigen 
      BorderStyle     =   1  'Fixed Single
      Height          =   315
      Left            =   14880
      TabIndex        =   88
      Top             =   4200
      Width           =   2895
   End
   Begin VB.Label lblidbusctacte 
      Alignment       =   1  'Right Justify
      BorderStyle     =   1  'Fixed Single
      Caption         =   "0"
      Height          =   315
      Left            =   14880
      TabIndex        =   87
      Top             =   3480
      Width           =   1335
   End
   Begin VB.Label lblflato 
      Height          =   495
      Left            =   2040
      TabIndex        =   24
      Top             =   7800
      Width           =   1455
   End
End
Attribute VB_Name = "FormRECIBOS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim lFirstActivate As Boolean
Dim lModificacion As Boolean
Dim SoloIngcheque As Boolean
Dim Fila As Integer
Dim nlineagrid As Long
Dim lInEdit As Boolean
Dim reimpr As Boolean
Dim idcomprobante As Long
Dim conn As New ADODB.Connection
Const fmtNro = "######0.00"
Dim IdClientex As Long
Dim Idvendedor As Long
Dim comixvend As Double
Dim direimp As String
Dim ivaimp As String
Dim locimp As String
Dim cuitimp As String
Dim indice As Integer
Dim saldo As Double
Dim SCheqT As Double
Dim SCheqE As Double

Dim idNrorc As Integer


Private Sub btnaddcliente_Click()
OPIMPRIMIR = "BUSXRECICLIENTESBUSQUEDA"
frmBUSCLIENTES.Show vbModal
OPIMPRIMIR = ""
End Sub

Private Sub btnADDINGTOTAL_Click()
Dim tx As Double


tx = CDbl(Me.txtINGTotalRC.Text)


If lModificacion = True Then
    With Me.ListView1
        Fila = 0
        For Fila = 1 To .ListItems.Count
            ListView1.ListItems(Fila).SubItems(7) = Format(0, fmtIMPORTE2)
            ListView1.ListItems(Fila).SubItems(7) = Format(CDbl(ListView1.ListItems(Fila).SubItems(5)) - CDbl(ListView1.ListItems(Fila).SubItems(6)), fmtIMPORTE2)
            ListView1.ListItems(Fila).SubItems(8) = Format(0, fmtIMPORTE2)
        Next Fila
    End With
End If

With ListView1
    Fila = 0
    For Fila = 1 To .ListItems.Count
        If CDbl(.ListItems(Fila).SubItems(7)) >= tx Then
            .ListItems(Fila).SubItems(8) = Format(tx, fmtIMPORTE2)
            tx = 0
        Else
            .ListItems(Fila).SubItems(8) = .ListItems(Fila).SubItems(7)
            tx = tx - CDbl(.ListItems(Fila).SubItems(8))
        
        End If
            
            
    Next Fila

End With
        
TextACobrar.Text = Format(txtINGTotalRC.Text, fmtIMPORTE2)
Call SumarTotales
SSTab1.TabEnabled(1) = True
TextACobrar.Enabled = False
Me.BtnSiguiente.SetFocus

End Sub

Private Sub BtnBcoDEP_Click()
frmINGACREDITAbaco.Show vbModal
Call SumarTotales
End Sub

Private Sub btnBuscar_Click()

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim sSQL As String


MousePointer = vbHourglass
sSQL = ""
grdbusqueda.Rows = 1



If txtbuscofecha <> "" Then
    'ssql = ssql & IIf(Len(ssql) > 0, " AND ", "")
    sSQL = sSQL & " AND Fecha = #" & Format(txtbuscofecha.Text, "mm/dd/yyyy") & "#"
End If
    
If Me.LBLnombclientebusq.Caption <> "" Then
    'ssql = ssql & IIf(Len(ssql) > 0, " AND ", "")
    sSQL = sSQL & " AND  nombre ='" & GetLeftCode(Me.LBLnombclientebusq.Caption) & "'"
End If
    
If txtbuscoop <> "" Then
    'ssql = ssql & IIf(Len(ssql) > 0, " AND ", "")
    sSQL = sSQL & " AND nrocompbte ='" & Trim(txtbuscoop.Text) & "'"
End If



If txtBusNroSUCRC <> "" Then
    'ssql = ssql & IIf(Len(ssql) > 0, " AND ", "")
    sSQL = sSQL & " AND Nrosuc ='" & txtBusNroSUCRC.Text & "'"
End If





sSQL = sSQL & " AND flato = " & Me.lblflato.BorderStyle



    
    
sSQL = " select  * From Ctacte " & _
       " Where  Ctacte.Tipo = 7   " & IIf(sSQL <> "", sSQL, "") & _
       " ORDER BY  Ctacte.NroCompbte , Ctacte.Fecha "
        
    
    
rs.Open sSQL, conn, adOpenDynamic, adLockOptimistic

With rs
    If (.BOF And .EOF) = False Then
        Do While Not .EOF
            grdbusqueda.Rows = grdbusqueda.Rows + 1
            grdbusqueda.TextMatrix(grdbusqueda.Rows - 1, 0) = !Id
            grdbusqueda.TextMatrix(grdbusqueda.Rows - 1, 1) = !fecha
            
            If !Anulado = True Then
                grdbusqueda.TextMatrix(grdbusqueda.Rows - 1, 2) = Left$(!Nombre, 40) & " - Anulado - "
            Else
                grdbusqueda.TextMatrix(grdbusqueda.Rows - 1, 2) = Left$(!Nombre, 40)
            End If
            
            grdbusqueda.TextMatrix(grdbusqueda.Rows - 1, 3) = !NroSuc & "-" & !nrocompbte
            grdbusqueda.TextMatrix(grdbusqueda.Rows - 1, 4) = Format(!total, fmtIMPORTE2)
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

Private Sub GrillaBusqueda()
'------------------
'Ancho de columnas.
'------------------
With grdbusqueda
    .Cols = 5
    .Rows = 1
    .ColWidth(0) = 100
    .ColWidth(1) = 1200
    .ColWidth(2) = 6000
    .ColWidth(3) = 1700
    .ColWidth(4) = 1500


    '-------------------
    'Nombre de columnas.
    '-------------------
    .Row = 0
    .Col = 0
    .Text = ""
    .Col = 1
    .Text = "Fecha"
    .Col = 2
    .Text = "Cliente"
    .Col = 3
    .Text = "Nº Comprobante"
    .Col = 4
    .Text = "Importe"
End With

End Sub

Private Sub btncompensaciones_Click()

With frmimputacionesCLIENTES
    
    .idc = IdClientex
    
    .lblcodigocliente.Caption = lblcodigocliente.Caption
    
    .lblnombrecliente.Caption = lblnombrecliente.Caption
    
    .lblflato.BorderStyle = lblflato.BorderStyle
    
    
    .BackColor = Me.BackColor
    
    
    .Show vbModal

End With

End Sub

Private Sub btnfin_Click()
If lInEdit Then
    EnableEdit False
    Call InitGrid
    Call Limpio
    TextACobrar.Enabled = False
Else
    Unload FormOTROSDATOSRECIBOS
    Unload Me
End If
End Sub
Private Sub EnableEdit(lEdit As Boolean)

lInEdit = lEdit

'Frame1.Enabled = lEdit


    optAdelanto.Enabled = lEdit
    Command2.Enabled = lEdit




GridCheques.Enabled = lEdit


Frameterceros.Enabled = lEdit


SSTab1.TabEnabled(2) = Not lEdit
SSTab1.TabEnabled(1) = lEdit

txtFecha.Enabled = lEdit
textfecha.Enabled = lEdit
TextNroSuc.Enabled = lEdit
TextNroRecibo.Enabled = lEdit

txtdiferido.Enabled = lEdit
txtnrocheque.Enabled = lEdit
txtbanco.Enabled = lEdit
txtImporte.Enabled = lEdit

txtcuitcheq.Enabled = lEdit




TextACobrar.Enabled = lEdit


Me.BtnSiguiente.Enabled = lEdit


cmdeliminar.Enabled = lEdit


btnreimprimir.Enabled = False ' Not lEdit
Me.btnModificacion.Enabled = False
cmdborrareci.Enabled = False  'Not lEdit



btnobs.Enabled = lEdit

cmdlimpiar.Enabled = lEdit
cmdretenciones.Enabled = lEdit

BtnBcoDEP.Enabled = lEdit
BtnSoloCheques.Enabled = lEdit


cmdGuardar.Enabled = lEdit
cmdnuevo.Enabled = Not lEdit

txtFecha.Visible = lEdit
txtdiferido.Visible = lEdit
txtnrocheque.Visible = lEdit
txtbanco.Visible = lEdit
txtImporte.Visible = lEdit
txtcuitcheq.Visible = lEdit
CmbTipoCheq.Visible = lEdit



lblflato.Enabled = Not lEdit




btnfin.Caption = IIf(lEdit, "Cancelar", "Salir")

    



End Sub




Private Sub btnModificacion_Click()

'hay q hacer un temporal para el fafact x reci
'para el caso de cancelar la operacion

If PuedoEditoanularSN Then
    MsgBox "No permitido, el recibo tiene cheques afectados por operaciones de salida ", vbInformation, "Atencion"
    Exit Sub
End If

lModificacion = True

Call EnableEdit(True)
Call EditarLinea(True)
Me.TextACobrar.Enabled = False


End Sub

Private Sub btnobs_Click()

FormOTROSDATOSRECIBOS.Show vbModal



End Sub

Private Sub BtnPrintrpt_Click()

With FormRPTPRINTRECIBOS
    .lblIDRC.Caption = idcomprobante
    .lblIDCpte.Caption = idcomprobante
    .Show vbModal
End With

End Sub

Private Sub btnquitarnombre_Click()

txtbuscoop.Text = ""
txtbuscofecha.Text = ""
LBLnombclientebusq.Caption = ""
grdbusqueda.Rows = 1




End Sub

Private Sub btnreimprimir_Click()

If Len(Trim$(TextNroRecibo.Text)) = 0 Or Len(Trim$(lbltotal.Caption)) = 0 Then

Else
    If lblflato.BorderStyle = 0 Then
        
        If idcomprobante = 0 Then
            Exit Sub
        End If
        With FormRPTPRINTRECIBOS
            .lblIDCpte.Caption = idcomprobante
            .Show vbModal
        End With
    
    
    Else
        Dim i2 As Integer
        reimpr = False
        OPIMPRIMIR = "Recibos"
        frmOpImprecionfact.Show vbModal
        If OPIMPRIMIR = "Recibos" Then
            For i2 = 1 To CANTIMPRIMIR
                Call ImprimirRecibos
            Next i2
        End If
    End If



'reimpr = True
'OPIMPRIMIR = "Recibos"
'frmOpImprecionfact.Show vbModal
'Dim i2 As Integer
'Dim i3 As Integer
'If OPIMPRIMIR = "Recibos" Then
'    For i2 = 1 To CANTIMPRIMIR
'        If lblflato.BorderStyle = 0 Then
'            Call ImprimirRecibosc1
'        Else
'            Call ImprimirRecibos
'        End If
'    Next i2
'End If



reimpr = False
btnreimprimir.Enabled = False


End If


End Sub

Private Sub BtnSiguiente_Click()

Me.SSTab1.Tab = 1


End Sub






Private Sub BtnSoloCheques_Click()

If Me.lblcodigocliente.Caption = "" Then
    MsgBox "Ingrese el cliente", vbInformation, "Atencion"
    Exit Sub
End If

SoloIngcheque = True
Call GuardoCheques(idcomprobante, True)

Call Limpio
Call InitGrid
Call EnableEdit(False)
SSTab1.Tab = 0
cmdnuevo.SetFocus
End Sub

Private Sub CmbNroSuc_Click()
    idNrorc = CmbNroSuc.ItemData(Me.CmbNroSuc.ListIndex)
    Call nrorecibo(CmbNroSuc.ItemData(Me.CmbNroSuc.ListIndex))
End Sub

Private Sub CmbTipoCheq_Click()
    txtFecha.SetFocus
End Sub

Private Sub cmdborrareci_Click()

Dim transaccion As Boolean
Dim mensaje As String
On Error GoTo ErrorAnular
Dim sql As String


If PuedoEditoanularSN Then
    MsgBox "No permitido, el recibo tiene cheques afectados por operaciones de salida ", vbInformation, "Atencion"
    Exit Sub
End If




If idcomprobante > 0 Then
    conn.BeginTrans
    transaccion = True
    'sql = " UPDATE Ctacte SET Ctacte.Anulado = True  " & _
          " WHERE  CtaCte.ID = " & idcomprobante
    
    
    sql = " UPDATE Ctacte SET Ctacte.Total = 0, Ctacte.Neto = 0, Ctacte.IVA21 = 0, Ctacte.IVA105 = 0, Ctacte.EFECTIVO = 0, Ctacte.CHEQUES = 0, Ctacte.Anulado = 1 , Ctacte.Reteniva = 0, Ctacte.Retengan = 0, Ctacte.Retenibr = 0, Ctacte.Retensuss = 0, Ctacte.BANCOENT = 0, Ctacte.NetoNoGrav = 0 " & _
          " WHERE  Ctacte.id = " & idcomprobante & "  AND  Ctacte.Tipo =7 "

    conn.Execute (sql)
    
    
    
    sql = "delete from chequexreci where idrecibo=" & idcomprobante
    conn.Execute (sql)
    
    sql = "delete from factxreci where idrecibo=" & idcomprobante
    conn.Execute (sql)
    
    
    
    
    sql = " Delete From OperacionesBancarias WHERE  OperacionesBancarias.idop = " & idcomprobante & _
          " AND  OperacionesBancarias.DepExt='RC' "
    
    conn.Execute (sql)

    
    conn.CommitTrans
    transaccion = False
    MsgBox " El recibo se ha eliminado exitosamente", vbInformation, "Aviso"
    
    
    Call Limpio
    Call InitGrid
End If

Exit Sub
ErrorAnular:
    mensaje = Err.Description
    On Error Resume Next
    If transaccion Then conn.RollbackTrans
    MsgBox mensaje, vbExclamation, "No se completo la anulacion"
End Sub

Private Sub cmdeliminar_Click()
Dim strMsg As String
Dim nDesp As Long

    strMsg = "¿Está seguro que desea eliminar el cheque Nº  " & txtnrocheque.Text & " ?"
    If MsgBox(strMsg, vbYesNo + vbQuestion, "Atención") = vbYes Then
                
        For nDesp = 1 To GridCheques.Cols - 1
            GridCheques.TextMatrix(nlineagrid, nDesp) = ""
        Next
        
        txtFecha.Text = ""
        txtdiferido.Text = ""
        txtnrocheque.Text = ""
        txtbanco.Text = ""
        txtImporte.Text = ""
        txtcuitcheq.Text = ""
        
        txtFecha.SetFocus
        
        
        Call SumarTotales
    End If
End Sub

Private Sub cmdGuardar_Click()


Dim transaccion As Boolean
Dim mensaje As String
On Error GoTo ErrorGuardar
Dim sql As String
Dim Lsql As String



Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim rsc As New ADODB.Recordset
Set rsc = New ADODB.Recordset



If lblflato.BorderStyle = 0 Then
    Lsql = Letras(Me.lbltotal.Caption, "M")
End If



If Len(Trim$(Me.textfecha.Text)) > 0 Then
    If CDate(Me.textfecha.Text) = False Then
        MsgBox "Ingrese Fecha de Recibo", vbInformation, "Atencion"
        Exit Sub
    End If
Else
    MsgBox "Ingrese Fecha de Recibo", vbInformation, "Atencion"
    Exit Sub
End If


If Me.lblcodigocliente.Caption = "" Then
    MsgBox "Ingrese el cliente", vbInformation, "Atencion"
    Exit Sub
End If


If CDbl(lbltotal.Caption) <= 0 Then
    MsgBox "El Total del Recibo no puede ser Cero", vbInformation, "Atencion"
    Exit Sub
End If

If CLng(TextNroRecibo.Text) = 0 Then
    MsgBox "Nro de recibo", vbInformation, "Atencion"
    Exit Sub
End If


If CDbl(EtiEfectivo.Caption) < 0 Then
    MsgBox "Efectivo no puede ser Negativo", vbInformation, "Atencion"
    Exit Sub
End If


If revisacheques Then
    MsgBox "Error de dato en ingreso de cheques", vbInformation, "Atencion"
    Exit Sub
End If



If lModificacion = False Then
    If validoNroRecibo Then
        MsgBox "Nro de Recibo Duplicado", vbInformation, "Atencion"
        Exit Sub
    End If
End If



' =====================================================
' Grabado del recibo por SP: sp_ingreso_recibos
' (alta o modificacion en Ctacte; Tipo = 7)
' El nro de recibo y sucursal vienen del formulario,
' formateados "0000" / "00000000" igual que el legacy.
' Cuando flato = 0 el SP refresca los datos del cliente.
' Devuelve @IdComprobante para continuar el proceso
' (FactXReci, GuardoCheques, opbancoRC, impresion, etc.)
' =====================================================
Dim cmd As New ADODB.Command

conn.BeginTrans
transaccion = True
With cmd

    Set .ActiveConnection = conn

    .CommandType = adCmdStoredProc
    .CommandText = "sp_ingreso_recibos"

    ' ===== El orden de los parametros DEBE ser el mismo que el del SP =====
    .Parameters.Append .CreateParameter("@Fecha", adDate, adParamInput, , CDate(Me.textfecha.Text))
    .Parameters.Append .CreateParameter("@NroSuc", adVarChar, adParamInput, 50, Format(Me.TextNroSuc.Text, "0000"))
    .Parameters.Append .CreateParameter("@NroCompbte", adVarChar, adParamInput, 20, Format(Me.TextNroRecibo.Text, "00000000"))
    .Parameters.Append .CreateParameter("@Codigo", adInteger, adParamInput, , Val(Me.lblcodigocliente.Caption))
    .Parameters.Append .CreateParameter("@Nombre", adVarChar, adParamInput, 100, Me.lblnombrecliente.Caption)
    .Parameters.Append .CreateParameter("@NroCuit", adVarChar, adParamInput, 50, IIf(lblcuitprov.Caption <> "", lblcuitprov.Caption, "."))
    .Parameters.Append .CreateParameter("@IDCliente", adInteger, adParamInput, , IdClientex)
    .Parameters.Append .CreateParameter("@Total", adDouble, adParamInput, , CDbl(Me.lbltotal.Caption))
    .Parameters.Append .CreateParameter("@RetenSuss", adDouble, adParamInput, , CDbl(Me.lblsuss.Caption))
    .Parameters.Append .CreateParameter("@RetenIva", adDouble, adParamInput, , CDbl(Me.lblIVA.Caption))
    .Parameters.Append .CreateParameter("@RetenIBR", adDouble, adParamInput, , CDbl(Me.lbliibb.Caption))
    .Parameters.Append .CreateParameter("@Retengan", adDouble, adParamInput, , CDbl(Me.lblgan.Caption))
    .Parameters.Append .CreateParameter("@CondVta", adVarChar, adParamInput, 50, "Cta.Cte.")
    .Parameters.Append .CreateParameter("@Efectivo", adDouble, adParamInput, , CDbl(Me.EtiEfectivo.Caption))
    .Parameters.Append .CreateParameter("@BancoEnt", adDouble, adParamInput, , CDbl(Me.Etibanco.Caption))
    .Parameters.Append .CreateParameter("@VendFact", adInteger, adParamInput, , Idvendedor)
    .Parameters.Append .CreateParameter("@Cheques", adDouble, adParamInput, , CDbl(Me.EtiCheques.Caption))
    .Parameters.Append .CreateParameter("@Flato", adInteger, adParamInput, , lblflato.BorderStyle)
    .Parameters.Append .CreateParameter("@Observ", adVarChar, adParamInput, 200, IIf(FormOTROSDATOSRECIBOS.txtobrecibos.Text = "", "", FormOTROSDATOSRECIBOS.txtobrecibos.Text))
    .Parameters.Append .CreateParameter("@Ob3", adVarChar, adParamInput, 200, Lsql)
    .Parameters.Append .CreateParameter("@ModifId", adInteger, adParamInput, , IIf(lModificacion = True, idcomprobante, 0))
    .Parameters.Append .CreateParameter("@IdComprobante", adInteger, adParamOutput)

    .Execute , , adExecuteNoRecords

    idcomprobante = .Parameters("@IdComprobante").Value

End With



If optxrecibo.Value = True Then
    Call FactXReci(idcomprobante)
Else
    'ElseIf optprorateado.Value = True Then
    Call FXRECIPRORRATEO(idcomprobante)
End If

Call GuardoCheques(idcomprobante)

If CLng(idbanco.Caption) > 0 Then
    Call opbancoRC(idcomprobante)
End If



Set cmd = New ADODB.Command
With cmd
    Set .ActiveConnection = conn
    .CommandType = adCmdStoredProc
    .CommandText = "dbo.sp_caja_validar_recibo"
    .Parameters.Append .CreateParameter("@IdRecibo", adInteger, adParamInput, , idcomprobante)
    .Execute , , adExecuteNoRecords
End With

If lModificacion = False Then
    Call IncrementoComprobante
End If




conn.CommitTrans
transaccion = False
MsgBox "La operación finalizó exitosamente", vbInformation, "Aviso"


'If mostrarNrointernossn(idcomprobante) Then
'    MsgBox "Ingrese el Nro Interno de cheques", vbInformation, "Aviso"
'End If


If lblflato.BorderStyle = 0 Then
    If idcomprobante = 0 Then
        Exit Sub
    End If
    With FormRPTPRINTRECIBOS
        .lblIDCpte.Caption = idcomprobante
        .Show vbModal
    End With
Else
    Dim i2 As Integer
    reimpr = False
    OPIMPRIMIR = "Recibos"
    frmOpImprecionfact.Show vbModal
    If OPIMPRIMIR = "Recibos" Then
        For i2 = 1 To CANTIMPRIMIR
            Call ImprimirRecibos
        Next i2
    End If
End If



Call Limpio
Call InitGrid
Call EnableEdit(False)
SSTab1.Tab = 0
cmdnuevo.SetFocus




Exit Sub
ErrorGuardar:
    mensaje = Err.Description
    On Error Resume Next
    If transaccion Then conn.RollbackTrans
    MsgBox mensaje, vbExclamation, "No se completo el recibo"
End Sub


Private Sub cmdlimpiar_Click()
Dim strMsg As String
    strMsg = "¿Está seguro que desea anular los cheques ingresados?"
    If MsgBox(strMsg, vbYesNo + vbQuestion, "Atención") = vbYes Then
        Call ClearGrid(GridCheques)
        txtFecha.Text = ""
        txtdiferido.Text = ""
        txtnrocheque.Text = ""
        txtbanco.Text = ""
        txtImporte.Text = ""
        txtcuitcheq.Text = ""
        
        
        Call SumarTotales
        txtFecha.SetFocus
    End If
End Sub

Private Sub cmdnuevo_Click()

Call Limpio
Call EnableEdit(True)
Call EditarLinea(True)


lModificacion = False
Call InitGrid

textfecha.Text = Date
'TextNroSuc.SetFocus
SSTab1.TabEnabled(1) = False
Command2.Enabled = True

Call CargarNroSUCXUsuarioPuesto




TextACobrar.Enabled = False
SSTab1.Tab = 0
Command2.SetFocus

End Sub


Private Sub cmdretenciones_Click()
FormIngReten.Show vbModal
End Sub





Private Sub Command1_Click()

'MsgBox Mid(Me.Grd.TextMatrix(1, 11), 1, 2)

'MsgBox Len(Trim$(Me.Grd.TextMatrix(1, 11)))

'MsgBox Mid(Me.Grd.TextMatrix(1, 11), 0, Len(Trim$(Me.Grd.TextMatrix(1, 11))) - 1)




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


Private Sub Command2_Click()

OPIMPRIMIR = "BUSRECIBOSCLIENTES"
frmBUSCLIENTES.Show vbModal
OPIMPRIMIR = ""




'If Len(Trim$(lblcodigocliente.Caption)) > 0 Then
    
'    'Call asignarecibos
    
    
    
'    Call DetalleimputableRC
    
'    Frame1.Enabled = False
'    Me.textacobrar.Enabled = True
'    textacobrar.SetFocus
'End If

If Len(Trim$(lblcodigocliente.Caption)) > 0 Then
    
    
    'IdClientex = Me.lblcodigocliente.Caption
    
    'Call asignarecibos
    'Frame1.Enabled = False
    'Me.TextACobrar.Enabled = True
    'TextACobrar.SetFocus
    
    
    If tieneparacompensar(IdClientex) Then
        MsgBox "A T E N C I O N!!!!   el Cliente tiene un saldo a favor para descontar (compensar) ", vbInformation, "Atencion"
    End If
    
    
    
    
    'Call BUSQADDOS(IdClientex)
    
    If Me.optAdelanto.Value = False Then
        Call DetalleimputableRC
    End If
    
    'Frame1.Enabled = False
    
    
    optAdelanto.Enabled = False
    Command2.Enabled = False
    
    
    textfecha.Enabled = True
    TextNroSuc.Enabled = True
    TextNroRecibo.Enabled = True
    
    
    
    
    
    
    
    
    Me.TextACobrar.Enabled = True
    TextACobrar.SetFocus
    
    If Me.optAdelanto.Value = True Or Me.optprorateado.Value = True Then
        Me.txtINGTotalRC.SetFocus
    End If


End If








End Sub

Private Sub Form_Activate()
If lFirstActivate = True Then
    
    lFirstActivate = False
    
    
    Call InitGrid
    Call SeteoGrillaCheques
    Call GrillaBusqueda
    Call configgrid
    
    Call veroptiones
    
    nlineagrid = 1
    Fila = 1
    
    Call Limpio
    Call EnableEdit(False)
    
    Me.TextACobrar.Enabled = False
    
    
    
    If lblOrigen.Caption = "cta_cte" Then
        Call Cargardatos(lblidbusctacte.Caption)
        SSTab1.TabEnabled(1) = True
        SSTab1.Tab = 1
        btnreimprimir.Enabled = True
        Me.btnModificacion.Enabled = True
        cmdborrareci.Enabled = True

    Else
        
        Me.SSTab1.Tab = 0
    
    End If

    
End If



End Sub




    
Private Sub Cargardatos(IDx As Long)
   

Dim sql As String
Dim i As Integer
    
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset



sql = "select * from ctacte where id=" & IDx            'grdbusqueda.TextMatrix(grdbusqueda.Row, 0)
rs.Open sql, conn, adLockOptimistic

If (rs.BOF And rs.EOF) = False Then
    idcomprobante = rs!Id
    TextNroSuc.Text = rs!NroSuc
    TextNroRecibo.Text = rs!nrocompbte
    textfecha.Text = rs!fecha
    Me.lblcodigocliente.Caption = rs!codigo
    Me.lblnombrecliente.Caption = rs!Nombre
    Me.lblcuitprov.Caption = IIf(rs!NroCuit <> "", rs!NroCuit, ".")
    EtiEfectivo.Caption = Format(rs!efectivo, fmtIMPORTE2)
    EtiCheques.Caption = Format(rs!cheques, fmtIMPORTE2)
    lbltotal.Caption = Format(rs!total, fmtIMPORTE2)
    lblgan.Caption = Format(rs!Retengan, fmtIMPORTE2)
    lbliibb.Caption = Format(rs!retenibr, fmtIMPORTE2)
    lblsuss.Caption = Format(rs!retensuss, fmtIMPORTE2)
    lblIVA.Caption = Format(rs!reteniva, fmtIMPORTE2)
    'Me.lblnombprovincia.Caption = IIf(IsNull(rs!ProvinciaIIBB), "", rs!ProvinciaIIBB)
    Me.TextACobrar.Text = Format(rs!total, fmtIMPORTE2)
    FormOTROSDATOSRECIBOS.txtobrecibos.Text = IIf(IsNull(rs!Observ), "", rs!Observ)
    Etibanco.Caption = Format(rs!BANCOENT, fmtIMPORTE2)
    IdClientex = rs!idcliente

End If
rs.Close
indice = 1

sql = "select * from factxreci where idrecibo=" & idcomprobante     'grdbusqueda.TextMatrix(grdbusqueda.Row, 0)
rs.Open sql, conn, adLockOptimistic

If (rs.BOF And rs.EOF) = False Then
    rs.MoveFirst
    Do While Not rs.EOF
        ListView1.ListItems.Add , , ""
        ListView1.ListItems(indice).SubItems(1) = rs!Idcompbte
        ListView1.ListItems(indice).SubItems(2) = rs!fecha
        ListView1.ListItems(indice).SubItems(3) = IIf(IsNull(rs!TipoComp), "", rs!TipoComp)
        ListView1.ListItems(indice).SubItems(4) = IIf(rs!NroFactura <> "", rs!NroFactura, "00000000")
        ListView1.ListItems(indice).SubItems(5) = Format(rs!importe, fmtIMPORTE2)
        ListView1.ListItems(indice).SubItems(6) = Format(rs.Fields!pagado, fmtIMPORTE2)
        
        'ListView1.ListItems(Indice).SubItems(7) = Format(rs.Fields!saldo - rs.Fields!SumaDePagado, fmtIMPORTE2)
        'ListView1.ListItems(Indice).SubItems(8) = Format(0, fmtIMPORTE2)
        
        indice = indice + 1
        ListView1.Refresh
        
        rs.MoveNext
    Loop
End If
rs.Close



SCheqT = 0
SCheqE = 0


sql = "select * from chequexreci where idrecibo=" & idcomprobante           ' grdbusqueda.TextMatrix(grdbusqueda.Row, 0)
rs.Open sql, conn, adLockOptimistic
If (rs.BOF And rs.EOF) = False Then
    rs.MoveFirst
    Do While Not rs.EOF
        i = i + 1
        GridCheques.TextMatrix(i, 1) = rs!tipo
        GridCheques.TextMatrix(i, 2) = rs!fecha
        GridCheques.TextMatrix(i, 3) = rs!FechaPagDif
        GridCheques.TextMatrix(i, 4) = rs!NroCheque
        GridCheques.TextMatrix(i, 5) = rs!CUIT
        GridCheques.TextMatrix(i, 6) = rs!Banco
        GridCheques.TextMatrix(i, 7) = Format(rs!importe, fmtIMPORTE2)
        GridCheques.TextMatrix(i, 8) = rs!Utilizado
        
        If rs!tipo = "Tercero" Then
            SCheqT = SCheqT + rs!importe
        Else
            SCheqE = SCheqE + rs!importe
        End If
        
        
'        If IsNull(rs!NroInterno) = False Then
'            If Not rs!NroInterno = 0 Then
'                GridCheques.TextMatrix(i, 9) = rs!NroInterno
'            End If
'        End If
        
        rs.MoveNext
    Loop
End If
rs.Close

lblCheqTerceros.Caption = Format(SCheqT, fmtIMPORTE2)
lblECheq.Caption = Format(SCheqE, fmtIMPORTE2)


'Dim SCheqT As Double
'Dim SCheqE As Double
'sql = " SELECT OperacionesBancarias.id, OperacionesBancarias.idop, OperacionesBancarias.DepExt, OperacionesBancarias.ImpEfectivo, OperacionesBancarias.IDbco, OperacionesBancarias.IDcta, Bancos.Descripcion, CuentasBancarias.NumeroDeCuenta " & _
      " FROM (OperacionesBancarias INNER JOIN Bancos ON OperacionesBancarias.IDbco = Bancos.Codigo) INNER JOIN CuentasBancarias ON OperacionesBancarias.IDcta = CuentasBancarias.Codigo " & _
      " WHERE (((OperacionesBancarias.idop)=" & grdbusqueda.TextMatrix(grdbusqueda.Row, 0) & " ) AND ((OperacionesBancarias.DepExt)='RC'))  "


sql = " SELECT OperacionesBancarias.id, OperacionesBancarias.idop, OperacionesBancarias.DepExt " & _
      " ,OperacionesBancarias.ImpEfectivo, OperacionesBancarias.IDbco " & _
      " ,OperacionesBancarias.IDcta, Bancos.Descripcion, CuentasBancarias.NumeroDeCuenta " & _
      " FROM (OperacionesBancarias " & _
      " INNER JOIN Bancos ON OperacionesBancarias.IDbco = Bancos.Codigo) " & _
      " INNER JOIN CuentasBancarias ON OperacionesBancarias.IDcta = CuentasBancarias.Codigo " & _
      " WHERE (((OperacionesBancarias.idop)=" & idcomprobante & " ) AND ((OperacionesBancarias.DepExt)='RC'))  "



rs.Open sql, conn, adLockOptimistic
If (rs.BOF And rs.EOF) = False Then
    idbanco.Caption = rs!IDbco
    idctabanco.Caption = rs!IDcta
    lblnombbanco.Caption = rs!descripcion & " - " & rs!NumeroDeCuenta
    Etibanco.Caption = rs!ImpEfectivo

End If
rs.Close





End Sub

Private Sub Form_Load()
    Dim i As Integer
    Me.BackColor = &H8000000F
    conn.ConnectionString = Connect
    conn.Open
    Call CenterWin(Me)
    lFirstActivate = True
    Call PieDeFormulario(Me)
End Sub
Private Sub Limpio()


SoloIngcheque = False


TextNroRecibo.Text = ""
TextNroSuc.Text = ""
ComboND.Text = ""

TextACobrar.Text = "0.00"


lblsaldo.Caption = Format(0, fmtIMPORTE2)

lblCheqTerceros.Caption = Format(0, fmtIMPORTE2)
lblECheq.Caption = Format(0, fmtIMPORTE2)
lblIVA.Caption = Format(0, fmtIMPORTE2)
lbliibb.Caption = Format(0, fmtIMPORTE2)
lblgan.Caption = Format(0, fmtIMPORTE2)
lblsuss.Caption = Format(0, fmtIMPORTE2)
lbltotal.Caption = Format(0, fmtIMPORTE2)
EtiEfectivo.Caption = Format(0, fmtIMPORTE2)
EtiCheques.Caption = Format(0, fmtIMPORTE2)
EtiSalAfavor.Caption = Format(0, fmtIMPORTE2)
txtINGTotalRC.Text = "0.00"
Me.Etibanco.Caption = Format(0, fmtIMPORTE2)
Me.lblnombbanco.Caption = ""
Me.lblcodigocliente.Caption = ""
Me.lblnombrecliente.Caption = ""
Me.lblcuitprov.Caption = ""
Me.lblnombprovincia.Caption = ""
Me.ListView1.ListItems.Clear
FormOTROSDATOSRECIBOS.txtobrecibos.Text = ""
textfecha.Text = ""
txtFecha.Text = ""
txtdiferido.Text = ""
txtbanco.Text = ""
txtcuitcheq.Text = ""
txtImporte.Text = ""
txtnrocheque.Text = ""
lbladelanto.Caption = ""


With CmbTipoCheq
    .Clear
    '.AddItem ""
    '.ItemData(.NewIndex) = 0
    .AddItem "Tercero"
    .ItemData(.NewIndex) = 0
    .AddItem "Echeq"
    .ItemData(.NewIndex) = 1
End With





idcomprobante = 0

IdClientex = 0
Idvendedor = 0
comixvend = 0




optxrecibo.Value = True




nlineagrid = 1

Fila = 1

Call ClearGrid(GridCheques)



End Sub
Private Sub SeteoGrillaCheques()
    GridCheques.Row = 0
    
    
    GridCheques.Cols = 10
    
    '------------------
    'Ancho de columnas.
    '------------------
    
    
    
    GridCheques.ColWidth(0) = 100
    GridCheques.ColWidth(1) = 1300
    GridCheques.ColWidth(2) = 1300
    GridCheques.ColWidth(3) = 1200
    GridCheques.ColWidth(4) = 1800
    GridCheques.ColWidth(5) = 2000
    GridCheques.ColWidth(6) = 2800
    GridCheques.ColWidth(7) = 1200
    GridCheques.ColWidth(8) = 0
    GridCheques.ColWidth(9) = 0
    '-------------------
    'Nombre de columnas.
    '-------------------
    GridCheques.Col = 0
    GridCheques.Text = ""
    GridCheques.Col = 1
    GridCheques.Text = "Tipo_Cheq"
    
    GridCheques.Col = 2
    GridCheques.Text = "Fecha"
    
    GridCheques.Col = 3
    GridCheques.Text = "F.Pago Dif."
    
    GridCheques.Col = 4
    GridCheques.Text = "Nº Cheque"
    
    GridCheques.Col = 5
    GridCheques.Text = "CUIT"
    
    GridCheques.Col = 6
    GridCheques.Text = "Banco"
    
    GridCheques.Col = 7
    GridCheques.Text = "Importe"
    
    GridCheques.Col = 8
    GridCheques.Text = "UtilizadoSN"
    
    GridCheques.Col = 9
    GridCheques.Text = "N°Int"
    
    GridCheques.Rows = 100

    GridCheques.ColAlignment(8) = 7
    
    
            



End Sub



Private Sub nrorecibo(i As Integer)

Dim sql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

'sql = " SELECT Nrofact.Tipo, Nrofact.Sucursal, Nrofact.Compbte, Nrofact.NroFact, Nrofact.Flato " & _
      " From Nrofact WHERE   Nrofact.Tipo = 15  AND  Nrofact.Flato =  " & CInt(Me.lblflato.BorderStyle)
    

sql = " SELECT Nrofact.Tipo, Nrofact.Sucursal, Nrofact.Compbte, Nrofact.NroFact, Nrofact.Flato " & _
      " From Nrofact WHERE  id = " & i

rs.Open sql, conn, adLockOptimistic
    If (rs.EOF And rs.BOF) = False Then
        TextNroSuc.Text = Format(rs.Fields!sucursal, "0000")
        TextNroRecibo.Text = Format(rs!Nrofact, "00000000")
    End If
rs.Close

    
    
    
    
    
    
    
End Sub




Private Sub Form_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)
lblflato.Caption = ""
End Sub

Private Sub Form_Unload(Cancel As Integer)
    On Error Resume Next
    
    'Unload frmIBProveedorIIBBCompras
    
    conn.Close

End Sub

Private Sub grdbusqueda_DblClick()

If grdbusqueda.Rows > 1 Then
    
    Call Limpio
    Call InitGrid
    
    Call Cargardatos(grdbusqueda.TextMatrix(grdbusqueda.Row, 0))
    
    SSTab1.TabEnabled(1) = True
    SSTab1.Tab = 0
    
    btnreimprimir.Enabled = True
    Me.btnModificacion.Enabled = True
    cmdborrareci.Enabled = True
    
    
    
End If

End Sub


Private Sub lblcodigocliente_Change()

'If Len(Trim$(lblcodigocliente.Caption)) > 0 Then
'    Call asignarecibos
'End If

End Sub

Private Sub lblflato_Click()


'If lblflato.BorderStyle = 0 Then
'    lblflato.BorderStyle = 1
'Else
'    lblflato.BorderStyle = 0
'End If



    
    If lblflato.BorderStyle = 1 Then
        lblflato.BorderStyle = 0
        BackColor = &H8000000F
    Else
        lblflato.BorderStyle = 1
        BackColor = &H80&
    End If
    




End Sub

Private Sub lblflato_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)
lblflato.Caption = "*"
End Sub

Private Sub ListView1_Click()

'If Me.ListView1.SelectedItem.Checked = True Then
'    ListView1.SelectedItem.SubItems(8) = Format(ListView1.SelectedItem.ListSubItems(7), fmtIMPORTE2)
'    'ListView1.ListItems(Indice).SubItems(7) = Format(rs.Fields!total - saldo, fmtIMPORTE2)
'End If






End Sub

Private Sub ListView1_DblClick()




If Me.ListView1.SelectedItem.Checked = True And CDbl(Me.ListView1.SelectedItem.SubItems(8)) > 0 And Me.ListView1.SelectedItem.SubItems(3) = "S. Ant." Then
    'frmINGIMPORTEACOBRAR.txtimportepaga.Text = Me.ListView1.SelectedItem.SubItems(8)
    'frmINGIMPORTEACOBRAR.Show vbModal
    'Call marcapagos
End If



If ListView1.ListItems(ListView1.SelectedItem.Index).Checked = True Then
    
    With frmINGPAGODEMASOP
        .lblDestino.Caption = "INGDineroRC"
        .txtvalortasa.Text = Format(ListView1.ListItems(ListView1.SelectedItem.Index).SubItems(8), fmtIMPORTE2)
        .Show vbModal
    End With
    
    
    'Call marcaFCOP
    'Call TotalesdeOP
    
    Call marcapagos

End If









End Sub

Private Sub ListView1_ItemCheck(ByVal Item As MSComctlLib.ListItem)
    Call marcapagos
End Sub

Private Sub optAdelanto_Click()

Call veroptiones


End Sub

Private Sub optprorateado_Click()
Call veroptiones


End Sub

Private Sub optxrecibo_Click()

Call veroptiones

End Sub

Private Sub SSTab1_Click(PreviousTab As Integer)
If SSTab1.Tab = 1 And lInEdit = True Then
    Call SumarTotales
    txtFecha.SetFocus
End If
End Sub

Private Sub SSTab1_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)
lblflato.Caption = ""
End Sub



Private Sub TextACobrar_GotFocus()

    TextACobrar.SelStart = 0
    TextACobrar.SelLength = Len(TextACobrar.Text)



End Sub

Private Sub textacobrar_KeyPress(KeyAscii As Integer)

Dim tx As Double

If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then

Else
    If KeyAscii = 13 And IsNumeric(TextACobrar.Text) Then
        KeyAscii = 0
        tx = CDbl(Me.TextACobrar.Text)
        
        
        If lModificacion = True Then
            With Grd
                Fila = 0
                For Fila = 1 To Me.Grd.Rows - 1
                    Grd.TextMatrix(Fila, 10) = Format(0, fmtIMPORTE2)
                    Grd.TextMatrix(Fila, 8) = Format(0, fmtIMPORTE2)
                    Grd.TextMatrix(Fila, 9) = CDbl(Grd.TextMatrix(Fila, 5)) - CDbl(Grd.TextMatrix(Fila, 8))
                    Grd.TextMatrix(Fila, 9) = Format(Grd.TextMatrix(Fila, 9), fmtIMPORTE2)
                
                Next Fila
            End With
        End If
        
        
        
        
        
        
        
        
        
        With Grd
            Fila = 0
            For Fila = 1 To Me.Grd.Rows - 1
                If CDbl(Grd.TextMatrix(Fila, 9)) >= tx Then
                    Grd.TextMatrix(Fila, 10) = tx
                    'Grd.TextMatrix(Fila, 12) = CDbl(Grd.TextMatrix(Fila, 12)) + (CDbl(TextACobrar.Text) * PorcVend) / 100
                    
                    If IsNumeric(Grd.TextMatrix(Fila, 12)) = False Then
                        Grd.TextMatrix(Fila, 12) = 0
                    End If
                    
                    Grd.TextMatrix(Fila, 12) = ((tx * CDbl(Me.Grd.TextMatrix(Fila, 11))) / 100)
                    
                    Grd.TextMatrix(Fila, 10) = Format(Grd.TextMatrix(Fila, 10), fmtIMPORTE2)
                        
                    Grd.Row = Fila
                    Grd.Col = 10
                    Grd.CellAlignment = 7
                    Grd.TextMatrix(Fila, 12) = Format(Grd.TextMatrix(Fila, 12), fmtIMPORTE2)
                    
                    Grd.Row = Fila
                    Grd.Col = 12
                    Grd.CellAlignment = 7
                        
                    tx = 0
                Else
                    Grd.TextMatrix(Fila, 10) = Grd.TextMatrix(Fila, 9)
                    'Grd.TextMatrix(Fila, 12) = 0 'CDbl(Grd.TextMatrix(fila, 12)) + (CDbl(Grd.TextMatrix(fila, 10)) * PorcVend) / 100
                    
                    If IsNumeric(Grd.TextMatrix(Fila, 12)) = False Then
                        Grd.TextMatrix(Fila, 12) = 0
                    End If
                    
                    Grd.TextMatrix(Fila, 12) = (CDbl(Grd.TextMatrix(Fila, 10)) * CDbl(Grd.TextMatrix(Fila, 11))) / 100
                    
                    
                    tx = tx - CDbl(Grd.TextMatrix(Fila, 10))
                    
                    Grd.Row = Fila
                    Grd.Col = 10
                    Grd.CellAlignment = 7
                    Grd.TextMatrix(Fila, 12) = Format(Grd.TextMatrix(Fila, 12), fmtIMPORTE2)
                        
                    Grd.Row = Fila
                    Grd.Col = 12
                    Grd.CellAlignment = 7
                End If
            
            
            Next Fila
        End With
        
        
        
        Call SumarTotales
        SSTab1.TabEnabled(1) = True
        TextACobrar.Enabled = False
        Me.BtnSiguiente.SetFocus
    Else
        KeyAscii = 0
    End If
End If


End Sub


Private Sub textFecha_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
  'textfecha = Format(Now, "dd/mm/yyyy")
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

Private Sub TextNroRecibo_KeyPress(KeyAscii As Integer)

If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then
Else
    KeyAscii = 0
End If

End Sub

Private Sub TextNroRecibo_LostFocus()
    If TextNroRecibo.Text <> "" Then
        TextNroRecibo.Text = Format(TextNroRecibo.Text, "00000000")
    End If
End Sub

Private Sub TextNroSuc_GotFocus()

With TextNroSuc
    .SelStart = 0
    .SelLength = Len(.Text)
End With


End Sub

Private Sub TextNroSuc_LostFocus()
    If TextNroSuc.Text <> "" Then
        TextNroSuc.Text = Format(TextNroSuc.Text, "0000")
    End If
End Sub


Private Sub CheckHotKeys(KeyCode)
    Select Case KeyCode
        Case 38 ' Up
            If nlineagrid > 1 Then
                EditarLinea False
                nlineagrid = nlineagrid - 1
                EditarLinea True
            End If
        
        Case 40 ' Down
            If nlineagrid <= 48 Then
                EditarLinea False
                nlineagrid = nlineagrid + 1
                EditarLinea True
            Else
                MsgBox "Se ha llegado al final del comprobante", vbOKOnly + vbInformation, "Atenciom"
            End If
    End Select
End Sub


Private Sub EditarLinea(lEdit As Boolean)
Dim toplinea As Integer

    toplinea = 8
    
    'If nLineaGrid > toplinea Then
     '    MsgBox "Solo se pueden ingresar" & toplinea & "Itemns por factura", vbOKOnly + vbInformation, KATENCION
     '   nLineaGrid = toplinea
    'End If
    
    
    With GridCheques
        If lEdit Then
            SetPositionAndValue_cmb CmbTipoCheq, nlineagrid, 1
            SetPositionAndValue txtFecha, nlineagrid, 2
            SetPositionAndValue txtdiferido, nlineagrid, 3
            SetPositionAndValue txtnrocheque, nlineagrid, 4
            SetPositionAndValue txtcuitcheq, nlineagrid, 5
            SetPositionAndValue txtbanco, nlineagrid, 6
            SetPositionAndValue txtImporte, nlineagrid, 7
        Else
            .TextMatrix(nlineagrid, 1) = CmbTipoCheq.Text
            .TextMatrix(nlineagrid, 2) = txtFecha.Text
            .TextMatrix(nlineagrid, 3) = txtdiferido.Text
            .TextMatrix(nlineagrid, 4) = txtnrocheque.Text
            .TextMatrix(nlineagrid, 5) = txtcuitcheq.Text
            .TextMatrix(nlineagrid, 6) = txtbanco.Text
            .TextMatrix(nlineagrid, 7) = txtImporte.Text
       
       End If
    End With
    
    
    CmbTipoCheq.Visible = lEdit
    txtFecha.Visible = lEdit
    txtdiferido.Visible = lEdit
    txtnrocheque.Visible = lEdit
    txtbanco.Visible = lEdit
    txtImporte.Visible = lEdit
    txtcuitcheq.Visible = lEdit
    
    
    If lEdit And lInEdit Then
        'txtfecha.SetFocus
        Me.CmbTipoCheq.SetFocus
    End If
End Sub


Private Sub SetPositionAndValue(Obj As Object, nLinea As Long, nCol As Long)
Dim OldRow As Long
Dim OldCol As Long

    With GridCheques
        OldCol = .Col
        OldRow = .Row
        
        .Row = nLinea
        .Col = nCol
        
        Obj.Top = .CellTop + .Top
        Obj.Left = .CellLeft + .Left
        Obj.Width = .CellWidth
        Obj.Text = .Text
        
        .Row = OldRow
        .Col = OldCol
    End With
End Sub



Private Sub txtbanco_DblClick()

OPIMPRIMIR = "Bco_Reci"
frmAMBBancos.Show vbModal
OPIMPRIMIR = ""

If Len(Trim$(Me.txtbanco.Text)) > 0 Then
    txtImporte.SetFocus
End If


End Sub

Private Sub txtbanco_KeyDown(KeyCode As Integer, Shift As Integer)
CheckHotKeys KeyCode
End Sub

Private Sub txtbanco_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    txtImporte.SetFocus
ElseIf KeyAscii = 27 Then
    txtnrocheque.SetFocus
End If
End Sub

Private Sub txtbuscofecha_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
  txtbuscofecha = Format(Now, "dd/mm/yyyy")
 Else
    KeyAscii = fmtFecha(txtbuscofecha, KeyAscii)
 End If
End Sub


Private Sub txtbuscoop_LostFocus()
txtbuscoop.Text = Format(txtbuscoop.Text, "00000000")
End Sub

Private Sub txtBusNroSUCRC_LostFocus()

With txtBusNroSUCRC
    If .Text <> "" Then
        .Text = Format(.Text, "0000")
    End If
End With


End Sub

Private Sub txtcuitcheq_KeyDown(KeyCode As Integer, Shift As Integer)
CheckHotKeys KeyCode
End Sub

Private Sub txtcuitcheq_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
    txtbanco.SetFocus
ElseIf KeyAscii = 27 Then
    Me.txtcuitcheq.SetFocus
End If


End Sub

Private Sub txtcuitcheq_LostFocus()


If Not Me.txtcuitcheq.Text = "0" Then
    txtcuitcheq.Text = Format(txtcuitcheq.Text, "##-########-#")
End If


Dim cuitcorrecto As Boolean

cuitcorrecto = ValidarCUIT(Me.txtcuitcheq.Text)

If Me.txtcuitcheq.Text <> "" Then
    If Not Me.txtcuitcheq.Text = "0" Then
        If cuitcorrecto = False Then
            MsgBox "Cuit inválido", vbInformation, "Cuit"
            Me.txtcuitcheq.SetFocus
        End If
    End If
End If





End Sub

Private Sub txtdiferido_KeyDown(KeyCode As Integer, Shift As Integer)
CheckHotKeys KeyCode
End Sub

Private Sub txtdiferido_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
  txtnrocheque.SetFocus
ElseIf KeyAscii = 27 Then
    txtFecha.SetFocus
Else
    KeyAscii = fmtFecha(txtdiferido, KeyAscii)
End If
End Sub

Private Sub txtfecha_KeyDown(KeyCode As Integer, Shift As Integer)
CheckHotKeys KeyCode
End Sub

Private Sub txtFecha_KeyPress(KeyAscii As Integer)


If KeyAscii = 13 Then
    txtFecha.Text = textfecha.Text
    txtdiferido.SetFocus
Else
    KeyAscii = fmtFecha(txtFecha, KeyAscii)
End If


End Sub

Private Sub txtImporte_GotFocus()

        txtImporte.SelStart = 0
        txtImporte.SelLength = Len(txtImporte.Text)


End Sub

Private Sub txtimporte_KeyDown(KeyCode As Integer, Shift As Integer)

If Len(Trim$(txtImporte.Text)) > 0 Then
    If IsNumeric(Me.txtImporte.Text) = False Then
        MsgBox "No es un dato valido"
        txtImporte.SelStart = 0
        txtImporte.SelLength = Len(txtImporte.Text)
        
        txtImporte.SetFocus
        
        Exit Sub
    End If
End If

CheckHotKeys KeyCode


End Sub

Private Sub txtimporte_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    
    If IsNumeric(Me.txtImporte.Text) = False Then
        MsgBox "No es un dato valido"
        Exit Sub
    End If
    
    EditarLinea False
    nlineagrid = nlineagrid + 1
    EditarLinea True
    Call SumarTotales
ElseIf KeyAscii = 27 Then
    txtbanco.SetFocus
End If
End Sub

Private Sub txtINGTotalRC_GotFocus()


    txtINGTotalRC.SelStart = 0
    txtINGTotalRC.SelLength = Len(txtINGTotalRC.Text)



End Sub

Private Sub txtINGTotalRC_KeyPress(KeyAscii As Integer)


If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then

Else
    If KeyAscii = 13 And IsNumeric(TextACobrar.Text) Then
        KeyAscii = 0
        Me.btnADDINGTOTAL.SetFocus
    
    End If

End If

End Sub

Private Sub txtINGTotalRC_LostFocus()

If IsNumeric(txtINGTotalRC.Text) = False Then
    MsgBox "Error de dato"
    txtINGTotalRC.SetFocus
    
End If


End Sub

Private Sub txtnrocheque_KeyDown(KeyCode As Integer, Shift As Integer)
CheckHotKeys KeyCode
End Sub

Private Sub txtnrocheque_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    
    Me.txtcuitcheq.SetFocus
    
    'txtbanco.SetFocus
ElseIf KeyAscii = 27 Then
    txtdiferido.SetFocus
End If
End Sub



Private Sub FactXReci(ByVal idrec As Long)

Dim i As Integer
Dim sql As String

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

'sql = "select * from ctacte"
'rs.Open sql, Conn, adOpenDynamic, adLockOptimistic
'--------------------------
'Facturas y N/D por Recibo.
'--------------------------


If lModificacion = True Then
    sql = "delete from factxreci where idrecibo=" & idrec
    conn.Execute (sql)
    'Exit Sub
End If


'For i = 1 To Me.ListView1.ListItems.Count
'    If Me.ListView1.ListItems(i).Checked = True Then
'        sql = "select * from factxreci"
'        Rs.Open sql, conn, adOpenDynamic, adLockOptimistic
'        With Me.ListView1
'            Rs.AddNew
'                Rs!IDrecibo = idrec
'                Rs!Nrosuc = Format(TextNroSuc.Text, "0000")
'                Rs!NroCompbte = Format(TextNroRecibo.Text, "00000000")
'                Rs!IDCompbte = .ListItems(i).SubItems(1)        '.TextMatrix(i, 0)
'                Rs!Fecha = .ListItems(i).SubItems(2)         '.TextMatrix(i, 1)
'                Rs!TipoComp = .ListItems(i).SubItems(3)    ' .TextMatrix(i, 2)
'                Rs!NroFactura = .ListItems(i).SubItems(4)       '      IIf(.TextMatrix(i, 3) = "", 0, .TextMatrix(i, 3))
'                'rs!FechaVtoFactura = .TextMatrix(i, 4)
'                Rs!Importe = .ListItems(i).SubItems(5)     ' .TextMatrix(i, 5)
'                Rs!Acobrar = .ListItems(i).SubItems(7)    ' .TextMatrix(i, 9)
'                Rs!DesPPago = 0 'CDbl(Mid(Me.Grd.TextMatrix(1, 11), 1, 2))
'                Rs!CCDescuento = 0 '.TextMatrix(i, 7)
'                Rs!pagado = .ListItems(i).SubItems(8)    '  .TextMatrix(i, 10)
'                Rs!PorcVendedor = 0  '.TextMatrix(i, 11)
'                Rs!ImpVendedor = 0  'CDbl(.TextMatrix(i, 12))
'                Rs!Codvendedor = 0 '.TextMatrix(i, 13)
'                Rs!RetIva = 0
'                Rs!retgan = 0
'                Rs!RetIBr = 0
'                Rs!retsuss = 0
'                Rs!codcte = Me.lblcodigocliente.Caption
'                Rs!FechaRecibo = TextFecha.Text
'                Rs!Idcli = IdClientex
'            Rs.Update
'        End With
'        Rs.Close
'    End If
'Next i

If lModificacion = False Then
    For i = 1 To Me.ListView1.ListItems.Count
        If Me.ListView1.ListItems(i).Checked = True Then
            sql = "select * from factxreci"
            rs.Open sql, conn, adOpenDynamic, adLockOptimistic
            With Me.ListView1
                rs.AddNew
                    rs!idRecibo = idrec
                    rs!NroSuc = Format(TextNroSuc.Text, "0000")
                    rs!nrocompbte = Format(TextNroRecibo.Text, "00000000")
                    rs!Idcompbte = .ListItems(i).SubItems(1)        '.TextMatrix(i, 0)
                    rs!fecha = .ListItems(i).SubItems(2)         '.TextMatrix(i, 1)
                    rs!TipoComp = .ListItems(i).SubItems(3)    ' .TextMatrix(i, 2)
                    rs!NroFactura = .ListItems(i).SubItems(4)       '      IIf(.TextMatrix(i, 3) = "", 0, .TextMatrix(i, 3))
                    'rs!FechaVtoFactura = .TextMatrix(i, 4)
                    rs!importe = .ListItems(i).SubItems(5)     ' .TextMatrix(i, 5)
                    rs!Acobrar = .ListItems(i).SubItems(7)    ' .TextMatrix(i, 9)
                    rs!DesPPago = 0 'CDbl(Mid(Me.Grd.TextMatrix(1, 11), 1, 2))
                    rs!CCDescuento = 0 '.TextMatrix(i, 7)
                    rs!pagado = .ListItems(i).SubItems(8)    '  .TextMatrix(i, 10)
                    rs!PorcVendedor = 0  '.TextMatrix(i, 11)
                    rs!ImpVendedor = 0  'CDbl(.TextMatrix(i, 12))
                    rs!Codvendedor = 0 '.TextMatrix(i, 13)
                    rs!RetIVA = 0
                    rs!retgan = 0
                    rs!RetIBr = 0
                    rs!retsuss = 0
                    rs!codcte = Me.lblcodigocliente.Caption
                    rs!FechaRecibo = textfecha.Text
                    rs!IdCli = IdClientex
                rs.Update
            End With
            rs.Close
        End If
    Next i

Else
    
    For i = 1 To Me.ListView1.ListItems.Count
        If IsNumeric(ListView1.ListItems(i).SubItems(6)) = True Then
            
            sql = "select * from factxreci"
            rs.Open sql, conn, adOpenDynamic, adLockOptimistic
            
            With Me.ListView1
                rs.AddNew
                    rs!idRecibo = idrec
                    rs!NroSuc = Format(TextNroSuc.Text, "0000")
                    rs!nrocompbte = Format(TextNroRecibo.Text, "00000000")
                    rs!Idcompbte = .ListItems(i).SubItems(1)        '.TextMatrix(i, 0)
                    rs!fecha = .ListItems(i).SubItems(2)         '.TextMatrix(i, 1)
                    rs!TipoComp = .ListItems(i).SubItems(3)    ' .TextMatrix(i, 2)
                    rs!NroFactura = .ListItems(i).SubItems(4)       '      IIf(.TextMatrix(i, 3) = "", 0, .TextMatrix(i, 3))
                    'rs!FechaVtoFactura = .TextMatrix(i, 4)
                    rs!importe = .ListItems(i).SubItems(5)     ' .TextMatrix(i, 5)
                    rs!Acobrar = CDbl(.ListItems(i).SubItems(6))                      ' .ListItems(i).SubItems(7)
                    rs!DesPPago = 0
                    rs!CCDescuento = 0
                    rs!pagado = .ListItems(i).SubItems(6)
                    rs!PorcVendedor = 0
                    rs!ImpVendedor = 0
                    rs!Codvendedor = 0
                    rs!RetIVA = 0
                    rs!retgan = 0
                    rs!RetIBr = 0
                    rs!retsuss = 0
                    rs!codcte = Me.lblcodigocliente.Caption
                    rs!FechaRecibo = textfecha.Text
                    rs!IdCli = IdClientex
                rs.Update
            End With
            rs.Close
        End If
    Next i

End If

End Sub





Private Sub FXRECIPRORRATEO(ByVal idrec As Long)

Dim i As Integer
Dim sql As String

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

'sql = "select * from ctacte"
'rs.Open sql, Conn, adOpenDynamic, adLockOptimistic
'--------------------------
'Facturas y N/D por Recibo.
'--------------------------


If lModificacion = True Then
    sql = "delete from factxreci where idrecibo=" & idrec
    conn.Execute (sql)
    
    'Exit Sub
    
End If

For i = 1 To Me.ListView1.ListItems.Count
    'If Me.ListView1.ListItems(i).Checked = True Then
    If CDbl(ListView1.ListItems(i).SubItems(8)) > 0 Then
        sql = " select * from factxreci "
        rs.Open sql, conn, adOpenDynamic, adLockOptimistic
        With Me.ListView1
            rs.AddNew
                rs!idRecibo = idrec
                rs!NroSuc = Format(TextNroSuc.Text, "0000")
                rs!nrocompbte = Format(TextNroRecibo.Text, "00000000")
                rs!Idcompbte = .ListItems(i).SubItems(1)        '.TextMatrix(i, 0)
                rs!fecha = .ListItems(i).SubItems(2)         '.TextMatrix(i, 1)
                rs!TipoComp = .ListItems(i).SubItems(3)    ' .TextMatrix(i, 2)
                rs!NroFactura = .ListItems(i).SubItems(4)       '      IIf(.TextMatrix(i, 3) = "", 0, .TextMatrix(i, 3))
                'rs!FechaVtoFactura = .TextMatrix(i, 4)
                rs!importe = .ListItems(i).SubItems(5)     ' .TextMatrix(i, 5)
                rs!Acobrar = .ListItems(i).SubItems(7)    ' .TextMatrix(i, 9)
                rs!DesPPago = 0 'CDbl(Mid(Me.Grd.TextMatrix(1, 11), 1, 2))
                rs!CCDescuento = 0 '.TextMatrix(i, 7)
                
                rs!pagado = .ListItems(i).SubItems(8)    '  .TextMatrix(i, 10)
                
                rs!PorcVendedor = 0  '.TextMatrix(i, 11)
                rs!ImpVendedor = 0  'CDbl(.TextMatrix(i, 12))
                rs!Codvendedor = 0 '.TextMatrix(i, 13)
                rs!RetIVA = 0
                rs!retgan = 0
                rs!RetIBr = 0
                rs!retsuss = 0
                rs!codcte = Me.lblcodigocliente.Caption
                rs!FechaRecibo = textfecha.Text
                rs!IdCli = IdClientex
                
            rs.Update
        End With
        rs.Close
    End If
    
Next i


End Sub

Private Sub IncrementoComprobante()

Dim sql As String

sql = " UPDATE Nrofact set  Nrofact.NroFact =  Nrofact.NroFact + 1 where Nrofact.Tipo = 15 AND Nrofact.Sucursal =  " & CInt(Me.TextNroSuc.Text) & _
      " AND  Nrofact.flato = " & CInt(Me.lblflato.BorderStyle)

conn.Execute sql


End Sub

Private Sub GuardoCheques(ByVal Id As Long, Optional SoloCH As Boolean)

Dim i As Integer
Dim sql As String

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

If lModificacion = True Then
    sql = "delete from chequexreci where idrecibo=" & Id
    conn.Execute (sql)
End If

For i = 1 To GridCheques.Rows - 1
    With GridCheques
        If .TextMatrix(i, 7) <> "" Then
            sql = "select * from chequexreci"
            rs.Open sql, conn, adOpenDynamic, adLockOptimistic
            rs.AddNew
                
                rs!fecha = .TextMatrix(i, 2)
                rs!idRecibo = Id
                rs!FechaPagDif = .TextMatrix(i, 3)
                rs!FechaRecibo = Me.textfecha.Text
                rs!codigo = Me.lblcodigocliente.Caption
                rs!Cliente = Me.lblnombrecliente.Caption
                
                If SoloCH = False Then
                    rs!NroSuc = Format(TextNroSuc.Text, "0000")
                    rs!NroReci = Format(TextNroRecibo.Text, "00000000")
                Else
                    rs!NroSuc = Format(0, "0000")
                    rs!NroReci = Format(0, "00000000")
                End If
                
                rs!NroCheque = .TextMatrix(i, 4)
                rs!CUIT = .TextMatrix(i, 5)
                rs!Banco = .TextMatrix(i, 6)
                rs!importe = CDbl(.TextMatrix(i, 7))
                
                If lModificacion = True Then
                    rs!Utilizado = IIf(.TextMatrix(i, 8) = "", "N", .TextMatrix(i, 8))
                Else
                    rs!Utilizado = "N"
                End If
                
                rs.Fields!idcliente = IdClientex
                If SoloCH = True Then rs.Fields!IngSoloCheque = 1
                rs!tipo = .TextMatrix(i, 1)   ' "Terceros"
                rs!flato = lblflato.BorderStyle
                rs!NroInterno = 0
            rs.Update
            rs.Close
        End If
    End With
Next i
             
sql = "Select * from chequexreci where idrecibo = " & Id
rs.Open sql, conn, adOpenDynamic, adLockOptimistic
If (rs.BOF And rs.EOF) = False Then
    rs.MoveFirst
    Do While Not rs.EOF
        Call RegistrarMovimientoCheque(rs!Id, IIf(rs!tipo = "Tercero", 1, 2), CDate(rs!FechaRecibo), Id, 1)
        rs.MoveNext
    Loop
End If
rs.Close


End Sub

Sub InitGrid()
Dim s As Integer
    With Me.Grd
        .Clear
        .Cols = 16
        .Rows = 1
        
        .ColWidth(0) = 0
        .ColWidth(1) = 1100
        .ColWidth(2) = 500
        .ColWidth(3) = 1000
        .ColWidth(4) = 0
        .ColWidth(5) = 1200
        
        .ColWidth(6) = 0
        .ColWidth(7) = 0
        .ColWidth(8) = 1200
        .ColWidth(9) = 1200
        
        .ColWidth(10) = 1200
        .ColWidth(11) = 0
        .ColWidth(12) = 0
        .ColWidth(13) = 0
        .ColWidth(14) = 0
        .ColWidth(15) = 0
        
        
        
        .TextMatrix(0, 0) = "idfac"
        .TextMatrix(0, 1) = "Fecha"
        .TextMatrix(0, 2) = "Tipo"
        .TextMatrix(0, 3) = "Nro. "
        .TextMatrix(0, 4) = "Fech Vto"
        .TextMatrix(0, 5) = "Importe"
        
        .TextMatrix(0, 6) = "Des %"
        .TextMatrix(0, 7) = "C/Des"
        .TextMatrix(0, 8) = "Cobrado"
        .TextMatrix(0, 9) = "Resta"
        .TextMatrix(0, 10) = "A Imputar"
        
        
        
        .TextMatrix(0, 11) = "Viaj%"
        .TextMatrix(0, 12) = "Gan.Vend."
        .TextMatrix(0, 13) = "Cod Vend" ' no visible
        
        
        
        For s = 0 To 15
            .Row = 0
            .Col = s
            .CellFontBold = True
            .CellBackColor = vbCyan
        
        Next s

        
        
    End With
End Sub




Public Sub SumarTotales()

Dim nDesp As Long
Dim total As Double
Dim totalretenciones As Double
Dim totalcheque As Double
Dim TchqTercero As Double
Dim TEcheq As Double

total = 0
totalretenciones = 0
totalcheque = 0
TchqTercero = 0
TEcheq = 0

If Len(Trim$(Me.TextACobrar.Text)) = 0 Then
    TextACobrar = 0
End If

total = CDbl(Me.TextACobrar.Text)
totalretenciones = CDbl(Me.lblIVA.Caption) + CDbl(lblgan.Caption) + CDbl(lbliibb.Caption) + CDbl(lblsuss.Caption)

If totalretenciones > total Then
    MsgBox "Las retenciones ingresadas superan el valor del comprobante", vbInformation, "Aviso"
    Exit Sub
End If



For nDesp = 1 To GridCheques.Rows - 1
    If GridCheques.TextMatrix(nDesp, 7) <> "" Then
        If GridCheques.TextMatrix(nDesp, 1) = "Echeq" Then
            TEcheq = TEcheq + CDbl(GridCheques.TextMatrix(nDesp, 7))
        Else
            TchqTercero = TchqTercero + CDbl(GridCheques.TextMatrix(nDesp, 7))
        End If
        
        totalcheque = totalcheque + CDbl(GridCheques.TextMatrix(nDesp, 7))
    End If
Next





EtiEfectivo.Caption = total - totalretenciones - totalcheque - CDbl(Me.Etibanco.Caption)
EtiEfectivo.Caption = Format(EtiEfectivo.Caption, fmtIMPORTE2)

lblCheqTerceros.Caption = Format(TchqTercero, fmtIMPORTE2)
lblECheq.Caption = Format(TEcheq, fmtIMPORTE2)
EtiCheques.Caption = Format(totalcheque, fmtIMPORTE2)


'EtiSalAfavor.Caption = lblVAlorAfavor.Caption
lbltotal.Caption = Format(total, fmtIMPORTE2)

End Sub















Private Function deudorsaldo() As Double
'Dim d1 As Double
Dim i1 As Integer
For i1 = 1 To Grd.Rows - 1

deudorsaldo = deudorsaldo + CDbl(Me.Grd.TextMatrix(i1, 9))

Next i1

End Function



Private Sub ImprimirRecibos()
Dim Y As Single
Dim nMax, nDesp As Integer
Dim nRow As Integer

Y = 0
With Printer
    
    .PaperSize = vbPRPSA4
    .ScaleMode = vbCentimeters
    Printer.FontName = "Times New Roman"
    
    
    
    Printer.FontSize = 11
    Printer.FontBold = True
  
    Printer.CurrentY = 2
    Printer.CurrentX = 15.2
    
    Printer.Print Me.txtFecha.Text
    
    Printer.CurrentX = 15.2
    Printer.Print TextNroSuc.Text & "-" & TextNroRecibo.Text
    
    Printer.Print
    Printer.Print
    Printer.CurrentX = 1
    Printer.Print Repite("=", 85)
    
    Printer.Print
    Printer.CurrentX = 1
    Printer.Print Me.lblnombrecliente.Caption
  

    
    'Printer.CurrentX = 1
    'Printer.Print "Cuit: " & FormRecibo!DataCli.Recordset!cuit
    
    Printer.Print
    Printer.CurrentX = 1
    Printer.Print Repite("=", 85)

    Printer.CurrentX = 6
    Printer.Print "DETALLE DE COMPROBANTES CANCELADOS"
    Printer.Print
    
    Printer.CurrentX = 1
    Printer.Print "Fecha";
    Printer.CurrentX = 5.5
    Printer.Print "Nro comprob";
    Printer.CurrentX = 9.5
    Printer.Print "Importe";
    Printer.CurrentX = 13.5
    Printer.Print "Cancelado";
    Printer.CurrentX = 16.5
    Printer.Print "Saldo"
    
    Printer.CurrentX = cm
    Printer.Print Repite("-", 144)
        
        
    'sStr = ""
    'SumaDere = 0
    
    
    
    
    For nRow = 1 To Grd.Rows - 1
        If reimpr = False Then
            If CCur(Grd.TextMatrix(nRow, 10)) > 0 Then
                Printer.CurrentX = 1
                Printer.Print Grd.TextMatrix(nRow, 1);
            
                Printer.CurrentX = 5.5
                Printer.Print Grd.TextMatrix(nRow, 3);
                
                Printer.CurrentX = 9.5
                Printer.Print Grd.TextMatrix(nRow, 7);
            
                Printer.CurrentX = 13.5
                Printer.Print Grd.TextMatrix(nRow, 10);
            
                Dim Resto As Currency
                Resto = CCur(Grd.TextMatrix(nRow, 9)) - CCur(Grd.TextMatrix(nRow, 10))
            
                Printer.CurrentX = 16.5
                Printer.Print Resto
            End If
        Else
            Printer.CurrentX = 1
            Printer.Print Grd.TextMatrix(nRow, 1);
            Printer.CurrentX = 5.5
            Printer.Print Grd.TextMatrix(nRow, 3);
            Printer.CurrentX = 9.5
            Printer.Print Grd.TextMatrix(nRow, 7);
            Printer.CurrentX = 13.5
            Printer.Print Grd.TextMatrix(nRow, 8);
            Printer.CurrentX = 16.5
            Printer.Print Grd.TextMatrix(nRow, 9)
        End If
    Next nRow
        
            
    Printer.Print
    Printer.Print
    Printer.Print
    Printer.CurrentX = 8
    Printer.Print "DETALLE DE CHEQUES"
    Printer.Print
    
    
    Printer.CurrentX = 1
    Printer.Print "Fecha";
    Printer.CurrentX = 5.5
    Printer.Print "Fecha de Pago Dif.";
    Printer.CurrentX = 9.5
    Printer.Print "Cheque Nro";
    Printer.CurrentX = 13.5
    Printer.Print "Banco";
    Printer.CurrentX = 16.5
    Printer.Print "Importe"
    
    Printer.CurrentX = 1
    Printer.Print Repite("-", 144)
        
    For nRow = 1 To GridCheques.Rows - 1
        If Not GridCheques.TextMatrix(nRow, 1) = "" Then
            
            Printer.CurrentX = 1
            Printer.Print GridCheques.TextMatrix(nRow, 1);
            
            Printer.CurrentX = 5.5
            Printer.Print GridCheques.TextMatrix(nRow, 2);
            
            Printer.CurrentX = 9.5
            Printer.Print GridCheques.TextMatrix(nRow, 3);
            
            Printer.CurrentX = 13.5
            Printer.Print GridCheques.TextMatrix(nRow, 4);
            
            Printer.CurrentX = 16.5
            Printer.Print GridCheques.TextMatrix(nRow, 5)
            
        End If
    Next
        
    
    
    Printer.Print
    Printer.Print
    
    Printer.CurrentX = 1
    Printer.Print "Retenciones"
    Printer.CurrentX = 1
    Printer.Print Repite("-", 144)
    
    
    'dim s as Currency
    
    Printer.Print
    Printer.CurrentX = 2
    Printer.Print "Ret.Iva: "; IIf(CDbl(lblIVA.Caption) > 0, Format(lblIVA.Caption, fmtIMPORTE2), Format(0, fmtIMPORTE2))
    
    
    
    Printer.CurrentX = 2
    Printer.Print "Ret.IBrutos: "; IIf(CDbl(lbliibb.Caption) > 0, Format(lbliibb.Caption, fmtIMPORTE2), Format(0, fmtIMPORTE2))
    
    
    'lblgan
    
    
    
    Printer.CurrentX = 2
    Printer.Print "Ret.Ganan: "; IIf(CDbl(lblgan.Caption) > 0, Format(lblgan.Caption, fmtIMPORTE2), Format(0, fmtIMPORTE2))
    
    
    
    Printer.CurrentY = 22
    Printer.CurrentX = 9.5
    
    Printer.Print "TOTALES"
    Printer.CurrentX = 1
    
    Printer.Print Repite("=", 85)
    Printer.Print
  
  
    
    
    
    
    Printer.CurrentX = 1
    Printer.Print "Efectivo: " & IIf(CDbl(EtiEfectivo.Caption) > 0, Format(EtiEfectivo.Caption, fmtIMPORTE2), Format(0, fmtIMPORTE2))
 
    
    Printer.CurrentX = 1
    Printer.Print "Cheques: " & IIf(CDbl(EtiCheques.Caption) > 0, Format(EtiCheques.Caption, fmtIMPORTE2), Format(0, fmtIMPORTE2))
 
 
 
    
    
    
    Printer.CurrentX = 1
    Printer.Print "Total:    " & IIf(CDbl(lbltotal.Caption) > 0, Format(lbltotal.Caption, fmtIMPORTE2), Format(0, fmtIMPORTE2))
    
    
    
    
    
    
    
    
.EndDoc
End With
End Sub




Private Function asignarecibos()




Dim saldo1 As Double
Dim tpagado As Double
Dim totalsaldo As Double




Dim sql As String
Dim cdes As Boolean

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

cdes = False

saldo1 = 0
tpagado = 0
totalsaldo = 0






    sql = " SELECT SaldosIni.Id, SaldosIni.CP, SaldosIni.Idcp, SaldosIni.cod, SaldosIni.tipo, SaldosIni.fechaalta, SaldosIni.fechamod, SaldosIni.saldo " & _
          " From SaldosIni WHERE (((SaldosIni.CP)='C') AND ((SaldosIni.cod)= " & Me.lblcodigocliente.Caption & "))"

    rs.Open sql, conn, adLockOptimistic
    If (rs.EOF And rs.BOF) = False Then
        If rs.Fields!tipo = "D" Then
            saldo1 = saldo1 - rs.Fields!saldo
        Else
            saldo1 = saldo1 + rs.Fields!saldo
        End If
    End If
    rs.Close


sql = " SELECT ctacte.Codigo, ctacte.Nombre, Sum(ctacte.Total) AS SumaDeTotal, ctacte.flato, ctacte.Anulado, ctacte.IDcliente, ctacte.CondVta " & _
      " From ctacte Where (((ctacte.Tipo) = 7 Or (ctacte.Tipo) = 3)) " & _
      " GROUP BY ctacte.Codigo, ctacte.Nombre, ctacte.flato, ctacte.Anulado, ctacte.IDcliente, ctacte.CondVta " & _
      " HAVING (((ctacte.Codigo)= " & Me.lblcodigocliente.Caption & " ) AND ((ctacte.Anulado)=False) AND ((ctacte.CondVta)='Cta.Cte.')) "



rs.Open sql, conn, adLockOptimistic

If (rs.BOF And rs.EOF) = False Then
    tpagado = rs.Fields("SumaDeTotal").Value
End If

rs.Close


totalsaldo = saldo1 + tpagado



If totalsaldo < 0 Then
    Me.Grd.AddItem ""
    Grd.TextMatrix(Grd.Rows - 1, 0) = 0
    Grd.TextMatrix(Grd.Rows - 1, 1) = Me.textfecha.Text
    Grd.TextMatrix(Grd.Rows - 1, 2) = "S. Ant."
    Grd.TextMatrix(Grd.Rows - 1, 3) = ""
    
    Grd.TextMatrix(Grd.Rows - 1, 5) = Format((saldo1 * -1), fmtIMPORTE2)
    Grd.Row = Grd.Rows - 1
    Grd.Col = 5
    Grd.CellAlignment = 7
    
    Grd.TextMatrix(Grd.Rows - 1, 6) = Format(0, fmtIMPORTE2)
    Grd.Row = Grd.Rows - 1
    Grd.Col = 6
    Grd.CellAlignment = 7
    
    Grd.TextMatrix(Grd.Rows - 1, 7) = Format((saldo1 * -1), fmtIMPORTE2)
    Grd.Row = Grd.Rows - 1
    Grd.Col = 7
    Grd.CellAlignment = 7
    
    Grd.TextMatrix(Grd.Rows - 1, 8) = Format(tpagado, fmtIMPORTE2)
    Grd.Row = Grd.Rows - 1
    Grd.Col = 8
    Grd.CellAlignment = 7
    
    Grd.TextMatrix(Grd.Rows - 1, 9) = Format((totalsaldo * -1), fmtIMPORTE2)
    Grd.Row = Grd.Rows - 1
    Grd.Col = 9
    Grd.CellAlignment = 7
    
    Grd.TextMatrix(Grd.Rows - 1, 10) = Format(0, fmtIMPORTE2)
    Grd.Row = Grd.Rows - 1
    Grd.Col = 10
    Grd.CellAlignment = 7
            
    Grd.TextMatrix(Grd.Rows - 1, 11) = comixvend
    Grd.Row = Grd.Rows - 1
    Grd.Col = 11
    Grd.CellAlignment = 7
    
    Grd.TextMatrix(Grd.Rows - 1, 12) = 0
    Grd.Row = Grd.Rows - 1
    Grd.Col = 12
    Grd.CellAlignment = 7
    
    Grd.TextMatrix(Grd.Rows - 1, 13) = Idvendedor
    
    
    totalsaldo = 0
    
    
End If
    
    
    
    
    
sql = " SELECT Ctacte.IDcliente, Ctacte.Codigo, Ctacte.Nombre, Ctacte.Fecha, Ctacte.Nrosuc, Ctacte.NroCompbte, Ctacte.Tipo, Ctacte.Anulado, Ctacte.Total, Ctacte.CondVta, Ctacte.id " & _
      " From Ctacte " & _
      " Where (((Ctacte.Codigo) = " & Me.lblcodigocliente.Caption & " ) And ((Ctacte.Tipo) = 1 Or (Ctacte.Tipo) = 2) And ((Ctacte.Anulado) = False) And ((Ctacte.CondVta) = 'Cta.Cte.')) " & _
      " ORDER BY Ctacte.Fecha, Ctacte.Nrosuc, Ctacte.NroCompbte "



rs.Open sql, conn, adLockOptimistic
If (rs.BOF And rs.EOF) = False Then
    rs.MoveFirst
    Do While Not rs.EOF
        If totalsaldo >= rs!total Then
            totalsaldo = totalsaldo - rs!total
            rs.MoveNext
        Else
            'Resta = Format(rs!total - rs!impreci, "#,##0.00")
            'If Resta > Format(0, "#,##0.00") Then
            
            Me.Grd.AddItem ""
            Grd.TextMatrix(Grd.Rows - 1, 0) = rs!Id
            Grd.TextMatrix(Grd.Rows - 1, 1) = rs!fecha
            If rs.Fields("tipo").Value = 1 Then
                Grd.TextMatrix(Grd.Rows - 1, 2) = "FC"
            Else
                Grd.TextMatrix(Grd.Rows - 1, 2) = "ND"
            End If
            Grd.TextMatrix(Grd.Rows - 1, 3) = rs!nrocompbte
            'Grd.TextMatrix(Grd.Rows - 1, 4) = IIf(IsNull(rs!FechaVto) = True, rs!Fecha, rs!FechaVto)
            Grd.TextMatrix(Grd.Rows - 1, 5) = ""
            Grd.TextMatrix(Grd.Rows - 1, 5) = Format(rs!total, fmtIMPORTE2)
            Grd.Row = Grd.Rows - 1
            Grd.Col = 5
            Grd.CellAlignment = 7
            
            'If cdes = True Then
            '    Grd.TextMatrix(Grd.Rows - 1, 6) = rs!Desc & "  %"
            '    Grd.TextMatrix(Grd.Rows - 1, 7) = rs!TotalCdesCtacte
            '    Grd.TextMatrix(Grd.Rows - 1, 9) = rs!TotalCdesCtacte - rs!impreci
            'Else
            
            Grd.TextMatrix(Grd.Rows - 1, 6) = 0 & "  %"
            Grd.TextMatrix(Grd.Rows - 1, 7) = rs!total
            Grd.TextMatrix(Grd.Rows - 1, 9) = rs!total - totalsaldo
            'End If
            
            Grd.TextMatrix(Grd.Rows - 1, 7) = Format(Grd.TextMatrix(Grd.Rows - 1, 7), fmtIMPORTE2)
            Grd.Row = Grd.Rows - 1
            Grd.Col = 7
            Grd.CellAlignment = 7
            
            'Grd.TextMatrix(Grd.Rows - 1, 8) = rs!impreci
            'Grd.TextMatrix(Grd.Rows - 1, 8) = Format(Grd.TextMatrix(Grd.Rows - 1, 8), fmtMoneda)
            Grd.TextMatrix(Grd.Rows - 1, 8) = totalsaldo  'saldocredito   'saldoAcredor
            
            
            
            Grd.TextMatrix(Grd.Rows - 1, 8) = Format(Grd.TextMatrix(Grd.Rows - 1, 8), fmtIMPORTE2)
            Grd.Row = Grd.Rows - 1
            Grd.Col = 8
            Grd.CellAlignment = 7
            
            Grd.TextMatrix(Grd.Rows - 1, 9) = Format(Grd.TextMatrix(Grd.Rows - 1, 9), fmtIMPORTE2)
            Grd.Row = Grd.Rows - 1
            Grd.Col = 9
            Grd.CellAlignment = 7
            
            Grd.TextMatrix(Grd.Rows - 1, 10) = Format(0, fmtIMPORTE2)
            Grd.Row = Grd.Rows - 1
            Grd.Col = 10
            Grd.CellAlignment = 7
            
            Grd.TextMatrix(Grd.Rows - 1, 11) = comixvend
            Grd.TextMatrix(Grd.Rows - 1, 12) = 0
            Grd.Row = Grd.Rows - 1
            Grd.Col = 12
            Grd.CellAlignment = 7
            Grd.TextMatrix(Grd.Rows - 1, 13) = Idvendedor
            
            
            totalsaldo = 0
            
            
            
            rs.MoveNext
        End If
    Loop
End If
rs.Close

End Function



Public Function CLIENTERECIBUSQ(nrocliente As Long)
    Dim sql As String
    Dim rs As New ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    'rs.Open sql, Conn, adLockOptimistic
    'rs.Close
    
    IdClientex = nrocliente
    
    'Dim IdClientex As Long
    'Dim Idvendedor As Long
    'Dim comixvend As Double

    sql = " SELECT  *  From Clientes WHERE  Clientes.id = " & nrocliente
    rs.Open sql, conn, adLockOptimistic
    
    If (rs.BOF And rs.EOF) = False Then
        If Not IsNull(rs.Fields("RazonSoc").Value) Then
            'lblclientebusqueda.Caption = rs.Fields("RazónSoc").Value & "-" & rs.Fields("CodCli").Value
            Me.lblcodigocliente.Caption = rs.Fields("CodCli").Value
            Me.lblnombrecliente.Caption = rs.Fields("RazonSoc").Value
            
            
            If IsNull(rs.Fields("Cuit").Value) = True Then
                lblcuitprov.Caption = "0"
            Else
                Me.lblcuitprov.Caption = rs.Fields("Cuit").Value
            End If
            
            
            If IsNull(rs.Fields("DomCom").Value) = False Then
                direimp = rs.Fields("DomCom").Value
            End If
    
            If IsNull(rs.Fields("Iva").Value) = False Then
                ivaimp = rs.Fields("Iva").Value
            End If
            
            If IsNull(rs.Fields("Localidad").Value) = False Then
                locimp = rs.Fields("Localidad").Value
            End If
            
            If IsNull(rs.Fields("Cuit").Value) = False Then
                cuitimp = rs.Fields("Cuit").Value
            End If
            
            Idvendedor = IIf(IsNull(rs!Vendedor), 0, rs!Vendedor)
            comixvend = NumSeguro(rs!COMISION)
            
            IdClientex = nrocliente

        
        
        End If
    End If
    rs.Close
End Function





Private Sub ClearGrid(grilla As MSFlexGrid)
Dim x As Long
Dim Y As Long
    With grilla
        For x = 1 To .Cols - 1
            For Y = 1 To .Rows - 1
                .TextMatrix(Y, x) = ""
            Next
        Next
    End With
    
End Sub











Public Function CLIENTEPARABUSQRECIBOS(nrocliente As Long)
    Dim sql As String
    Dim rs As New ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    'rs.Open sql, Conn, adLockOptimistic
    'rs.Close
    
    sql = " SELECT  *  From Clientes WHERE  Clientes.id = " & nrocliente
    
    rs.Open sql, conn, adLockOptimistic
    
    If (rs.BOF And rs.EOF) = False Then
        If Not IsNull(rs.Fields("RazonSoc").Value) Then
            LBLnombclientebusq.Caption = rs.Fields("RazonSoc").Value & "-" & rs.Fields("CodCli").Value
        End If
    End If
    
    
    rs.Close
End Function



















Private Sub ImprimirRecibosc1()

Dim Y As Single
Dim nMax, nDesp As Integer
Dim nRow As Integer

Dim i As Integer

Dim aux As String

Dim copiadoc As Integer

Y = 0

With Printer
    
    .PaperSize = vbPRPSA4
    .ScaleMode = vbCentimeters
    
    Printer.FontSize = 10
    Printer.FontBold = False
    Printer.FontName = "Times New Roman"
    
    For copiadoc = 1 To 2
    
        If copiadoc = 1 Then
            Y = 0
        ElseIf copiadoc = 2 Then
            Y = 14.8
        End If
        
        Printer.CurrentY = 2.3 + Y
        Printer.CurrentX = 14.6
    
        'Printer.Print Day(Me.textfecha.Text);
        'Printer.CurrentX = 15.5
        'Printer.Print Month(Me.textfecha.Text);
        'Printer.CurrentX = 16.5
        'Printer.Print Year(Me.textfecha.Text)
    
        Printer.Print textfecha.Text
        
        Printer.CurrentY = 5.5 + Y
        
        Printer.CurrentX = 1.5
        Printer.Print "- " & Me.lblcodigocliente.Caption & " -"
        Printer.CurrentX = 1.5
        Printer.Print Me.lblnombrecliente.Caption
        Printer.CurrentX = 1.5
        Printer.Print lblcuitprov.Caption
        
        Printer.CurrentY = 6 + Y
        
        For nRow = 1 To GridCheques.Rows - 1
            If Not GridCheques.TextMatrix(nRow, 1) = "" Then
                Printer.CurrentX = 8.6
                Printer.Print GridCheques.TextMatrix(nRow, 5);
                Printer.CurrentX = 11.7
                Printer.Print GridCheques.TextMatrix(nRow, 3);
                Printer.CurrentX = 14.8
                Printer.Print GridCheques.TextMatrix(nRow, 2);
                
                'Printer.CurrentX = 17
                'Printer.Print GridCheques.TextMatrix(nRow, 6)
        
                aux = Right("00,000.00", Len(Format(GridCheques.TextMatrix(nRow, 6), "#,##0.00")))
                Printer.CurrentX = 18 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
                Printer.Print Format(GridCheques.TextMatrix(nRow, 6), "#,##0.00")
            End If
        Next nRow
        
        Printer.CurrentY = 7.8 + Y
    
        'For nRow = 1 To Grd.Rows - 1
        'If reimpr = False Then
        'If CCur(Grd.TextMatrix(nRow, 10)) > 0 Then
        'Printer.CurrentX = 4
        'Printer.Print Grd.TextMatrix(nRow, 2) & " " & Grd.TextMatrix(nRow, 3)
        'End If
        'Else
        'Printer.CurrentX = 4
        'Printer.Print Grd.TextMatrix(nRow, 2) & " " & Grd.TextMatrix(nRow, 3)
        'End If
        'Next nRow
    
        Dim Tfact As Double
        Tfact = 0
        For i = 1 To Me.ListView1.ListItems.Count
            If reimpr = False Then
                If IsNumeric(ListView1.ListItems(i).SubItems(8)) = True Then
                    If CDbl(ListView1.ListItems(i).SubItems(8)) > 0 Then
                        With Me.ListView1
                            Printer.CurrentX = 1.1
                            Printer.Print .ListItems(i).SubItems(3) & " " & .ListItems(i).SubItems(4);
                            Printer.CurrentX = 4.2
                            Printer.Print .ListItems(i).SubItems(2);
                            
                            'Printer.CurrentX = 6.2
                            'Printer.Print .ListItems(i).SubItems(8)
                            aux = Right("00,000.00", Len(Format(.ListItems(i).SubItems(8), "#,##0.00")))
                            Printer.CurrentX = 6.8 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
                            Printer.Print Format(.ListItems(i).SubItems(8), "#,##0.00")
                            Tfact = Tfact + CDbl(.ListItems(i).SubItems(8))
                        End With
                    End If
                End If
            Else
                If IsNumeric(ListView1.ListItems(i).SubItems(6)) = True Then
                    If CDbl(ListView1.ListItems(i).SubItems(6)) > 0 Then
                        With Me.ListView1
                            Printer.CurrentX = 1.1
                            Printer.Print .ListItems(i).SubItems(3) & " " & .ListItems(i).SubItems(4);
                            Printer.CurrentX = 4.2
                            Printer.Print .ListItems(i).SubItems(2);
                            
                            'Printer.CurrentX = 6.2
                            'Printer.Print .ListItems(i).SubItems(6)
                            aux = Right("00,000.00", Len(Format(.ListItems(i).SubItems(6), "#,##0.00")))
                            Printer.CurrentX = 6.8 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
                            Printer.Print Format(.ListItems(i).SubItems(6), "#,##0.00")
                            Tfact = Tfact + CDbl(.ListItems(i).SubItems(6))
                        End With
                    End If
                End If
            End If
        Next i
        
        Dim ttreten As Double
        ttreten = 0
        
        If IsNumeric(lblgan.Caption) Then
            ttreten = ttreten + Me.lblgan.Caption
        End If
    
        If IsNumeric(Me.lbliibb.Caption) Then
            ttreten = ttreten + Me.lbliibb.Caption
        End If
    
        If IsNumeric(Me.lblIVA.Caption) Then
            ttreten = ttreten + Me.lblIVA.Caption
        End If
    
        If IsNumeric(Me.lblsuss.Caption) Then
            ttreten = ttreten + Me.lblsuss.Caption
        End If
    
        Printer.CurrentY = 10.5 + Y
        aux = Right("00,000.00", Len(Format(ttreten, "#,##0.00")))
        Printer.CurrentX = 18 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
        Printer.Print Format(ttreten, "#,##0.00")
        
        
        Printer.CurrentY = 10.6 + Y
        aux = Right("00,000.00", Len(Format(Tfact, "#,##0.00")))
        Printer.CurrentX = 6.8 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
        Printer.Print Format(Tfact, "#,##0.00");
                            
        
        Printer.CurrentY = 10.6 + Y
        Printer.CurrentX = 9
        Printer.Print "TOTAL CHEQUES: " & EtiCheques.Caption
        
        
        
        Printer.CurrentY = 11.3 + Y
        aux = Right("00,000.00", Len(Format(Me.Etibanco.Caption, "#,##0.00")))
        Printer.CurrentX = 18 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
        Printer.Print Format(Etibanco.Caption, "#,##0.00")
        
        Printer.CurrentY = 11.8 + Y
        Printer.CurrentX = 1.8
        Printer.Print Letras(Me.lbltotal.Caption, "M")
        
        Printer.CurrentY = 12.1 + Y
        aux = Right("00,000.00", Len(Format(Me.EtiEfectivo.Caption, "#,##0.00")))
        Printer.CurrentX = 18 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
        Printer.Print Format(Me.EtiEfectivo.Caption, "#,##0.00")
        
        Printer.CurrentY = 13 + Y
        aux = Right("00,000.00", Len(Format(lbltotal.Caption, "#,##0.00")))
        Printer.CurrentX = 18 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
        Printer.Print Format(lbltotal.Caption, "#,##0.00")
    
    Next copiadoc
    Printer.EndDoc
End With



End Sub









Private Sub DetalleimputableRC()

Dim safavor As Double
Dim sql As String
Dim comprobante As String
Dim cdes As Boolean
Dim OPSN As Boolean
cdes = False

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

OPSN = False
indice = 1
ListView1.ListItems.Clear

    
    sql = "  SELECT Factxreci.Idcli, Factxreci.Tipocomp, Sum(Factxreci.Pagado) AS SumaDePagado " & _
          "  From FactXReci " & _
          "  GROUP BY Factxreci.Idcli, Factxreci.Tipocomp " & _
          "  HAVING (((Factxreci.Idcli)= " & IdClientex & " ) AND ((Factxreci.Tipocomp)='S. Ant.')) "
    
    rs.Open sql, conn, adLockOptimistic
    If (rs.EOF And rs.BOF) = False Then
        OPSN = True
    End If
    rs.Close
    
    
    
    
    If OPSN = True Then
    
        
        
       sql = " SELECT Factxreci.Idcli, Factxreci.Tipocomp, SaldosIni.fechaalta, SaldosIni.fechamod, SaldosIni.saldo, Sum(Factxreci.Pagado) AS SumaDePagado, SaldosIni.CP, SaldosIni.tipo " & _
             " FROM SaldosIni LEFT JOIN Factxreci ON SaldosIni.Idcp = Factxreci.Idcli " & _
             " GROUP BY Factxreci.Idcli, Factxreci.Tipocomp, SaldosIni.fechaalta, SaldosIni.fechamod, SaldosIni.saldo, SaldosIni.CP, SaldosIni.tipo " & _
             " HAVING (((Factxreci.Idcli)= " & IdClientex & ") AND ((Factxreci.Tipocomp)='S. Ant.') AND ((Sum(Factxreci.Pagado)) Is Null Or (Sum(Factxreci.Pagado))<[saldosini].[saldo]) AND ((SaldosIni.CP)='C') AND ((SaldosIni.tipo)='D'))"
        
        
        
        
        
        rs.Open sql, conn, adLockOptimistic
        If (rs.EOF And rs.BOF) = False Then
            ListView1.ListItems.Add , , ""
            ListView1.ListItems(indice).SubItems(1) = 0
            ListView1.ListItems(indice).SubItems(2) = rs.Fields!Fechamod
            ListView1.ListItems(indice).SubItems(3) = "S. Ant."
            ListView1.ListItems(indice).SubItems(4) = "00000000"  'Format(rs.Fields!saldo, fmtIMPORTE2)
            ListView1.ListItems(indice).SubItems(5) = Format(rs.Fields!saldo, fmtIMPORTE2)
            ListView1.ListItems(indice).SubItems(6) = Format(rs.Fields!SumaDePagado, fmtIMPORTE2)
            ListView1.ListItems(indice).SubItems(7) = Format(rs.Fields!saldo - rs.Fields!SumaDePagado, fmtIMPORTE2)
            ListView1.ListItems(indice).SubItems(8) = Format(0, fmtIMPORTE2)
            
            
            indice = indice + 1
            ListView1.Refresh
        End If
        rs.Close
    End If
    
    
    If OPSN = False Then
        sql = " SELECT SaldosIni.Id, SaldosIni.CP, SaldosIni.Idcp, SaldosIni.cod, SaldosIni.tipo, SaldosIni.fechaalta, SaldosIni.fechamod, SaldosIni.saldo " & _
              " From SaldosIni WHERE (((SaldosIni.CP)='C') AND ((SaldosIni.Idcp)= " & IdClientex & " )) "
        
        rs.Open sql, conn, adLockOptimistic
        
        If (rs.EOF And rs.BOF) = False Then
            If rs.Fields!tipo = "D" Then
                ListView1.ListItems.Add , , ""
                ListView1.ListItems(indice).SubItems(1) = rs.Fields!Id
                ListView1.ListItems(indice).SubItems(2) = rs.Fields!Fechamod
                ListView1.ListItems(indice).SubItems(3) = "S. Ant."
                ListView1.ListItems(indice).SubItems(4) = "00000000"
                ListView1.ListItems(indice).SubItems(5) = Format(rs.Fields!saldo, fmtIMPORTE2)
                ListView1.ListItems(indice).SubItems(6) = Format(0, fmtIMPORTE2)
                ListView1.ListItems(indice).SubItems(7) = Format(rs.Fields!saldo, fmtIMPORTE2)
                ListView1.ListItems(indice).SubItems(8) = Format(0, fmtIMPORTE2)
                indice = indice + 1
                ListView1.Refresh
            Else
                'safavor = rs.Fields!saldo
                
                'ListView1.ListItems.Add , , ""
                'ListView1.ListItems(Indice).SubItems(1) = rs.Fields!id
                'ListView1.ListItems(Indice).SubItems(2) = rs.Fields!Fechamod
                'ListView1.ListItems(Indice).SubItems(3) = "S. Ant."
                'ListView1.ListItems(Indice).SubItems(4) = "00000000"
                'ListView1.ListItems(Indice).SubItems(5) = Format(rs.Fields!saldo * -1, fmtIMPORTE2)
                'ListView1.ListItems(Indice).SubItems(6) = Format(rs.Fields!saldo * -1, fmtIMPORTE2)
                
                'Indice = Indice + 1
                'ListView1.Refresh
            End If
        End If
        rs.Close
    End If
    
    



'    If Me.lblflato.BorderStyle = 0 Then
'        sql = " SELECT Factxreci.Idcompbte, Ctacte.Fecha, Ctacte.IDcliente, Ctacte.Total, Sum(Factxreci.Pagado) AS SumaDePagado, Ctacte.Tipo, Ctacte.Nrosuc, Ctacte.NroCompbte, Ctacte.id, Ctacte.Anulado, Ctacte.flato, Ctacte.Autorizado " & _
'          " FROM Ctacte LEFT JOIN Factxreci ON Ctacte.id = Factxreci.Idcompbte " & _
'          " GROUP BY Factxreci.Idcompbte, Ctacte.Fecha, Ctacte.IDcliente, Ctacte.Total, Ctacte.Tipo, Ctacte.Nrosuc, Ctacte.NroCompbte, Ctacte.id, Ctacte.Anulado, Ctacte.flato, Ctacte.Autorizado " & _
'          " Having (((Ctacte.idcliente) =  " & IdClientex & "   ) And ((Sum(FactXReci.pagado)) Is Null Or (Sum(FactXReci.pagado)) < [Ctacte].[total]-0.1) And ((Ctacte.Tipo) = 1 Or (Ctacte.Tipo) = 2) And ((Ctacte.Anulado) = 0) And ((Ctacte.flato) = 0) And ((Ctacte.Autorizado) = 1)) " & _
'          " ORDER BY Ctacte.Fecha, Ctacte.Tipo, Ctacte.NroCompbte "
'
'
'
'    Else
'
'
'        sql = " SELECT Factxreci.Idcompbte, Ctacte.Fecha, Ctacte.IDcliente, Ctacte.Total, Sum(Factxreci.Pagado) AS SumaDePagado, Ctacte.Tipo, Ctacte.Nrosuc, Ctacte.NroCompbte, Ctacte.id, Ctacte.Anulado, Ctacte.flato " & _
'              " FROM Ctacte LEFT JOIN Factxreci ON Ctacte.id = Factxreci.Idcompbte " & _
'              " GROUP BY Factxreci.Idcompbte, Ctacte.Fecha, Ctacte.IDcliente, Ctacte.Total, Ctacte.Tipo, Ctacte.Nrosuc, Ctacte.NroCompbte, Ctacte.id, Ctacte.Anulado, Ctacte.flato " & _
'              " Having (((Ctacte.idcliente) =   " & IdClientex & " ) And ((Sum(FactXReci.pagado)) Is Null Or (Sum(FactXReci.pagado)) < [Ctacte].[total]- 0.1 ) And ((Ctacte.Tipo) = 1 Or (Ctacte.Tipo) = 2) And ((Ctacte.Anulado) = 0) And ((Ctacte.flato) = 1)) " & _
'              " ORDER BY Ctacte.Fecha, Ctacte.Tipo, Ctacte.NroCompbte "
'    End If
    
    
sql = "SELECT Ctacte.id, Ctacte.Fecha, Ctacte.IDcliente, Ctacte.Total,  Ctacte.Tipo, Ctacte.Nrosuc, Ctacte.NroCompbte,   " & _
      " ISNULL(SUM(Factxreci.Pagado),0) AS Pagado, " & _
      " Ctacte.Total - ISNULL(SUM(Factxreci.Pagado),0) AS Saldo "
sql = sql & " FROM Ctacte LEFT JOIN Factxreci ON Ctacte.id = Factxreci.Idcompbte "
sql = sql & " WHERE Ctacte.idcliente = " & IdClientex & _
            " AND Ctacte.Tipo IN (1,2) " & _
            " AND Ctacte.Anulado = 0 " & _
            " AND Ctacte.flato = " & Me.lblflato.BorderStyle & _
            " AND Ctacte.Autorizado = " & IIf(Me.lblflato.BorderStyle = 1, 0, 1) & _
            " AND Ctacte.CondVta = 'Cta.Cte.'"
sql = sql & " GROUP BY Ctacte.id, Ctacte.Fecha, Ctacte.IDcliente, " & _
            " Ctacte.Total, Ctacte.Tipo, Ctacte.Nrosuc, Ctacte.NroCompbte "
sql = sql & " HAVING ISNULL(SUM(Factxreci.Pagado),0) < Ctacte.Total "
sql = sql & " ORDER BY Ctacte.Fecha, Ctacte.Tipo, Ctacte.NroCompbte"

    rs.Open sql, conn, adLockOptimistic
    
    If (rs.BOF And rs.EOF) = False Then
        rs.MoveFirst
            Do While Not rs.EOF
                
                If rs!tipo = 1 Then
                    comprobante = "FC"
                ElseIf rs!tipo = 2 Then
                    comprobante = "ND"
                ElseIf rs!tipo = 7 Then
                    comprobante = "RC"
                ElseIf rs!tipo = 3 Then
                    comprobante = "NC"
                End If
                
                saldo = 0
                
                
                If IsNumeric(rs.Fields!pagado) Then
                    saldo = rs.Fields!pagado
                Else
                    saldo = 0
                End If
                
                
                'If safavor > 0 Then
                '    saldo = saldo + safavor
                '    safavor = 0
                'End If
                
                If rs.Fields!total > saldo And rs.Fields!nrocompbte <> "00000000" Then
                    ListView1.ListItems.Add , , ""
                    ListView1.ListItems(indice).SubItems(1) = rs.Fields!Id
                    ListView1.ListItems(indice).SubItems(2) = rs.Fields!fecha
                    ListView1.ListItems(indice).SubItems(3) = comprobante
                    ListView1.ListItems(indice).SubItems(4) = rs.Fields!NroSuc & " - " & rs.Fields!nrocompbte
                    If rs!tipo = 3 Then
                        ListView1.ListItems(indice).SubItems(5) = Format(rs.Fields!total * -1, fmtIMPORTE2)
                        ListView1.ListItems(indice).SubItems(6) = ((rs.Fields!pagado) * -1)
                    Else
                        ListView1.ListItems(indice).SubItems(5) = Format(rs.Fields!total, fmtIMPORTE2)
                        ListView1.ListItems(indice).SubItems(6) = Format(rs.Fields!pagado, fmtIMPORTE2)
                        ListView1.ListItems(indice).SubItems(7) = Format(rs.Fields!saldo, fmtIMPORTE2)
                        ListView1.ListItems(indice).SubItems(8) = Format(0, fmtIMPORTE2)
                    End If
                    
                    indice = indice + 1
                    ListView1.Refresh
                    rs.MoveNext
                Else
                    rs.MoveNext
                End If
            Loop
        End If
    rs.Close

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
        .ColumnHeaders.Add , , "Fecha", 1300
        .ColumnHeaders.Add , , "Doc.", 1000 ', lvwColumnLeft
        .ColumnHeaders.Add , , "Nro.", 1700 ', lvwColumnRight
        .ColumnHeaders.Add , , "Importe", 1400, lvwColumnRight
        .ColumnHeaders.Add , , "Cancelado", 1400, lvwColumnRight
        .ColumnHeaders.Add , , "Resta", 1400, lvwColumnRight
        .ColumnHeaders.Add , , "Paga", 1400, lvwColumnRight
    End With

End Sub







Private Sub sumacobrar()

'Dim i As Integer

'For i = 1 To Me.ListView1.ListItems.Count
'    If Me.ListView1.ListItems(i).Checked = True Then
'        txtimporteapagar.Text = CDbl(txtimporteapagar.Text) + CDbl(ListView1.ListItems(i).ListSubItems(6).Text)
'    End If
'Next i



End Sub



Private Sub marcapagos()

Dim i As Integer


TextACobrar.Text = Format(0, fmtIMPORTE2)



For i = 1 To Me.ListView1.ListItems.Count
    If Me.ListView1.ListItems(i).Checked = True Then
        If Not CDbl(ListView1.ListItems(i).SubItems(8)) > 0 Then
            ListView1.ListItems(i).SubItems(8) = Format(ListView1.ListItems(i).ListSubItems(7), fmtIMPORTE2)
        End If
    Else
        ListView1.ListItems(i).SubItems(8) = Format(0, fmtIMPORTE2)
    End If
Next i




For i = 1 To Me.ListView1.ListItems.Count
    If Me.ListView1.ListItems(i).Checked = True Then
        TextACobrar.Text = CDbl(TextACobrar.Text) + CDbl(ListView1.ListItems(i).ListSubItems(8).Text)
    End If
Next i


TextACobrar.Text = Format(TextACobrar.Text, fmtIMPORTE2)


End Sub










Private Sub veroptiones()


If Me.optxrecibo.Value = True Then
    Me.ListView1.Enabled = True
    
    txtINGTotalRC.Text = "0.00"
    txtINGTotalRC.Visible = False
    Me.btnADDINGTOTAL.Visible = False
    
    Frame3.Visible = False
    
Else
    Me.ListView1.Enabled = False
    
    txtINGTotalRC.Text = "0.00"
    txtINGTotalRC.Visible = True
    Me.btnADDINGTOTAL.Visible = True
    
    Frame3.Visible = True
    
End If



End Sub






















Private Function revisacheques() As Boolean
Dim i As Integer
'Dim OKSN As Boolean
Dim tsumacheq As Double
tsumacheq = 0

For i = 1 To Me.GridCheques.Rows - 1
    If IsNumeric(GridCheques.TextMatrix(i, 7)) Then
        If Len(Trim$(GridCheques.TextMatrix(i, 1))) = 0 Then
            revisacheques = True
        End If
        If Not IsDate(GridCheques.TextMatrix(i, 2)) Then
            revisacheques = True
        End If
        If Not IsDate(GridCheques.TextMatrix(i, 3)) Then
            revisacheques = True
        End If
        If Len(Trim$(GridCheques.TextMatrix(i, 4))) = 0 Then
            revisacheques = True
        End If
        If Len(Trim$(GridCheques.TextMatrix(i, 5))) = 0 Then
            revisacheques = True
        End If
        If Len(Trim$(GridCheques.TextMatrix(i, 6))) = 0 Then
            revisacheques = True
        End If
        tsumacheq = tsumacheq + CDbl(GridCheques.TextMatrix(i, 7))
    End If
Next i
tsumacheq = Format(tsumacheq, fmtIMPORTE2)
EtiCheques.Caption = Format(tsumacheq, fmtIMPORTE2)
If Not tsumacheq = CDbl(EtiCheques.Caption) Then
    revisacheques = True
End If

End Function




Private Sub opbancoRC(ByVal idrc As Long)

Dim i As Integer
Dim sql As String

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset


If lModificacion = True Then
    sql = " Delete  From OperacionesBancarias WHERE  OperacionesBancarias.idop = " & idrc & _
          " AND  OperacionesBancarias.DepExt='RC' "
    
    conn.Execute (sql)
    
End If

sql = " select * from OperacionesBancarias "

rs.Open sql, conn, adOpenDynamic, adLockOptimistic

With rs
    .AddNew
        .Fields!idop = idrc
        .Fields!DepExt = "RC"
        .Fields!FechaOperacion = textfecha.Text
        .Fields!ImpEfectivo = CDbl(Etibanco.Caption)
        .Fields!IDbco = Me.idbanco.Caption
        .Fields!IDcta = Me.idctabanco.Caption
    .Update
End With



rs.Close



End Sub













Private Function validoNroRecibo() As Boolean

Dim sql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

validoNroRecibo = False


sql = " SELECT Ctacte.Tipo, Ctacte.Nrosuc , Ctacte.NroCompbte, Ctacte.Anulado, Ctacte.Total, Ctacte.flato " & _
      " From Ctacte WHERE (((Ctacte.Tipo)=7)   AND ((Ctacte.Nrosuc)= '" & Me.TextNroSuc.Text & "') AND ((Ctacte.NroCompbte)= '" & TextNroRecibo.Text & "') AND ((Ctacte.flato)=  " & lblflato.BorderStyle & " )) "

rs.Open sql, conn, adLockOptimistic

If (rs.BOF And rs.EOF) = False Then
    validoNroRecibo = True
End If


rs.Close




End Function








Private Function tieneparacompensar(Id As Long) As Boolean

Dim indice As Integer
Dim sql As String

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim saldo As Double
Dim pagado As Double
Dim saldoFCND As Double

saldoFCND = 0
saldo = 0

tieneparacompensar = False


If Me.lblflato.BorderStyle = 0 Then


sql = " SELECT Ctacte.Fecha, Ctacte.IDcliente, Ctacte.Total, Sum(Factxreci.Pagado) AS SumaDePagado, Ctacte.Tipo, Ctacte.Nrosuc, Ctacte.NroCompbte, Ctacte.id, Ctacte.Autorizado, Ctacte.flato, Ctacte.Anulado " & _
      " FROM Factxreci RIGHT JOIN Ctacte ON Factxreci.IDrecibo = Ctacte.id " & _
      " GROUP BY Ctacte.Fecha, Ctacte.IDcliente, Ctacte.Total, Ctacte.Tipo, Ctacte.Nrosuc, Ctacte.NroCompbte, Ctacte.id, Ctacte.Autorizado, Ctacte.flato, Ctacte.Anulado " & _
      " Having (((Ctacte.idcliente) = " & Id & ") AND ((Ctacte.total) <> 0) And ((Sum(FactXReci.pagado)) Is Null Or ((Sum(FactXReci.pagado) + 0.01)) < [Ctacte].[total]) And ((Ctacte.Tipo) = 3) And ((Ctacte.Autorizado) = 1) And ((Ctacte.flato) = 0) And ((Ctacte.Anulado) = 0)) Or (((Ctacte.idcliente) = " & Id & ") And ((Ctacte.total) <> 0) AND ((Sum(FactXReci.pagado)) Is Null Or ((Sum(FactXReci.pagado)+0.01 )) < [Ctacte].[total]) And ((Ctacte.Tipo) = 7) And ((Ctacte.flato) = 0) And ((Ctacte.Anulado) = 0 )) " & _
      " ORDER BY Ctacte.Fecha "



Else

sql = " SELECT Ctacte.Fecha, Ctacte.IDcliente, Ctacte.Total, Sum(Factxreci.Pagado) AS SumaDePagado, Ctacte.Tipo, Ctacte.Nrosuc, Ctacte.NroCompbte, Ctacte.id, Ctacte.flato, Ctacte.Anulado " & _
      " FROM Factxreci RIGHT JOIN Ctacte ON Factxreci.IDrecibo = Ctacte.id " & _
      " GROUP BY Ctacte.Fecha, Ctacte.IDcliente, Ctacte.Total, Ctacte.Tipo, Ctacte.Nrosuc, Ctacte.NroCompbte, Ctacte.id, Ctacte.flato, Ctacte.Anulado " & _
      " Having (((Ctacte.idcliente)= " & Id & ") AND ((Ctacte.total) <> 0) And ((Sum(FactXReci.pagado)) Is Null Or ((Sum(FactXReci.pagado) + 0.01)) < [Ctacte].[total]) And ((Ctacte.Tipo) = 3 Or (Ctacte.Tipo) = 7) And ((Ctacte.flato) = 1) And ((Ctacte.Anulado)=0)) " & _
      " ORDER BY Ctacte.Fecha "


End If




rs.Open sql, conn, adLockOptimistic

If (rs.BOF And rs.EOF) = False Then
    indice = 1
    Do While Not rs.EOF
        
        If IsNumeric(rs!SumaDePagado) Then
            pagado = rs!SumaDePagado
        Else
            pagado = 0
        End If
        
        saldo = saldo + (rs!total - pagado)
        
        rs.MoveNext
        
        indice = indice + 1
    Loop
End If
rs.Close

If indice > 1 Then
    tieneparacompensar = True
Else
    tieneparacompensar = False
End If


'If tieneparacompensar Then
    
'    If saldo <= 10 Then
'        saldoFCND = 0
'        sql = " SELECT Factxreci.Idcompbte, Ctacte.Fecha, Ctacte.IDcliente, Ctacte.Total, Sum(Factxreci.Pagado) AS SumaDePagado, Ctacte.Tipo, Ctacte.Nrosuc, Ctacte.NroCompbte, Ctacte.id, Ctacte.Anulado, Ctacte.Autorizado, Sum(IIf([pagado] Is Null,[total],[total]-[pagado])) AS resto " & _
'              " FROM Ctacte LEFT JOIN Factxreci ON Ctacte.id = Factxreci.Idcompbte " & _
'              " GROUP BY Factxreci.Idcompbte, Ctacte.Fecha, Ctacte.IDcliente, Ctacte.Total, Ctacte.Tipo, Ctacte.Nrosuc, Ctacte.NroCompbte, Ctacte.id, Ctacte.Anulado, Ctacte.Autorizado " & _
'              " Having (((Ctacte.IDcliente) =  " & Id & " ) And ((Sum(FactXReci.pagado)) Is Null Or (Sum(FactXReci.pagado)) < [Ctacte].[total]) And ((Ctacte.Tipo) = 1 Or (Ctacte.Tipo) = 2) And ((Ctacte.Anulado) = False) And ((Ctacte.Autorizado) = True))  " & _
'              " ORDER BY Ctacte.Fecha, Ctacte.Tipo, Ctacte.NroCompbte "
'        rs.Open sql, conn, adLockOptimistic
'        If (rs.BOF And rs.EOF) = False Then
'            rs.MoveFirst
'            Do While Not rs.EOF
'                saldoFCND = saldoFCND + rs.Fields!resto
'                rs.MoveNext
'            Loop
'        End If
'        rs.Close
'    End If
    
    'MsgBox ("se puede ?? de que forma ?? ") & vbCrLf & ("muchas gracias.")
    
'    If saldoFCND > saldo Then
'        If MsgBox("El cliente tiene un saldo menor o igual 10, " & vbCrLf & _
'                  "¿Desea compensar automáticamente a las facturas pendientes de pago ? ", vbYesNo + vbInformation, "Atencion") = vbYes Then
'            Call compensaAuto(Id)
'            tieneparacompensar = False
'        End If
'    End If

'End If
                




End Function






Private Function mostrarNrointernossn(Id As Long) As Boolean

Dim indice As Integer

Dim sql As String
Dim i As Integer

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

mostrarNrointernossn = False

Call ClearGrid(GridCheques)

sql = " select * From ChequexReci Where  ChequexReci.IDrecibo =" & Id & "" & _
      " ORDER BY ChequexReci.ID "

rs.Open sql, conn, adLockOptimistic
If (rs.BOF And rs.EOF) = False Then
    mostrarNrointernossn = True
    rs.MoveFirst
    Do While Not rs.EOF
        i = i + 1
        GridCheques.TextMatrix(i, 1) = rs!fecha
        GridCheques.TextMatrix(i, 2) = rs!FechaPagDif
        GridCheques.TextMatrix(i, 3) = rs!NroCheque
        GridCheques.TextMatrix(i, 4) = rs!CUIT
        GridCheques.TextMatrix(i, 5) = rs!Banco
        GridCheques.TextMatrix(i, 6) = Format(rs!importe, fmtIMPORTE2)
        GridCheques.TextMatrix(i, 7) = rs!Utilizado
        
        If IsNull(rs!NroInterno) = False Then
            If Not rs!NroInterno = 0 Then
                GridCheques.TextMatrix(i, 8) = rs!NroInterno
            End If
        End If
        
        
        rs.MoveNext
    Loop
End If
rs.Close


End Function




Private Function PuedoEditoanularSN() As Boolean

Dim i As Integer
PuedoEditoanularSN = False

For i = 1 To GridCheques.Rows - 1
    
    With GridCheques
        If .TextMatrix(i, 1) <> "" Then
            If .TextMatrix(i, 7) = "S" Then
                PuedoEditoanularSN = True
                Exit For
            End If
        End If
    End With

Next i
             


End Function
































Private Function compensaAuto(Id As Long)

Dim sql As String

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim rsfact As New ADODB.Recordset
Set rsfact = New ADODB.Recordset

Dim claveidultimo As Long




sql = " SELECT Ctacte.Fecha, Ctacte.IDcliente, Ctacte.Total, Sum(Factxreci.Pagado) AS SumaDePagado, Ctacte.Tipo, Ctacte.Nrosuc, Ctacte.NroCompbte, Ctacte.id, Sum(IIf([pagado] Is Null,[total],[total]-[pagado])) AS SC " & _
      " FROM Factxreci RIGHT JOIN Ctacte ON Factxreci.IDrecibo = Ctacte.id " & _
      " GROUP BY Ctacte.Fecha, Ctacte.IDcliente, Ctacte.Total, Ctacte.Tipo, Ctacte.Nrosuc, Ctacte.NroCompbte, Ctacte.id " & _
      " Having (((Ctacte.IDcliente) =  " & Id & "  ) And ((Ctacte.total) <> 0) And ((Sum(FactXReci.pagado)) Is Null Or (Sum(FactXReci.pagado)) < [Ctacte].[total]) And ((Ctacte.Tipo) = 3 Or (Ctacte.Tipo) = 7)) " & _
      " ORDER BY Ctacte.Fecha "

rs.Open sql, conn, adLockOptimistic
If (rs.BOF And rs.EOF) = False Then
    rs.MoveFirst
    Do While Not rs.EOF
        
        sql = " SELECT Factxreci.Idcompbte, Ctacte.Fecha, Ctacte.IDcliente, Ctacte.Total, Sum(Factxreci.Pagado) AS SumaDePagado, Ctacte.Tipo, Ctacte.Nrosuc, Ctacte.NroCompbte, Ctacte.id, Ctacte.Anulado, Ctacte.Autorizado, Sum(IIf([pagado] Is Null,[total],[total]-[pagado])) AS resto " & _
              " FROM Ctacte LEFT JOIN Factxreci ON Ctacte.id = Factxreci.Idcompbte " & _
              " GROUP BY Factxreci.Idcompbte, Ctacte.Fecha, Ctacte.IDcliente, Ctacte.Total, Ctacte.Tipo, Ctacte.Nrosuc, Ctacte.NroCompbte, Ctacte.id, Ctacte.Anulado, Ctacte.Autorizado " & _
              " Having (((Ctacte.IDcliente) =  " & Id & " ) And ((Sum(FactXReci.pagado)) Is Null Or (Sum(FactXReci.pagado)) < [Ctacte].[total]) And ((Ctacte.Tipo) = 1 Or (Ctacte.Tipo) = 2) And ((Ctacte.Anulado) = False) And ((Ctacte.Autorizado) = True))  " & _
              " ORDER BY Ctacte.Fecha, Ctacte.Tipo, Ctacte.NroCompbte "
        
        
        rsfact.Open sql, conn, adLockOptimistic
        If (rsfact.BOF And rsfact.EOF) = False Then
            rsfact.MoveFirst
            
            If rsfact.Fields!Resto >= rs.Fields!SC Then
                sql = " INSERT INTO Factxreci ( Fecha, Idcompbte, Importe, Idcli, NroSuc, NroCompbte, Tipocomp ) " & _
                      " SELECT Ctacte.Fecha, Ctacte.id, Ctacte.Total, Ctacte.IDcliente, Ctacte.Nrosuc, Ctacte.NroCompbte, IIf([tipo]=1,'FC','ND') AS tipocmbte " & _
                      " From Ctacte WHERE  Ctacte.id = " & rsfact.Fields!Id
                conn.Execute (sql)
                
                Dim rsUltimo As New ADODB.Recordset
                Set rsUltimo = New ADODB.Recordset
                sql = " SELECT Factxreci.ID From FactXReci ORDER BY Factxreci.ID DESC "
                rsUltimo.Open sql, conn, adLockOptimistic
                If (rsUltimo.BOF And rsUltimo.EOF) = False Then
                    rsUltimo.MoveFirst
                    claveidultimo = rsUltimo.Fields!Id
                End If
                rsUltimo.Close
                sql = " UPDATE Factxreci, Ctacte SET  Factxreci.IDrecibo = [Ctacte].[ID] , Factxreci.Pagado = " & rs.Fields!SC & " " & _
                      " WHERE (((Factxreci.ID)= " & claveidultimo & " ) AND ((Ctacte.id)= " & rs.Fields!Id & " )) "
                conn.Execute (sql)
            End If
        End If
        rsfact.Close
        
        rs.MoveNext
    Loop
End If
rs.Close

End Function

Private Function NumSeguro(ByVal v As Variant) As Double
    NumSeguro = 0
    If IsNumeric(v) Then NumSeguro = CDbl(v)
End Function

Private Function limpioCmbTipoCheq()
    With CmbTipoCheq
        .Clear
        '.AddItem ""
        '.ItemData(.NewIndex) = 0
        
        .AddItem "Tercero"
        .ItemData(.NewIndex) = 0
        .AddItem "Echeq"
        .ItemData(.NewIndex) = 1
    End With
End Function


Private Sub SetPositionAndValue_cmb(Obj As Object, nLinea As Long, nCol As Long)
Dim OldRow As Long
Dim OldCol As Long

    With GridCheques
        OldCol = .Col
        OldRow = .Row
        
        .Row = nLinea
        .Col = nCol
        
        Obj.Top = .CellTop + .Top
        Obj.Left = .CellLeft + .Left
        Obj.Width = .CellWidth
        'Obj.Text = .Text
        
        .Row = OldRow
        .Col = OldCol
    End With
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
   
   sql = " Select  n.sucursal , n.Id  " & _
         " From pass as u " & _
         " Inner join PuestosVentaXComprobantes as  p  ON p.IdPuesto = u.IdPuesto " & _
         " Inner Join Nrofact as n ON n.Sucursal = p.sucursal " & _
         " Where u.IdUser  = " & nIdGLOBAL_ActualUser & _
         " AND n.Tipo = 15 " & _
         " AND n.Flato = " & Me.lblflato.BorderStyle & _
         " AND u.IdPuesto = " & nIdGLOBAL_ActualPuesto
    
    
    rs.Open sql, conn, adOpenStatic, adLockOptimistic
    Do While Not rs.EOF
        CmbNroSuc.AddItem IIf(IsNull(rs!sucursal), "", Format(rs!sucursal, "0000"))
        CmbNroSuc.ItemData(CmbNroSuc.NewIndex) = rs!Id
        i = i + 1
        rs.MoveNext
    Loop
    rs.Close
    conn.Close

If i >= 0 Then
    CmbNroSuc.ListIndex = 0
    'txtsucufact.Text = CmbNroSuc.Text
End If



End Sub












