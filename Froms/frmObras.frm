VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmObras 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Obras"
   ClientHeight    =   8130
   ClientLeft      =   1800
   ClientTop       =   1770
   ClientWidth     =   13275
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8130
   ScaleWidth      =   13275
   Begin TabDlg.SSTab SSTab1 
      Height          =   7815
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   13215
      _ExtentX        =   23310
      _ExtentY        =   13785
      _Version        =   393216
      Tabs            =   2
      TabHeight       =   520
      TabCaption(0)   =   "Detalle de la Obra"
      TabPicture(0)   =   "frmObras.frx":0000
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Label10"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Label9"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Label8"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Label7"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Label6"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Label3"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "Label2"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "Label5"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "Label1"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "Label11"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "Label4"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).Control(11)=   "Label12"
      Tab(0).Control(11).Enabled=   0   'False
      Tab(0).Control(12)=   "Label13"
      Tab(0).Control(12).Enabled=   0   'False
      Tab(0).Control(13)=   "Label27"
      Tab(0).Control(13).Enabled=   0   'False
      Tab(0).Control(14)=   "Label17"
      Tab(0).Control(14).Enabled=   0   'False
      Tab(0).Control(15)=   "GridCapataces"
      Tab(0).Control(15).Enabled=   0   'False
      Tab(0).Control(16)=   "txtDireccion"
      Tab(0).Control(16).Enabled=   0   'False
      Tab(0).Control(17)=   "Txtfechafinal"
      Tab(0).Control(17).Enabled=   0   'False
      Tab(0).Control(18)=   "txtContacto"
      Tab(0).Control(18).Enabled=   0   'False
      Tab(0).Control(19)=   "txtCliente"
      Tab(0).Control(19).Enabled=   0   'False
      Tab(0).Control(20)=   "Txtnroobra"
      Tab(0).Control(20).Enabled=   0   'False
      Tab(0).Control(21)=   "Txtfechainicio"
      Tab(0).Control(21).Enabled=   0   'False
      Tab(0).Control(22)=   "txtfecha"
      Tab(0).Control(22).Enabled=   0   'False
      Tab(0).Control(23)=   "txtdescripcion"
      Tab(0).Control(23).Enabled=   0   'False
      Tab(0).Control(24)=   "cmbProvincia"
      Tab(0).Control(24).Enabled=   0   'False
      Tab(0).Control(25)=   "TxtLocalidad"
      Tab(0).Control(25).Enabled=   0   'False
      Tab(0).Control(26)=   "txtTelefono"
      Tab(0).Control(26).Enabled=   0   'False
      Tab(0).Control(27)=   "txtCP"
      Tab(0).Control(27).Enabled=   0   'False
      Tab(0).Control(28)=   "Frame1"
      Tab(0).Control(28).Enabled=   0   'False
      Tab(0).Control(29)=   "txtObservaciones"
      Tab(0).Control(29).Enabled=   0   'False
      Tab(0).Control(30)=   "btnAgregarcap"
      Tab(0).Control(30).Enabled=   0   'False
      Tab(0).Control(31)=   "btnQuitarCapataz"
      Tab(0).Control(31).Enabled=   0   'False
      Tab(0).Control(32)=   "txtestimados"
      Tab(0).Control(32).Enabled=   0   'False
      Tab(0).ControlCount=   33
      TabCaption(1)   =   "Busqueda"
      TabPicture(1)   =   "frmObras.frx":001C
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "lblidobras"
      Tab(1).Control(1)=   "lblidobras2"
      Tab(1).Control(2)=   "DataGrid1"
      Tab(1).Control(3)=   "AdoControlBus"
      Tab(1).Control(4)=   "btnBuscar"
      Tab(1).Control(5)=   "Frame2"
      Tab(1).Control(6)=   "BtnLimpiar"
      Tab(1).ControlCount=   7
      Begin VB.CommandButton BtnLimpiar 
         Height          =   960
         Left            =   -64200
         Picture         =   "frmObras.frx":0038
         Style           =   1  'Graphical
         TabIndex        =   64
         Top             =   600
         Width           =   1020
      End
      Begin VB.TextBox txtestimados 
         Height          =   285
         Left            =   120
         TabIndex        =   61
         Top             =   3480
         Width           =   12855
      End
      Begin VB.Frame Frame2 
         Height          =   1095
         Left            =   -74880
         TabIndex        =   38
         Top             =   480
         Width           =   10575
         Begin VB.ComboBox cmbmodelo 
            DataField       =   "modelo"
            Height          =   315
            Left            =   1440
            TabIndex        =   46
            Tag             =   "id"
            Top             =   4920
            Width           =   2655
         End
         Begin VB.ComboBox cmbfabricante 
            DataField       =   "fabricante"
            Height          =   315
            Left            =   1680
            TabIndex        =   45
            Tag             =   "idfabricante"
            Top             =   4200
            Width           =   2655
         End
         Begin VB.ComboBox Combo2 
            Height          =   315
            Left            =   6840
            TabIndex        =   44
            Top             =   3360
            Width           =   1695
         End
         Begin VB.ComboBox cmbpartedemotor 
            Height          =   315
            Left            =   6840
            TabIndex        =   43
            Top             =   4320
            Width           =   1695
         End
         Begin VB.TextBox txtmedida1 
            Height          =   285
            Left            =   1440
            TabIndex        =   42
            Top             =   3480
            Width           =   3135
         End
         Begin VB.TextBox txtmedida2 
            Height          =   285
            Left            =   6840
            TabIndex        =   41
            Top             =   4800
            Width           =   1695
         End
         Begin VB.TextBox txtBusNroObra 
            Height          =   315
            Left            =   8160
            TabIndex        =   40
            Top             =   480
            Width           =   2175
         End
         Begin VB.ComboBox cmbBuscapataz 
            Height          =   315
            Left            =   3600
            Style           =   2  'Dropdown List
            TabIndex        =   39
            Tag             =   "codigo"
            Top             =   480
            Width           =   4215
         End
         Begin MSComCtl2.DTPicker DTPicker2 
            Height          =   300
            Left            =   1800
            TabIndex        =   47
            Top             =   480
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   529
            _Version        =   393216
            Format          =   49938433
            CurrentDate     =   38836
         End
         Begin MSComCtl2.DTPicker DTPicker1 
            Height          =   300
            Left            =   120
            TabIndex        =   48
            Top             =   480
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   529
            _Version        =   393216
            Format          =   49938433
            CurrentDate     =   38836
         End
         Begin VB.Label Label28 
            AutoSize        =   -1  'True
            Caption         =   "Nro. de Obra"
            Height          =   195
            Left            =   8160
            TabIndex        =   58
            Top             =   240
            Width           =   915
         End
         Begin VB.Label Label29 
            Caption         =   "Fabricante"
            Height          =   255
            Left            =   720
            TabIndex        =   57
            Top             =   4200
            Width           =   855
         End
         Begin VB.Label Label30 
            Caption         =   "Modelo"
            Height          =   255
            Left            =   480
            TabIndex        =   56
            Top             =   4920
            Width           =   615
         End
         Begin VB.Label Label32 
            Caption         =   "Combustible"
            Height          =   375
            Left            =   5880
            TabIndex        =   55
            Top             =   3360
            Width           =   975
         End
         Begin VB.Label Label33 
            Caption         =   "Parte de Motor"
            Height          =   255
            Left            =   5760
            TabIndex        =   54
            Top             =   4320
            Width           =   1095
         End
         Begin VB.Label Label34 
            Caption         =   "Medida 1"
            Height          =   255
            Left            =   480
            TabIndex        =   53
            Top             =   3480
            Width           =   735
         End
         Begin VB.Label Label35 
            Caption         =   "Medida 2"
            Height          =   255
            Left            =   5760
            TabIndex        =   52
            Top             =   4800
            Width           =   855
         End
         Begin VB.Label Label14 
            AutoSize        =   -1  'True
            Caption         =   "Capataz"
            Height          =   195
            Left            =   3600
            TabIndex        =   51
            Top             =   240
            Width           =   585
         End
         Begin VB.Label Label15 
            AutoSize        =   -1  'True
            Caption         =   "Fecha desde:"
            Height          =   195
            Left            =   120
            TabIndex        =   50
            Top             =   240
            Width           =   975
         End
         Begin VB.Label Label16 
            AutoSize        =   -1  'True
            Caption         =   "Fecha hasta:"
            Height          =   195
            Left            =   1800
            TabIndex        =   49
            Top             =   240
            Width           =   930
         End
      End
      Begin VB.CommandButton btnBuscar 
         Caption         =   "Buscar"
         Height          =   960
         Left            =   -63120
         Picture         =   "frmObras.frx":1286
         Style           =   1  'Graphical
         TabIndex        =   37
         Top             =   600
         Width           =   1020
      End
      Begin VB.CommandButton btnQuitarCapataz 
         Caption         =   "Quitar"
         Height          =   375
         Left            =   12000
         TabIndex        =   36
         Top             =   5160
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.CommandButton btnAgregarcap 
         Caption         =   "Agregar"
         Height          =   375
         Left            =   12000
         TabIndex        =   35
         Top             =   4680
         Width           =   975
      End
      Begin VB.TextBox txtObservaciones 
         Height          =   285
         Left            =   120
         TabIndex        =   34
         Top             =   4080
         Width           =   12855
      End
      Begin VB.Frame Frame1 
         Height          =   975
         Left            =   120
         TabIndex        =   28
         Top             =   6240
         Width           =   12855
         Begin VB.CommandButton btnBaja 
            Caption         =   "Eliminar"
            Height          =   600
            Left            =   2040
            Picture         =   "frmObras.frx":1883
            Style           =   1  'Graphical
            TabIndex        =   33
            Top             =   240
            Visible         =   0   'False
            Width           =   870
         End
         Begin VB.CommandButton btnGuardar 
            Caption         =   "Guardar"
            Height          =   600
            Left            =   10920
            Picture         =   "frmObras.frx":19CD
            Style           =   1  'Graphical
            TabIndex        =   32
            Top             =   240
            Width           =   870
         End
         Begin VB.CommandButton btnCancelar 
            Caption         =   "Cerrar"
            Height          =   600
            Left            =   11880
            Picture         =   "frmObras.frx":1B17
            Style           =   1  'Graphical
            TabIndex        =   31
            Top             =   240
            Width           =   870
         End
         Begin VB.CommandButton btnAlta 
            Caption         =   "Alta"
            Height          =   600
            Left            =   120
            Picture         =   "frmObras.frx":1C61
            Style           =   1  'Graphical
            TabIndex        =   30
            Top             =   240
            Width           =   870
         End
         Begin VB.CommandButton btnModificacion 
            Caption         =   "Modificar"
            Height          =   600
            Left            =   1080
            Picture         =   "frmObras.frx":21EB
            Style           =   1  'Graphical
            TabIndex        =   29
            Top             =   240
            Visible         =   0   'False
            Width           =   870
         End
      End
      Begin VB.TextBox txtCP 
         Enabled         =   0   'False
         Height          =   285
         Left            =   8040
         MaxLength       =   60
         TabIndex        =   23
         Top             =   2880
         Width           =   1215
      End
      Begin VB.TextBox txtTelefono 
         Enabled         =   0   'False
         Height          =   285
         Left            =   9480
         MaxLength       =   60
         TabIndex        =   21
         Top             =   2280
         Width           =   3495
      End
      Begin VB.TextBox TxtLocalidad 
         Enabled         =   0   'False
         Height          =   285
         Left            =   4920
         MaxLength       =   60
         TabIndex        =   19
         Top             =   2880
         Width           =   3015
      End
      Begin VB.ComboBox cmbProvincia 
         Enabled         =   0   'False
         Height          =   315
         Left            =   9480
         Style           =   2  'Dropdown List
         TabIndex        =   9
         Top             =   2880
         Width           =   3495
      End
      Begin VB.TextBox txtdescripcion 
         Enabled         =   0   'False
         Height          =   285
         Left            =   120
         MaxLength       =   60
         TabIndex        =   8
         Top             =   2280
         Width           =   9135
      End
      Begin VB.TextBox txtfecha 
         Height          =   285
         Left            =   120
         TabIndex        =   7
         Top             =   1080
         Width           =   1455
      End
      Begin VB.TextBox Txtfechainicio 
         Height          =   285
         Left            =   1680
         TabIndex        =   6
         Top             =   1680
         Width           =   1455
      End
      Begin VB.TextBox Txtnroobra 
         Height          =   285
         Left            =   120
         TabIndex        =   5
         Top             =   1680
         Width           =   1455
      End
      Begin VB.TextBox txtCliente 
         Enabled         =   0   'False
         Height          =   285
         Left            =   4800
         MaxLength       =   60
         TabIndex        =   4
         Top             =   1680
         Width           =   4455
      End
      Begin VB.TextBox txtContacto 
         Enabled         =   0   'False
         Height          =   285
         Left            =   9480
         MaxLength       =   60
         TabIndex        =   3
         Top             =   1680
         Width           =   3495
      End
      Begin VB.TextBox Txtfechafinal 
         Height          =   285
         Left            =   3240
         TabIndex        =   2
         Top             =   1680
         Width           =   1455
      End
      Begin VB.TextBox txtDireccion 
         Enabled         =   0   'False
         Height          =   285
         Left            =   120
         MaxLength       =   60
         TabIndex        =   1
         Top             =   2880
         Width           =   4695
      End
      Begin MSFlexGridLib.MSFlexGrid GridCapataces 
         Height          =   1575
         Left            =   120
         TabIndex        =   27
         Top             =   4680
         Width           =   11655
         _ExtentX        =   20558
         _ExtentY        =   2778
         _Version        =   393216
         SelectionMode   =   1
         Appearance      =   0
      End
      Begin MSAdodcLib.Adodc AdoControlBus 
         Height          =   330
         Left            =   -65400
         Top             =   720
         Visible         =   0   'False
         Width           =   1560
         _ExtentX        =   2752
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
         Height          =   5535
         Left            =   -74880
         TabIndex        =   59
         Top             =   1680
         Width           =   12735
         _ExtentX        =   22463
         _ExtentY        =   9763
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
               Format          =   "0"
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
      Begin VB.Label lblidobras2 
         Caption         =   "0"
         DataField       =   "Obras.Id"
         DataSource      =   "AdoControlBus"
         Height          =   255
         Left            =   -73200
         TabIndex        =   63
         Top             =   7320
         Width           =   615
      End
      Begin VB.Label Label17 
         AutoSize        =   -1  'True
         Caption         =   "Estimados:"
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
         TabIndex        =   62
         Top             =   3240
         Width           =   930
      End
      Begin VB.Label lblidobras 
         Caption         =   "0"
         DataField       =   "Id"
         DataSource      =   "AdoControlBus"
         Height          =   255
         Left            =   -74520
         TabIndex        =   60
         Top             =   7320
         Width           =   615
      End
      Begin VB.Label Label27 
         AutoSize        =   -1  'True
         Caption         =   "Observaciones de la Obra"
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
         TabIndex        =   26
         Top             =   3840
         Width           =   2220
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         Caption         =   "Capatas de la Obra:"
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
         TabIndex        =   25
         Top             =   4440
         Width           =   1710
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         Caption         =   "CP "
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
         Left            =   8040
         TabIndex        =   24
         Top             =   2640
         Width           =   315
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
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
         Height          =   195
         Left            =   9480
         TabIndex        =   22
         Top             =   2040
         Width           =   825
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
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
         Left            =   4920
         TabIndex        =   20
         Top             =   2640
         Width           =   900
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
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
         Height          =   195
         Left            =   9480
         TabIndex        =   18
         Top             =   2640
         Width           =   975
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Detalle de la Obra:"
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
         TabIndex        =   17
         Top             =   2040
         Width           =   1620
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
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
         Height          =   195
         Left            =   120
         TabIndex        =   16
         Top             =   840
         Width           =   600
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "N° de Obra:"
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
         TabIndex        =   15
         Top             =   1440
         Width           =   1020
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Fecha de Inicio:"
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
         Left            =   1680
         TabIndex        =   14
         Top             =   1440
         Width           =   1395
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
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
         Height          =   195
         Left            =   4800
         TabIndex        =   13
         Top             =   1440
         Width           =   660
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Contacto:  "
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
         Left            =   9480
         TabIndex        =   12
         Top             =   1440
         Width           =   960
      End
      Begin VB.Label Label9 
         Caption         =   "Fecha de Obra Terminada"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Left            =   3240
         TabIndex        =   11
         Top             =   1245
         Width           =   1380
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Dirección:  "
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
         TabIndex        =   10
         Top             =   2640
         Width           =   1005
      End
   End
End
Attribute VB_Name = "frmObras"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim rsEquipos As New ADODB.Recordset
Dim rsInsumos As New ADODB.Recordset
Dim rsHerramientas As New ADODB.Recordset
Dim RSObras As New ADODB.Recordset
Dim RSCXOB As New ADODB.Recordset

Dim rsAux As New ADODB.Recordset
Dim sConn As New ADODB.Connection
Dim lInEdit As Boolean





Private Sub btnconfirmar_Click()

End Sub

Private Sub btnAgregarcap_Click()

OPBusqueda = ""
OPBusqueda = "BUSCAXOBRA"
'frmCapataces.Show vbModal
OPBusqueda = ""
End Sub

Private Sub btnAlta_Click()
    EnableEdit True
    Call limpiarcontrolesauto(Me)
    Call ConfGrillaCapataces
    Call provincia
    Call NumInv
    txtfecha.Text = Date
    Txtfechainicio.Text = Date
    txtCliente.SetFocus
End Sub

Private Sub btnBuscar_Click()
'GetRightCode2
'MsgBox GetLeftCode2(Me.cmbBuscapataz.Text)
'MsgBox Int( GetRightCode2(Me.cmbBuscapataz.Text))
txtBusNroObra.Text = Format(txtBusNroObra.Text, "00000000")
Call BUSOBRAS

End Sub

Private Sub btnCancelar_Click()


    If lInEdit Then
        
        
        
        Call limpiarcontrolesauto(Me)
        Call EnableEdit(False)
        Call ConfGrillaCapataces
        Call provincia

        
        
        
        
        'nvo = False
        'If rsos.RecordCount > 0 Then
        '    rsos.MoveLast
        'End If
        'Call VolcarPantalla
    Else
        sConn.Close
        Unload Me
    End If




'Unload Me


End Sub


Private Sub btnGuardar_Click()


Dim sMsg As String
    
    sMsg = ""
    If txtfecha.Text = "" Then
        sMsg = sMsg & Chr(13) & "- Fecha de la Obra"
    End If
    
    If Txtnroobra.Text = "" Then
        sMsg = sMsg & Chr(13) & "- Nro. de Obra"
    End If
    
    If Txtfechainicio.Text = "" Then
        sMsg = sMsg & Chr(13) & "- Fecha de inicio"
    End If
    
    
    
    If cmbProvincia.Text = "" Then
        sMsg = sMsg & Chr(13) & "- Provincia"
    End If

    
    If Me.GridCapataces.Rows <= 1 Then
        sMsg = sMsg & Chr(13) & "- Debe Agregar capataz a la Obra"
    End If
    
    
    'If cmbTipoProve.Text = "" Then
    '    sMsg = sMsg & Chr(13) & "- Tipo de Proveedor"
    'End If
    
    'If cmbTipo.Text = "" Then
    '    sMsg = sMsg & Chr(13) & "- Tipo de Operacion"
    'End If
    
    'If lblTot_2.Caption = "" Then
    '    sMsg = sMsg & Chr(13) & "- Sub total"
    'End If
    
    'If txtNeto.Text = "" Then
    '    sMsg = sMsg & Chr(13) & "- Importe Neto"
    'End If

    
    If sMsg <> "" Then
        sMsg = "Faltan los siguiente datos para poder guardar la obra" & sMsg
        MsgBox sMsg, vbInformation, "Atencion"
    Else
        Call GrabarDatos
        Call NumSuma
        
        MsgBox "Nueva obra correctamente ingresada", vbInformation, "OBRAS"
        
        Call limpiarcontrolesauto(Me)
        Call EnableEdit(False)
        Call ConfGrillaCapataces
        Call provincia
    
        
    End If

    


End Sub


Private Sub BtnLimpiar_Click()

Call Cargacapataz

txtBusNroObra.Text = ""


End Sub

Private Sub DataGrid1_KeyPress(KeyAscii As Integer)

If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    
    If OPBusqueda = "EQUIPOSXOBRAS" Then
        If Len(Trim$(cmbBuscapataz.Text)) = 0 And Len(Trim$(cmbBuscapataz.Text)) = 0 Then
            frmEquiposporobras.cargocapataz Me.lblidobras.Caption
        Else
            frmEquiposporobras.cargocapataz Me.lblidobras2.Caption
        End If
        sConn.Close
        Unload Me
    
    
    ElseIf OPBusqueda = "BUSQEQXOBRAS" Then
        If Len(Trim$(cmbBuscapataz.Text)) = 0 And Len(Trim$(cmbBuscapataz.Text)) = 0 Then
            frmEquiposporobras.busq1 Me.lblidobras.Caption
        Else
            frmEquiposporobras.busq1 Me.lblidobras2.Caption
        End If
        sConn.Close
        Unload Me

    
    ElseIf OPBusqueda = "DEVOLXOBRAS" Then
        If Len(Trim$(cmbBuscapataz.Text)) = 0 And Len(Trim$(cmbBuscapataz.Text)) = 0 Then
            frmDevoluciones.cargodatos Me.lblidobras.Caption
        Else
            frmDevoluciones.cargodatos Me.lblidobras2.Caption
        End If
        sConn.Close
        Unload Me
    
    ElseIf OPBusqueda = "BUSDEVOLOBRAS" Then
        If Len(Trim$(cmbBuscapataz.Text)) = 0 And Len(Trim$(cmbBuscapataz.Text)) = 0 Then
            frmDevoluciones.busq11 Me.lblidobras.Caption
        Else
            frmDevoluciones.busq11 Me.lblidobras2.Caption
        End If
        sConn.Close
        Unload Me

    ElseIf OPBusqueda = "OBRASXSALIDAS" Then
        If Len(Trim$(cmbBuscapataz.Text)) = 0 And Len(Trim$(cmbBuscapataz.Text)) = 0 Then
            frmListadoHXobras.Muestralaobra Me.lblidobras.Caption
        Else
            frmListadoHXobras.Muestralaobra Me.lblidobras2.Caption
        End If
        sConn.Close
        Unload Me
    Else
        RSObras.Close
        If Len(Trim$(cmbBuscapataz.Text)) = 0 And Len(Trim$(cmbBuscapataz.Text)) = 0 Then
            RSObras.Open "SELECT * From Obras where Id =  " & CDbl(lblidobras.Caption) & "  ", sConn, adOpenDynamic, adLockOptimistic
        Else
            RSObras.Open "SELECT * From Obras where Id =  " & CDbl(lblidobras2.Caption) & "  ", sConn, adOpenDynamic, adLockOptimistic
        End If
        Call MostrarRegistro
        Me.SSTab1.Tab = 0
        RSObras.Close
        RSObras.Open "SELECT * From  Obras ", sConn, adOpenDynamic, adLockOptimistic
    End If
    'txtDireccion.SetFocus
End If






'frmObras.Show vbModal
'OPBusqueda = ""












End Sub

Private Sub Form_Load()


CenterWinobras Me
Dim ssql As String

    
sConn.Open sConBDSolicitudes

'rsEquipos.Open "SELECT * From Equipos Order By Id_Eq ", sConn, adOpenDynamic, adLockOptimistic
    
    
    
RSObras.Open "SELECT * From  Obras ", sConn, adOpenDynamic, adLockOptimistic
    
    


Call limpiarcontrolesauto(Me)
Call EnableEdit(False)
Call ConfGrillaCapataces
Call provincia


Call Cargacapataz


Me.DTPicker1.Value = Date - 150
Me.DTPicker2.Value = Date

SSTab1.Tab = 0


If OPBusqueda = "EQUIPOSXOBRAS" Then
    Call BUSOBRAS
    SSTab1.Tab = 1
End If



If OPBusqueda = "OBRASXSALIDAS" Then
    Call BUSOBRAS
    SSTab1.Tab = 1
End If



If OPBusqueda = "DEVOLXOBRAS" Then
    Call BUSOBRAS
    SSTab1.Tab = 1
End If


If OPBusqueda = "BUSQEQXOBRAS" Then
    Call BUSOBRAS
    SSTab1.Tab = 1
End If


If OPBusqueda = "BUSDEVOLOBRAS" Then
    Call BUSOBRAS
    SSTab1.Tab = 1
End If




'BUSQEQXOBRAS






    Call PieDeFormulario(Me)
End Sub




Private Sub CenterWinobras(Win As Object)
    Win.Top = (Screen.Height - Win.Height) / 2
    Win.Left = (Screen.Width - Win.Width) / 2
End Sub

Function EnableEdit(lEdit As Boolean)
lInEdit = lEdit

    
    
    txtfecha.Enabled = lEdit
    Txtnroobra.Enabled = lEdit
    Txtfechainicio.Enabled = lEdit
    Txtfechafinal.Enabled = lEdit
    txtCliente.Enabled = lEdit
    txtContacto.Enabled = lEdit
    txtdescripcion.Enabled = lEdit
    txtDireccion.Enabled = lEdit
    
    TxtLocalidad.Enabled = lEdit
    txtCP.Enabled = lEdit
    txtTelefono.Enabled = lEdit
    
    txtestimados.Enabled = lEdit
    
    txtObservaciones.Enabled = lEdit
    
    
    cmbProvincia.Enabled = lEdit
    
    
    
    GridCapataces.Enabled = lEdit
    
    
    
    btnAgregarcap.Enabled = lEdit
    Me.btnQuitarCapataz.Enabled = lEdit
    
    
    Me.SSTab1.TabVisible(1) = Not lEdit
    
    btnAlta.Enabled = Not lEdit
    btnBaja.Enabled = Not lEdit
    btnModificacion.Enabled = Not lEdit
    btnGuardar.Enabled = lEdit
    btnCancelar.Caption = IIf(lEdit, "Cancelar", "Cerrar")
    'If lEdit = False Then lNew = False



End Function





Private Function NumInv()
rsAux.Open "SELECT Tabla, NroCod From Auxiliar WHERE Tabla= 'Obras' ", sConn, adOpenDynamic, adLockOptimistic
If (rsAux.BOF And rsAux.EOF) = False Then
    Txtnroobra.Text = rsAux.Fields!NroCod + 1
    Txtnroobra.Text = Format(Txtnroobra.Text, "00000000")
    'MsgBox Int(Txtnroobra.Text)
    'NrosNC = Format(rs!NroFact, "00000000")
End If
rsAux.Close
End Function






Private Function ConfGrillaCapataces()

Dim s As Integer

    With GridCapataces
        .Clear
        .Cols = 8
        .Rows = 1
        .TextMatrix(0, 1) = "Id"
        .TextMatrix(0, 2) = "Nombre"
        .TextMatrix(0, 3) = "Apellido"
        .TextMatrix(0, 4) = "Telefono"
        .TextMatrix(0, 5) = "Fecha desde"
        .TextMatrix(0, 6) = "Fecha hasta"
        .TextMatrix(0, 7) = "Observaciones"
        
        
        
        .ColWidth(0) = 0
        .ColWidth(1) = 0
        .ColWidth(2) = 2000
        .ColWidth(3) = 2000
        .ColWidth(4) = 1500
        .ColWidth(5) = 1500
        .ColWidth(6) = 1500
        .ColWidth(7) = 3000
        
        
        
        
        For s = 0 To 7
            .Row = 0
            .Col = s
            .CellFontBold = True
            .CellBackColor = vbCyan
        
        Next s

        
        
        
    End With
End Function












'los recursos utilizados son

'Personal en obra
'Insumos
'Herramientas
'Equipos
'Otros Gastos















Private Sub GridCapataces_DblClick()

If Not GridCapataces.RowSel = 0 Then

    OPBusqueda = ""
    OPBusqueda = "EDITCXOBRAS"
    frmAsignacapataz.fila1 = Int(GridCapataces.RowSel)

    frmAsignacapataz.cod1 = Int(GridCapataces.TextMatrix(GridCapataces.RowSel, 1))
    frmAsignacapataz.Show vbModal
    OPBusqueda = ""

End If

End Sub


Private Function provincia()
Dim prov As New ADODB.Recordset
Me.cmbProvincia.Clear
'RStipoAsig.Open "SELECT TiposHerramientas.ID, TiposHerramientas.Desc, TiposHerramientas.abreviado " & _
                "From TiposHerramientas ORDER BY TiposHerramientas.Desc " , sConn, adLockOptimistic

prov.Open " SELECT  Descripcion FROM Provincias  order by  Descripcion  ", sConn, adLockOptimistic
prov.Requery
If (prov.BOF And prov.EOF) = False Then
    prov.MoveFirst
    Do While Not prov.EOF
        cmbProvincia.AddItem prov.Fields("Descripcion")
        prov.MoveNext
    Loop
End If
prov.Close
End Function



Private Function limpiar()
    
    txtfecha.Text = ""
    Txtnroobra.Text = ""
    Txtfechainicio.Text = ""
    Txtfechafinal.Text = ""
    txtCliente.Text = ""
    txtContacto.Text = ""
    txtdescripcion.Text = ""
    txtDireccion.Text = ""
    
    TxtLocalidad.Text = ""
    txtCP.Text = ""
    txtTelefono.Text = ""
    txtObservaciones.Text = ""
    Me.txtestimados.Text = ""
    
    
End Function








Private Sub SSTab1_Click(PreviousTab As Integer)

    If SSTab1.Tab = 1 Then
        Call BUSOBRAS
    End If


End Sub

Private Sub txtCliente_KeyPress(KeyAscii As Integer)
'f = UCase(Chr(KeyAscii))
'KeyAscii = Asc(f)

If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    txtContacto.SetFocus
End If

End Sub

Private Sub txtContacto_KeyPress(KeyAscii As Integer)

If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    txtdescripcion.SetFocus
End If


End Sub

Private Sub txtCP_KeyPress(KeyAscii As Integer)

If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    txtTelefono.SetFocus
End If



End Sub

Private Sub txtdescripcion_KeyPress(KeyAscii As Integer)

If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    txtDireccion.SetFocus
End If




End Sub

Private Sub txtDireccion_KeyPress(KeyAscii As Integer)

If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    TxtLocalidad.SetFocus
End If


End Sub

Private Sub txtfecha_KeyPress(KeyAscii As Integer)

    KeyAscii = fmtFecha(txtfecha, KeyAscii)




End Sub


Private Sub Txtfechafinal_KeyPress(KeyAscii As Integer)
    KeyAscii = fmtFecha(Txtfechafinal, KeyAscii)
End Sub


Private Sub Txtfechainicio_KeyPress(KeyAscii As Integer)

    KeyAscii = fmtFecha(Txtfechainicio, KeyAscii)

End Sub

Private Sub TxtLocalidad_KeyPress(KeyAscii As Integer)

If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    txtCP.SetFocus
End If



End Sub

Private Sub txtTelefono_KeyPress(KeyAscii As Integer)

If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    txtObservaciones.SetFocus
End If


End Sub




Private Sub GrabarDatos()
Dim IDOBRAS As Integer


With RSObras
    
    .AddNew
        
        IDOBRAS = .Fields("Id").Value
        
        .Fields("NumObra").Value = Txtnroobra.Text
        .Fields("Fecha").Value = txtfecha.Text
        .Fields("fechaIni").Value = Txtfechainicio.Text
        .Fields("Anulada").Value = "N"
        .Fields("Terninada").Value = "N"
        
        
        If Len(Trim$(Me.Txtfechafinal.Text)) > 0 Then
            .Fields("fechaOTerminada").Value = Txtfechafinal.Text
        End If
        
        If Len(Trim$(Me.txtCliente.Text)) > 0 Then
            .Fields("Cliente").Value = txtCliente.Text
        End If
        
        If Len(Trim$(Me.txtContacto.Text)) > 0 Then
            .Fields("Contacto").Value = txtContacto.Text
        End If
        
        If Len(Trim$(Me.txtdescripcion.Text)) > 0 Then
            .Fields("DetalleOb").Value = txtdescripcion.Text
        End If
        
        If Len(Trim$(Me.txtDireccion.Text)) > 0 Then
            .Fields("Direccion").Value = txtDireccion.Text
        End If
        
        If Len(Trim$(Me.cmbProvincia.Text)) > 0 Then
            .Fields("provincia").Value = cmbProvincia.Text
        End If
        
        If Len(Trim$(Me.TxtLocalidad.Text)) > 0 Then
            .Fields("Localidad").Value = TxtLocalidad.Text
        End If
        
        If Len(Trim$(Me.txtCP.Text)) > 0 Then
            .Fields("CP").Value = txtCP.Text
        End If
        
        If Len(Trim$(Me.txtTelefono.Text)) > 0 Then
            .Fields("Telefono").Value = txtTelefono.Text
        End If
        
        If Len(Trim$(Me.txtestimados.Text)) > 0 Then
            .Fields("Recestimados").Value = txtestimados.Text
        End If
        
        
        
        If Len(Trim$(Me.txtObservaciones.Text)) > 0 Then
            .Fields("Observacines").Value = txtObservaciones.Text
        End If
        
    
    
    
    
    
    .Update

End With

RSCXOB.Open "SELECT * From  capxobras ", sConn, adOpenDynamic, adLockOptimistic
Dim i As Integer
For i = 1 To Me.GridCapataces.Rows - 1
    With RSCXOB
        .AddNew
            .Fields("IdObra").Value = IDOBRAS
            .Fields("Idcapataz").Value = GridCapataces.TextMatrix(i, 1)
            
            If Len(Trim$(GridCapataces.TextMatrix(i, 5))) > 0 Then
                .Fields("FechaInicio").Value = GridCapataces.TextMatrix(i, 5)
            End If
            
            If Len(Trim$(GridCapataces.TextMatrix(i, 6))) > 0 Then
                .Fields("fechahasta").Value = GridCapataces.TextMatrix(i, 6)
            End If
            
            If Len(Trim$(GridCapataces.TextMatrix(i, 7))) > 0 Then
                .Fields("Observaciones").Value = GridCapataces.TextMatrix(i, 7)
            End If
            
        .Update
    End With
Next i
RSCXOB.Close

End Sub





Private Function NumSuma()
rsAux.Open "SELECT Tabla, NroCod From Auxiliar WHERE Tabla= 'Obras' ", sConn, adOpenDynamic, adLockOptimistic
If (rsAux.BOF And rsAux.EOF) = False Then
        rsAux.Fields!NroCod = Int(Txtnroobra.Text)
    rsAux.Update
End If
rsAux.Close
End Function




















Private Function Cargacapataz()

cmbBuscapataz.Clear
Dim RSCapataz As New ADODB.Recordset
RSCapataz.Open " SELECT capataces.Nombres, capataces.Apellido, capataces.codigo FROM capataces ", sConn, adLockOptimistic
RSCapataz.Requery

If (RSCapataz.BOF And RSCapataz.EOF) = False Then
    RSCapataz.MoveFirst
    Do While Not RSCapataz.EOF
        cmbBuscapataz.AddItem RSCapataz.Fields("Nombres") & "  " & RSCapataz.Fields("Apellido") & " - " & RSCapataz.Fields("codigo")
        RSCapataz.MoveNext
    Loop
End If
RSCapataz.Close

End Function


Private Sub MostrarRegistro()
    Call ResetData
    If (RSObras.BOF And RSObras.EOF) = False Then
        
        txtfecha.Text = RSObras.Fields("Fecha").Value
        Txtnroobra.Text = RSObras.Fields("NumObra").Value
        Txtfechainicio.Text = RSObras.Fields("fechaIni").Value
        Txtfechafinal.Text = IIf(IsNull(RSObras.Fields("fechaOTerminada").Value) = True, ".", RSObras.Fields("fechaOTerminada").Value)
        txtCliente.Text = IIf(IsNull(RSObras.Fields("Cliente").Value) = True, ".", RSObras.Fields("Cliente").Value)
        txtContacto.Text = IIf(IsNull(RSObras.Fields("Contacto").Value) = True, ".", RSObras.Fields("Contacto").Value)
        txtdescripcion.Text = IIf(IsNull(RSObras.Fields("DetalleOb").Value) = True, ".", RSObras.Fields("DetalleOb").Value)
        txtDireccion.Text = IIf(IsNull(RSObras.Fields("Direccion").Value) = True, ".", RSObras.Fields("Direccion").Value)
        TxtLocalidad.Text = IIf(IsNull(RSObras.Fields("Localidad").Value) = True, ".", RSObras.Fields("Localidad").Value)
        txtCP.Text = IIf(IsNull(RSObras.Fields("CP").Value) = True, ".", RSObras.Fields("CP").Value)
        txtTelefono.Text = IIf(IsNull(RSObras.Fields("Telefono").Value) = True, ".", RSObras.Fields("Telefono").Value)
        Me.txtestimados.Text = IIf(IsNull(RSObras.Fields("Recestimados").Value) = True, ".", RSObras.Fields("Recestimados").Value)
        txtObservaciones.Text = IIf(IsNull(RSObras.Fields("Observacines").Value) = True, ".", RSObras.Fields("Observacines").Value)
        cmbProvincia.Text = IIf(IsNull(RSObras.Fields("provincia").Value) = True, ".", RSObras.Fields("provincia").Value)
    
        
        Call busqcapataz
        
    End If
End Sub



Private Sub ResetData()
    Call limpiarcontrolesauto(Me)
    Call ConfGrillaCapataces
    Call provincia
End Sub








Private Function busqcapataz()

'.TextMatrix(0, 1) = "Id"
'.TextMatrix(0, 2) = "Nombre"
'.TextMatrix(0, 3) = "Apellido"
'.TextMatrix(0, 4) = "Telefono"
'.TextMatrix(0, 5) = "Fecha desde"
'.TextMatrix(0, 6) = "Fecha hasta"
'.TextMatrix(0, 7) = "Observaciones"

Dim RSCapataz As New ADODB.Recordset
'RSObras.Open "SELECT * From Obras where Id =  " & CDbl(lblidobras.Caption) & "  ", sConn, adOpenDynamic, adLockOptimistic

If Len(Trim$(cmbBuscapataz.Text)) = 0 And Len(Trim$(cmbBuscapataz.Text)) = 0 Then
    RSCapataz.Open "SELECT Obras.Id, capataces.Id, capataces.codigo, capataces.Nombres, capataces.Apellido, capataces.telefono, capxobras.FechaInicio, capxobras.fechahasta, capxobras.Observaciones  " & _
                   "FROM Obras INNER JOIN (capataces INNER JOIN capxobras ON capataces.Id = capxobras.Idcapataz) ON Obras.Id = capxobras.IdObra " & _
                   "WHERE  Obras.Id= " & CDbl(lblidobras.Caption) & " ", sConn, adLockOptimistic
Else
    RSCapataz.Open "SELECT Obras.Id, capataces.Id, capataces.codigo, capataces.Nombres, capataces.Apellido, capataces.telefono, capxobras.FechaInicio, capxobras.fechahasta, capxobras.Observaciones  " & _
                   "FROM Obras INNER JOIN (capataces INNER JOIN capxobras ON capataces.Id = capxobras.Idcapataz) ON Obras.Id = capxobras.IdObra " & _
                   "WHERE  Obras.Id= " & CDbl(lblidobras2.Caption) & " ", sConn, adLockOptimistic
End If

RSCapataz.Requery
If (RSCapataz.BOF And RSCapataz.EOF) = False Then
    RSCapataz.MoveFirst
    Do While Not RSCapataz.EOF
        'cmbBuscapataz.AddItem RSCapataz.Fields("Nombres") & "  " & RSCapataz.Fields("Apellido") & " - " & RSCapataz.Fields("codigo")
        
        
        
        '.TextMatrix(0, 1) = "Id"
        '.TextMatrix(0, 2) = "Nombre"
        '.TextMatrix(0, 3) = "Apellido"
        '.TextMatrix(0, 4) = "Telefono"
        '.TextMatrix(0, 5) = "Fecha desde"
        '.TextMatrix(0, 6) = "Fecha hasta"
        '.TextMatrix(0, 7) = "Observaciones"

        
        
        GridCapataces.AddItem ""
        GridCapataces.TextMatrix(GridCapataces.Rows - 1, 1) = IIf(IsNull(RSCapataz.Fields("capataces.Id")) = False, RSCapataz.Fields("capataces.Id"), "")
        GridCapataces.TextMatrix(GridCapataces.Rows - 1, 2) = IIf(IsNull(RSCapataz.Fields("Nombres")) = False, RSCapataz.Fields("Nombres"), "")
        GridCapataces.TextMatrix(GridCapataces.Rows - 1, 3) = IIf(IsNull(RSCapataz.Fields("Apellido")) = False, RSCapataz.Fields("Apellido"), "")
        GridCapataces.TextMatrix(GridCapataces.Rows - 1, 4) = IIf(IsNull(RSCapataz.Fields("telefono")) = False, RSCapataz.Fields("telefono"), "")
        GridCapataces.TextMatrix(GridCapataces.Rows - 1, 5) = IIf(IsNull(RSCapataz.Fields("FechaInicio")) = False, RSCapataz.Fields("FechaInicio"), "")
        GridCapataces.TextMatrix(GridCapataces.Rows - 1, 6) = IIf(IsNull(RSCapataz.Fields("fechahasta")) = False, RSCapataz.Fields("fechahasta"), "")
        GridCapataces.TextMatrix(GridCapataces.Rows - 1, 7) = IIf(IsNull(RSCapataz.Fields("Observaciones")) = False, RSCapataz.Fields("Observaciones"), "")
        RSCapataz.MoveNext
    Loop
End If
RSCapataz.Close

End Function









Private Function BUSOBRAS()
    
    Dim ssql As String
    
    MousePointer = vbHourglass
    
    ssql = ""
    
    If Len(Trim$(Me.cmbBuscapataz.Text)) > 0 Then
        ssql = " capataces.codigo  = " & Int(GetRightCode2(Me.cmbBuscapataz.Text)) & " "
    End If
    
        
        
            
    If Len(Trim$(Me.txtBusNroObra.Text)) > 0 Then
        ssql = IIf(Len(ssql) > 0, ssql & " AND ", "")
        ssql = ssql & " Obras.NumObra = '" & txtBusNroObra.Text & "'"
    End If
    
    
    
    
    
    
    
    AdoControlBus.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0; " & _
                                     "Data Source=" & sPathBase & "\base.mdb; " & _
                                     "Persist Security Info=False"
    
    If ssql = "" Then
            Me.AdoControlBus.RecordSource = " SELECT Obras.Id, Obras.NumObra, Obras.fecha, Obras.fechaIni, Obras.fechaOTerminada, Obras.DetalleOb, Obras.Cliente, Obras.Direccion, Obras.Provincia, Obras.Localidad, Obras.Observacines, Obras.Anulada, Obras.Terninada " & _
                                            " From Obras WHERE  Obras.fecha Between  #" & Format(DTPicker1.Value, "mm/dd/yy") & "#  And  #" & Format(DTPicker2.Value, "mm/dd/yy") & "#     order by   Obras.fecha , Obras.Id  "

    Else
            
            

            
            
            Me.AdoControlBus.RecordSource = " SELECT Obras.Id, Obras.NumObra, Obras.fecha, Obras.fechaIni, Obras.fechaOTerminada,    Obras.DetalleOb   ,  Obras.Cliente,   Obras.Direccion, Obras.Provincia, Obras.Localidad , Obras.Observacines  , capataces.codigo  , capataces.Id  " & _
                                            " FROM (Obras INNER JOIN capxobras ON Obras.Id = capxobras.IdObra) INNER JOIN capataces ON capxobras.Idcapataz = capataces.Id " & _
                                            " WHERE  Obras.fecha Between  #" & Format(DTPicker1.Value, "mm/dd/yy") & "#  And  #" & Format(DTPicker2.Value, "mm/dd/yy") & "# " & IIf(Len(ssql) > 0, " AND " & ssql, "") & "   order by   Obras.fecha , Obras.Id  "

    End If
    
    
    
    AdoControlBus.Refresh
    Set DataGrid1.DataSource = AdoControlBus.Recordset
    
    DataGrid1.Columns(0).Width = 0
    DataGrid1.Columns(1).Width = 1000   'codigo
    DataGrid1.Columns(2).Width = 1500   'descripcion
    DataGrid1.Columns(3).Width = 1500   'marca
    DataGrid1.Columns(4).Width = 1500   'modelo
    DataGrid1.Columns(5).Width = 3500    'dominio
    DataGrid1.Columns(6).Width = 2000   'tipo
    DataGrid1.Columns(7).Width = 3000   'combustible
    DataGrid1.Columns(8).Width = 1800   'combustible
    DataGrid1.Columns(9).Width = 1800   'combustible
    DataGrid1.Columns(10).Width = 4000  'combustible
    DataGrid1.Columns(11).Width = 0
    DataGrid1.Columns(12).Width = 0
    
    
    
    MousePointer = vbNormal
    
    'AdoControlBus.Refresh

    
    DataGrid1.Col = 1
    
    
    'DataGrid1.SetFocus

    




End Function

