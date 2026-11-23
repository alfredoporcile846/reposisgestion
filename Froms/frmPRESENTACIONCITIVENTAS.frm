VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmPRESENTACIONCITIVENTAS 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Presentacion de CITI  ventas y compras"
   ClientHeight    =   8850
   ClientLeft      =   2355
   ClientTop       =   1515
   ClientWidth     =   12840
   Icon            =   "frmPRESENTACIONCITIVENTAS.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8850
   ScaleWidth      =   12840
   Begin VB.CommandButton btnsalir 
      Caption         =   "Salir"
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
      Left            =   11160
      TabIndex        =   21
      Top             =   8040
      Width           =   1575
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   7815
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   12555
      _ExtentX        =   22146
      _ExtentY        =   13785
      _Version        =   393216
      Style           =   1
      Tabs            =   2
      TabHeight       =   520
      TabCaption(0)   =   "Ventas"
      TabPicture(0)   =   "frmPRESENTACIONCITIVENTAS.frx":0442
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Label8"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "lblIVA"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Label6"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Label5"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "lblSubTotal1"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "lblTotalciti"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "lblNOGravado"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "Label9"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "Label7"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "lblimpuestos"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "gridDetalle2"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).Control(11)=   "gridDetalle"
      Tab(0).Control(11).Enabled=   0   'False
      Tab(0).Control(12)=   "Frame2"
      Tab(0).Control(12).Enabled=   0   'False
      Tab(0).Control(13)=   "Frame1"
      Tab(0).Control(13).Enabled=   0   'False
      Tab(0).Control(14)=   "btnimprimir"
      Tab(0).Control(14).Enabled=   0   'False
      Tab(0).Control(15)=   "btnexcel"
      Tab(0).Control(15).Enabled=   0   'False
      Tab(0).Control(16)=   "BtnIVAVtas"
      Tab(0).Control(16).Enabled=   0   'False
      Tab(0).ControlCount=   17
      TabCaption(1)   =   "Compras"
      TabPicture(1)   =   "frmPRESENTACIONCITIVENTAS.frx":045E
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Frame4"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).Control(1)=   "BtnIVACompras"
      Tab(1).Control(1).Enabled=   0   'False
      Tab(1).Control(2)=   "Command5"
      Tab(1).Control(2).Enabled=   0   'False
      Tab(1).Control(3)=   "btngenerarCITICompras"
      Tab(1).Control(3).Enabled=   0   'False
      Tab(1).Control(4)=   "Frame3"
      Tab(1).Control(4).Enabled=   0   'False
      Tab(1).Control(5)=   "GrdCptesCopras"
      Tab(1).Control(5).Enabled=   0   'False
      Tab(1).Control(6)=   "GrdAlicuotasCpras"
      Tab(1).Control(6).Enabled=   0   'False
      Tab(1).Control(7)=   "Label18"
      Tab(1).Control(7).Enabled=   0   'False
      Tab(1).Control(8)=   "lblsubtotalIVACpras"
      Tab(1).Control(8).Enabled=   0   'False
      Tab(1).Control(9)=   "Label16"
      Tab(1).Control(9).Enabled=   0   'False
      Tab(1).Control(10)=   "Label15"
      Tab(1).Control(10).Enabled=   0   'False
      Tab(1).Control(11)=   "lblSubtotGravadocpras"
      Tab(1).Control(11).Enabled=   0   'False
      Tab(1).Control(12)=   "lbltotalcpras"
      Tab(1).Control(12).Enabled=   0   'False
      Tab(1).Control(13)=   "lblsubtotExentocpras"
      Tab(1).Control(13).Enabled=   0   'False
      Tab(1).Control(14)=   "Label11"
      Tab(1).Control(14).Enabled=   0   'False
      Tab(1).Control(15)=   "Label10"
      Tab(1).Control(15).Enabled=   0   'False
      Tab(1).Control(16)=   "lblsubtotalRetencionescpras"
      Tab(1).Control(16).Enabled=   0   'False
      Tab(1).ControlCount=   17
      Begin VB.Frame Frame4 
         Height          =   1215
         Left            =   -74880
         TabIndex        =   44
         Top             =   360
         Width           =   9975
         Begin VB.CommandButton BtnMostrarcompras 
            Caption         =   "&Mostrar"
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
            Left            =   8160
            TabIndex        =   47
            Top             =   360
            Width           =   1455
         End
         Begin VB.ComboBox CmbMes 
            Height          =   315
            Left            =   240
            Style           =   2  'Dropdown List
            TabIndex        =   46
            Top             =   600
            Width           =   855
         End
         Begin VB.ComboBox cmbyear 
            Height          =   315
            Left            =   1200
            Style           =   2  'Dropdown List
            TabIndex        =   45
            Top             =   600
            Width           =   1095
         End
         Begin VB.Label Label19 
            AutoSize        =   -1  'True
            Caption         =   " - Citi Compras  - "
            BeginProperty Font 
               Name            =   "Times New Roman"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Left            =   4200
            TabIndex        =   49
            Top             =   480
            Width           =   2160
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Mes de Imputacion"
            BeginProperty Font 
               Name            =   "Times New Roman"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Left            =   240
            TabIndex        =   48
            Top             =   240
            Width           =   2295
         End
      End
      Begin VB.CommandButton BtnIVACompras 
         Caption         =   "IVA Cpras"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   -64440
         TabIndex        =   33
         Top             =   6960
         Width           =   1575
      End
      Begin VB.CommandButton BtnIVAVtas 
         Caption         =   "IVA ventas"
         Height          =   375
         Left            =   10440
         TabIndex        =   32
         Top             =   6120
         Width           =   1695
      End
      Begin VB.CommandButton Command5 
         Caption         =   "Excel"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   -64440
         TabIndex        =   20
         Top             =   6360
         Width           =   1575
      End
      Begin VB.CommandButton btnexcel 
         Caption         =   "Excel"
         Height          =   375
         Left            =   10440
         TabIndex        =   19
         Top             =   5640
         Width           =   1695
      End
      Begin VB.CommandButton btngenerarCITICompras 
         Caption         =   "Generar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   -64440
         TabIndex        =   16
         Top             =   5760
         Width           =   1575
      End
      Begin VB.Frame Frame3 
         Height          =   720
         Left            =   -74880
         TabIndex        =   13
         Top             =   1440
         Width           =   9975
         Begin VB.OptionButton OpAlicuotasCompras 
            Caption         =   "Alicuotas"
            Height          =   255
            Left            =   2520
            TabIndex        =   15
            Top             =   240
            Width           =   1815
         End
         Begin VB.OptionButton OpCptesCompras 
            Caption         =   "Comprobantes"
            Height          =   255
            Left            =   240
            TabIndex        =   14
            Top             =   240
            Value           =   -1  'True
            Width           =   1935
         End
      End
      Begin VB.CommandButton btnimprimir 
         Caption         =   "Generar"
         Height          =   375
         Left            =   10440
         TabIndex        =   10
         Top             =   5160
         Width           =   1695
      End
      Begin VB.Frame Frame1 
         Height          =   1215
         Left            =   120
         TabIndex        =   4
         Top             =   360
         Width           =   9975
         Begin VB.CommandButton Command1 
            Caption         =   "&Mostrar"
            Height          =   615
            Left            =   8520
            TabIndex        =   7
            Top             =   360
            Width           =   1095
         End
         Begin VB.TextBox TextFechaHasta 
            Height          =   285
            Left            =   1560
            TabIndex        =   6
            Top             =   480
            Width           =   1275
         End
         Begin VB.TextBox TextFechaDesde 
            Height          =   285
            Left            =   120
            TabIndex        =   5
            Top             =   480
            Width           =   1275
         End
         Begin VB.Label Label2 
            Appearance      =   0  'Flat
            BackColor       =   &H00808080&
            BackStyle       =   0  'Transparent
            Caption         =   "Hasta"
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
            Left            =   1620
            TabIndex        =   9
            Top             =   240
            Width           =   1455
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "Desde"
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
            TabIndex        =   8
            Top             =   240
            Width           =   1455
         End
      End
      Begin VB.Frame Frame2 
         Height          =   720
         Left            =   120
         TabIndex        =   1
         Top             =   1440
         Width           =   9975
         Begin VB.OptionButton Optcomprobantes 
            Caption         =   "Comprobantes"
            Height          =   255
            Left            =   240
            TabIndex        =   3
            Top             =   240
            Value           =   -1  'True
            Width           =   1935
         End
         Begin VB.OptionButton Optalicuotas 
            Caption         =   "Alicuotas"
            Height          =   255
            Left            =   2520
            TabIndex        =   2
            Top             =   240
            Width           =   1815
         End
      End
      Begin MSFlexGridLib.MSFlexGrid gridDetalle 
         Height          =   2775
         Left            =   120
         TabIndex        =   11
         Top             =   2160
         Width           =   9975
         _ExtentX        =   17595
         _ExtentY        =   4895
         _Version        =   393216
      End
      Begin MSFlexGridLib.MSFlexGrid gridDetalle2 
         Height          =   2415
         Left            =   120
         TabIndex        =   12
         Top             =   4920
         Width           =   9975
         _ExtentX        =   17595
         _ExtentY        =   4260
         _Version        =   393216
      End
      Begin MSFlexGridLib.MSFlexGrid GrdCptesCopras 
         Height          =   2775
         Left            =   -74880
         TabIndex        =   17
         Top             =   2160
         Width           =   9975
         _ExtentX        =   17595
         _ExtentY        =   4895
         _Version        =   393216
      End
      Begin MSFlexGridLib.MSFlexGrid GrdAlicuotasCpras 
         Height          =   2655
         Left            =   -74880
         TabIndex        =   18
         Top             =   4920
         Width           =   9975
         _ExtentX        =   17595
         _ExtentY        =   4683
         _Version        =   393216
      End
      Begin VB.Label Label18 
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
         Left            =   -64800
         TabIndex        =   43
         Top             =   1440
         Width           =   1455
      End
      Begin VB.Label lblsubtotalIVACpras 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0.00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -64800
         TabIndex        =   42
         Top             =   1680
         Width           =   1935
      End
      Begin VB.Label Label16 
         Caption         =   "Neto Gravado"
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
         Left            =   -64800
         TabIndex        =   41
         Top             =   600
         Width           =   1695
      End
      Begin VB.Label Label15 
         Caption         =   "Total"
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
         Left            =   -64800
         TabIndex        =   40
         Top             =   4080
         Width           =   735
      End
      Begin VB.Label lblSubtotGravadocpras 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0.00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -64800
         TabIndex        =   39
         Top             =   960
         Width           =   1935
      End
      Begin VB.Label lbltotalcpras 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0.00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -64800
         TabIndex        =   38
         Top             =   4440
         Width           =   1935
      End
      Begin VB.Label lblsubtotExentocpras 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0.00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -64800
         TabIndex        =   37
         Top             =   2505
         Width           =   1935
      End
      Begin VB.Label Label11 
         Caption         =   "No Gravado \ Exento"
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
         Left            =   -64800
         TabIndex        =   36
         Top             =   2160
         Width           =   2295
      End
      Begin VB.Label Label10 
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
         Height          =   255
         Left            =   -64800
         TabIndex        =   35
         Top             =   3000
         Width           =   1575
      End
      Begin VB.Label lblsubtotalRetencionescpras 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0.00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -64800
         TabIndex        =   34
         Top             =   3345
         Width           =   1935
      End
      Begin VB.Label lblimpuestos 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0.00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   10200
         TabIndex        =   31
         Top             =   3345
         Width           =   1935
      End
      Begin VB.Label Label7 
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
         Height          =   255
         Left            =   10200
         TabIndex        =   30
         Top             =   3000
         Width           =   1575
      End
      Begin VB.Label Label9 
         Caption         =   "No Gravado"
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
         Left            =   10200
         TabIndex        =   29
         Top             =   2160
         Width           =   1815
      End
      Begin VB.Label lblNOGravado 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0.00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   10200
         TabIndex        =   28
         Top             =   2505
         Width           =   1935
      End
      Begin VB.Label lblTotalciti 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0.00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   10200
         TabIndex        =   27
         Top             =   4440
         Width           =   1935
      End
      Begin VB.Label lblSubTotal1 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0.00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   10200
         TabIndex        =   26
         Top             =   960
         Width           =   1935
      End
      Begin VB.Label Label5 
         Caption         =   "Total"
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
         Left            =   10200
         TabIndex        =   25
         Top             =   4080
         Width           =   735
      End
      Begin VB.Label Label6 
         Caption         =   "Neto Gravado"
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
         Left            =   10200
         TabIndex        =   24
         Top             =   600
         Width           =   735
      End
      Begin VB.Label lblIVA 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0.00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   10200
         TabIndex        =   23
         Top             =   1680
         Width           =   1935
      End
      Begin VB.Label Label8 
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
         Left            =   10200
         TabIndex        =   22
         Top             =   1440
         Width           =   735
      End
   End
   Begin MSComDlg.CommonDialog Controles 
      Left            =   -120
      Top             =   7200
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      CancelError     =   -1  'True
      FontName        =   "Arial"
   End
End
Attribute VB_Name = "frmPRESENTACIONCITIVENTAS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Dim conn As New ADODB.Connection

Const fmtNro = "######0.00"


Dim ProrrateoIVA1 As Double






Private Sub btnexcel_Click()

    'If Me.Optcomprobantes.Value Then
        'Call generartxtiibb(NombreArchivo)
    'ElseIf Me.Optalicuotas.Value Then
        'Call Generaalicuotasvtas(NombreArchivo)
    'End If



On Error GoTo cancelar
Dim NombreArchivo As String

'Controles.Filter = "Archivos de texto (*.txt)|*.txt|texto enriquecido_(*.rtf)|*.rtf|archivos de cllipper5(*.prg)|*.prg| todos los archivos(*.*)|*.* "

Controles.Filter = "Archivos de Excel (*.xls)|*.xls|*.* "
Controles.FilterIndex = 1
Controles.ShowSave
NombreArchivo = Controles.FileName

'If Controles.FilterIndex <> 2 Then
'    Texto.SaveFile NombreArchivo, rtfText
'Else
'If Right(NombreArchivo, 3) <> "rtf" Then
'    NombreArchivo = Left(NombreArchivo, Len(NombreArchivo) - 3) & "rtf"
'End If
'Texto.SaveFile NombreArchivo

'If Exportar_Excel(App.Path & "\libro1.xls", Grd) Then

If Me.Optcomprobantes.Value Then
    If Exportar_Excel(NombreArchivo, Me.gridDetalle) Then
        MsgBox " Datos exportados en " & NombreArchivo, vbInformation
    End If
ElseIf Me.Optalicuotas.Value Then
    If Exportar_Excel(NombreArchivo, Me.gridDetalle2) Then
        MsgBox " Datos exportados en " & NombreArchivo, vbInformation
    End If
End If

cancelar:
Exit Sub

    








End Sub

Private Sub btngenerarCITICompras_Click()




On Error GoTo cancelar
Dim NombreArchivo As String


Controles.Filter = "Archivos de texto (*.txt)|*.txt| "


Controles.FilterIndex = 1
Controles.ShowSave
NombreArchivo = Controles.FileName

If Me.OpCptesCompras.Value Then
    Call GenerarCptescompras(NombreArchivo)
ElseIf Me.OpAlicuotasCompras Then
    Call GeneraALIctasCps(NombreArchivo)
End If



cancelar:
Exit Sub





End Sub

Private Sub BtnImprimir_Click()



On Error GoTo cancelar
Dim NombreArchivo As String


Controles.Filter = "Archivos de texto (*.txt)|*.txt| "


Controles.FilterIndex = 1
Controles.ShowSave
NombreArchivo = Controles.FileName


'If Controles.FilterIndex <> 2 Then
'    Texto.SaveFile NombreArchivo, rtfText
'Else
'    If Right(NombreArchivo, 3) <> "rtf" Then
'        NombreArchivo = Left(NombreArchivo, Len(NombreArchivo) - 3) & "rtf"
'    End If
'    Texto.SaveFile NombreArchivo, rtfRTF
'End If

'If Me.OptVentas.Value = True Then
    
    If Me.Optcomprobantes.Value Then
        Call generartxtiibb(NombreArchivo)
    ElseIf Me.Optalicuotas.Value Then
        Call Generaalicuotasvtas(NombreArchivo)
    End If





cancelar:
Exit Sub




End Sub

Private Sub BtnIVACompras_Click()

frmivacompras.Show vbModal

End Sub

Private Sub BtnIVAVtas_Click()


frmlistivaventas.Show vbModal



End Sub

Private Sub BtnMostrarcompras_Click()

Call IniGrdCpbtesCOMPRAS
Call IniGrdAlicuotasCOMPRAS


'If IsDate(Me.TextFechaDesdecompras.Text) And IsDate(Me.TextFechaHastacompras.Text) Then
    Call CitiComprasss
'End If







End Sub

Private Sub BtnSalir_Click()

Unload Me

End Sub

Private Sub Command1_Click()

Call InitGrid
Call InitGrid22

'If IsDate(TextFechaDesde.Text) And IsDate(TextFechaHasta.Text) Then
'    Call aplicaremitos
'End If




If IsDate(TextFechaDesde.Text) And IsDate(TextFechaHasta.Text) Then
    
    ProrrateoIVA1 = 0
    
    Call FuncionCITIVentas
    
    'ProrrateoIVA1 = ProrrateoIVA(Me.lblTotalciti.Caption, Me.lblSubTotal1.Caption)
    
    'If ProrrateoIVA1 > 0.1 Then
    '    Call FuncionCITIVentas
    'End If
    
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



'------Citi Ventas
Call InitGrid
Call InitGrid22


'------Citi compras
Call IniGrdCpbtesCOMPRAS
Call IniGrdAlicuotasCOMPRAS



Call llenocombsss


'Call SetLocaleInfo(GetSystemDefaultLCID(), LOCALE_SDECIMAL, ",")



    Call PieDeFormulario(Me)
End Sub









Private Sub Form_Unload(Cancel As Integer)

    On Error Resume Next
    
    'Call SetLocaleInfo(GetSystemDefaultLCID(), LOCALE_SDECIMAL, ".")

    conn.Close


End Sub




Private Sub OptVentas_Click()

End Sub

Private Sub TextFechaDesde_KeyPress(KeyAscii As Integer)
    KeyAscii = fmtFecha(TextFechaDesde, KeyAscii)
End Sub


Private Sub TextFechaHasta_KeyPress(KeyAscii As Integer)
    KeyAscii = fmtFecha(TextFechaHasta, KeyAscii)
End Sub






Private Sub InitGrid()
    Dim nDesp As Long
    Dim s As Integer
    
    With Me.gridDetalle
        .Clear
        .Cols = 33
        .Rows = 1
        .Font.Size = 8
        
        
        .TextMatrix(0, 0) = ""
        .TextMatrix(0, 1) = "Fecha"  'Tipo de registro
        .TextMatrix(0, 2) = "Tipo"
        .TextMatrix(0, 3) = "Pvta"
        .TextMatrix(0, 4) = "Nro"
        .TextMatrix(0, 5) = "Nro hasta"
        .TextMatrix(0, 6) = "CDoc"
        .TextMatrix(0, 7) = "NroID"
        .TextMatrix(0, 8) = "Nombre"
        .TextMatrix(0, 9) = "Total"
        .TextMatrix(0, 10) = "No Grav"
        .TextMatrix(0, 11) = "No_Informa"
        .TextMatrix(0, 12) = "No_Informa"
        .TextMatrix(0, 13) = "No_Informa"
        .TextMatrix(0, 14) = "No_Informa"
        .TextMatrix(0, 15) = "No_Informa"
        .TextMatrix(0, 16) = "No_Informa" ' NI N15
        .TextMatrix(0, 17) = "Cod_Moneda"
        .TextMatrix(0, 18) = "T_cambio" '
        .TextMatrix(0, 19) = "Cant_AlicIVA"  '
        .TextMatrix(0, 20) = "Cod_OP" '
        .TextMatrix(0, 21) = "Otros Tributos"
        .TextMatrix(0, 22) = "FechaVtopago"
        
        .TextMatrix(0, 23) = ""
        .TextMatrix(0, 24) = ""
        .TextMatrix(0, 25) = ""
        .TextMatrix(0, 26) = ""
        .TextMatrix(0, 27) = ""
        .TextMatrix(0, 28) = ""
        .TextMatrix(0, 29) = ""
        .TextMatrix(0, 30) = ""
        .TextMatrix(0, 31) = ""
        .TextMatrix(0, 32) = ""
        
        
        
        
        
        .ColWidth(0) = 0
        .ColWidth(1) = 1000
        .ColWidth(2) = 1000
        .ColWidth(3) = 1000
        .ColWidth(4) = 1000
        .ColWidth(5) = 1000
        .ColWidth(6) = 1000
        .ColWidth(7) = 1000
        .ColWidth(8) = 1000
        .ColWidth(9) = 1000
        .ColWidth(10) = 1000
        .ColWidth(11) = 1000
        .ColWidth(12) = 1000
        .ColWidth(13) = 1000
        .ColWidth(14) = 1000
        .ColWidth(15) = 1000
        .ColWidth(16) = 1000
        .ColWidth(17) = 1000
        .ColWidth(18) = 1000
        .ColWidth(19) = 1000
        .ColWidth(20) = 1000
        .ColWidth(21) = 1000
        .ColWidth(22) = 1000
        
        .ColWidth(23) = 0
        .ColWidth(24) = 0
        .ColWidth(25) = 0
        .ColWidth(26) = 0
        .ColWidth(27) = 0
        .ColWidth(28) = 0
        .ColWidth(29) = 0
        .ColWidth(30) = 0
        .ColWidth(31) = 0
        .ColWidth(32) = 0
        
        
        
        For s = 0 To 32
            .Row = 0
            .Col = s
            .CellFontBold = True
            .CellBackColor = vbCyan
        Next s

        
    
    
    
    End With
End Sub


         
         
         
Private Function aplicaremitos()

Dim sql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim xneto As Double
Dim xpercep As Double
Dim XIVA105 As Double



Dim sumaxneto As Double
Dim sumaxpercep As Double
Dim sumaXIVA105 As Double
Dim sumatotal As Double




Dim fdesde As String
Dim fhasta As String



sumaxneto = 0
sumaxpercep = 0
sumaXIVA105 = 0
sumatotal = 0

Me.lblIVA.Caption = "0.00"
Me.lblSubTotal1.Caption = "0.00"
Me.lblTotalciti.Caption = "0.00"








'sql = " SELECT Format([Fecha],'yyyymmdd') AS F, Format([Tipo],'000') AS TipoF, Format([Nrosuc],'00000') AS SUC, Format([NroCompbte],'00000000000000000000') AS NroFact, Format([NroCompbte],'00000000000000000000') AS NroFact2, IIf([CCIVA]='0','96','80') AS CI, Ctacte.NroCuit AS Ncuit, Format([Nombre],30) AS Nomb, Format([TotalOP],'000000000000000') AS TotalOP2, Format([NGrav],'000000000000000') AS NGrav2, Format('0','000000000000000') AS NOINF11, Format('0','000000000000000') AS NOINF12, Format('0','000000000000000') AS NOINF13, Format('0','000000000000000') AS NOINF14, " & _
      " Format('0','000000000000000') AS NOINF15, Format('0','000000000000000') AS NOINF16, 'PES' AS CODMONEDA, '0001000000' AS Tipocambio, 1 AS CantAlicuotas, IIf([letra]='A',[Neto],[Neto]) AS NetoG, '1050' AS AIVA, IIf([letra]='A',[IVA21],[NetoG]*0.21) AS IVA021, Format('0','000000000000000') AS Exentas, Format('0','000000000000000') AS NOINF21, Space(3) AS NOINF23, Format('0','00000000') AS FPRet, Format('0','000000000000000') AS Ret, Ctacte.Letra,  " & _
      " Ctacte.fecha, Ctacte.Total, Ctacte.flato, Ctacte.Anulado, [total]*100 AS TotalOP, [NetoNoGrav]*100 AS NGrav, Ctacte.Autorizado, Ctacte.Doctipo, Ctacte.NroDoc, Left$([ctacte].[CondIva],1) AS CCIVA, Ctacte.NroCompbte, Ctacte.[IVA10,5]  " & _
      " From Ctacte " & _
      " WHERE (((Format([Tipo],'000'))=1 Or (Format([Tipo],'000'))=3) AND ((Ctacte.Fecha) Between #" & Format(TextFechaDesde.Text, "mm/dd/yyyy") & "#" & " and # " & Format(TextFechaHasta.Text, "mm/dd/yyyy") & "#) AND ((Ctacte.Total)>0) AND ((Ctacte.flato)=0) AND ((Ctacte.Anulado)=False) AND ((Ctacte.Autorizado)=True)) " & _
      " ORDER BY Ctacte.Letra, Ctacte.Fecha, Ctacte.NroCompbte "


'sql = " SELECT Format([Fecha],'yyyymmdd') AS F, Format([Tipo],'000') AS TipoF, Format([Nrosuc],'00000') AS SUC, Format([NroCompbte],'00000000000000000000') AS NroFact, Format([NroCompbte],'00000000000000000000') AS NroFact2, IIf([CCIVA]='0','96','80') AS CI, Ctacte.NroCuit AS Ncuit, Format([Nombre],30) AS Nomb, Format([TotalOP],'000000000000000') AS TotalOP2, Format([NGrav],'000000000000000') AS NGrav2, Format('0','000000000000000') AS NOINF11, Format('0','000000000000000') AS NOINF12, Format('0','000000000000000') AS NOINF13, Format('0','000000000000000') AS NOINF14, " & _
     " Format('0','000000000000000') AS NOINF15, Format('0','000000000000000') AS NOINF16, 'PES' AS CODMONEDA, '0001000000' AS Tipocambio, 1 AS CantAlicuotas, IIf([ctacte].[tipo]=3,IIf([letra]='A',([Neto]*-1),([Neto]*-1)),IIf([letra]='A',[Neto],[Neto])) AS NetoG, '1050' AS AIVA, IIf([letra]='A',[IVA21],[NetoG]*0.21) AS IVA021, Format('0','000000000000000') AS Exentas, Format('0','000000000000000') AS NOINF21, Space(3) AS NOINF23, " & _
     " Format('0','00000000') AS FPRet, Format('0','000000000000000') AS Ret, Ctacte.Letra, Ctacte.Fecha, Ctacte.Total, Ctacte.flato, Ctacte.Anulado, IIf([ctacte].[tipo]=3,(([total]*100)*-1),[total]*100) AS TotalOP, IIf([ctacte].[tipo]=3,(([NetoNoGrav]*100)*-1),[NetoNoGrav]*100) AS NGrav, Ctacte.Autorizado, Ctacte.Doctipo, Ctacte.NroDoc, Left$([ctacte].[CondIva],1) AS CCIVA, Ctacte.NroCompbte, IIf([ctacte].[tipo]=3,[ctacte].[IVA10,5]*-1,[ctacte].[IVA10,5]) AS IVA1050 " & _
     " From Ctacte " & _
     " WHERE (((Format([Tipo],'000'))=1 Or (Format([Tipo],'000'))=3) AND ((Ctacte.Fecha) Between #" & Format(TextFechaDesde.Text, "mm/dd/yyyy") & "#" & " and # " & Format(TextFechaHasta.Text, "mm/dd/yyyy") & "# ) AND ((Ctacte.Total)>0) AND ((Ctacte.flato)=0) AND ((Ctacte.Anulado)=False) AND ((Ctacte.Autorizado)=True)) " & _
     " ORDER BY Ctacte.Letra, Ctacte.Fecha, Ctacte.NroCompbte "









sql = " SELECT Format([Fecha],'yyyymmdd') AS F, Format([Tipo],'000') AS TipoF, Format([Nrosuc],'00000') AS SUC, Format([NroCompbte],'00000000000000000000') AS NroFact, Format([NroCompbte],'00000000000000000000') AS NroFact2, IIf([CCIVA]='0','96','80') AS CI, Ctacte.NroCuit AS Ncuit, Format([Nombre],30) AS Nomb, Format([TotalOP],'000000000000000') AS TotalOP2, " & _
     " Format([NGrav],'000000000000000') AS NGrav2, Format('0','000000000000000') AS NOINF11, Format('0','000000000000000') AS NOINF12, Format('0','000000000000000') AS NOINF13, Format('0','000000000000000') AS NOINF14, Format('0','000000000000000') AS NOINF15, Format('0','000000000000000') AS NOINF16, 'PES' AS CODMONEDA, '0001000000' AS Tipocambio, 1 AS CantAlicuotas, IIf([letra]='A',[Neto],[Neto]) AS NetoG, '1050' AS AIVA, IIf([letra]='A',[IVA21],[IVA21]) AS IVA021, Format('0','000000000000000') AS Exentas, Format('0','000000000000000') AS NOINF21, Space(3) AS NOINF23, Format('0','00000000') AS FPRet, Format('0','000000000000000') AS Ret, Ctacte.Letra, Ctacte.Fecha, " & _
     " Ctacte.Total, Ctacte.flato, Ctacte.Anulado, [total]*100 AS TotalOP, [NetoNoGrav]*100 AS NGrav, Ctacte.Autorizado, Ctacte.Doctipo, Ctacte.NroDoc, Left$([ctacte].[CondIva],1) AS CCIVA, Ctacte.NroCompbte, Ctacte.[IVA10,5] AS IVA1050, Format([ctacte].[FVtodepago],'yyyymmdd') AS Fvto " & _
     " From Ctacte " & _
     " WHERE (((Format([Tipo],'000'))=1 Or (Format([Tipo],'000'))=3  Or (Format([Tipo],'000'))=2 ) AND ((Ctacte.Fecha) Between  #" & Format(TextFechaDesde.Text, "mm/dd/yyyy") & "#" & " and # " & Format(TextFechaHasta.Text, "mm/dd/yyyy") & "#) AND ((Ctacte.Total)>0) AND ((Ctacte.flato)=0) AND ((Ctacte.Anulado)=False) AND ((Ctacte.Autorizado)=True)) " & _
     " ORDER BY Ctacte.Letra, Ctacte.Fecha, Ctacte.NroCompbte"




rs.Open sql, conn, adLockOptimistic


        
        '.TextMatrix(0, 1) = "Fecha"  'Tipo de registro
        '.TextMatrix(0, 2) = "Tipo"
        '.TextMatrix(0, 3) = "Pvta"
        '.TextMatrix(0, 4) = "Nro"
        '.TextMatrix(0, 5) = "Nro hasta"
        '.TextMatrix(0, 6) = "CDoc"
        '.TextMatrix(0, 7) = "NroID"
        '.TextMatrix(0, 8) = "Nombre"
        '.TextMatrix(0, 9) = "Total"
        '.TextMatrix(0, 10) = "No Grav"
        
        '.TextMatrix(0, 11) = "No_Informa"
        '.TextMatrix(0, 12) = "No_Informa"
        '.TextMatrix(0, 13) = "No_Informa"
        '.TextMatrix(0, 14) = "No_Informa"
        '.TextMatrix(0, 15) = "No_Informa"
        '.TextMatrix(0, 16) = "No_Informa" ' NI N15
        
        '.TextMatrix(0, 17) = "Cod_Moneda"
        '.TextMatrix(0, 18) = "T_cambio" '
        '.TextMatrix(0, 19) = "Cant_AlicIVA"  '
        '.TextMatrix(0, 20) = "Cod_OP" '
        '.TextMatrix(0, 21) = "Otros Tributos"
        '.TextMatrix(0, 22) = "FechaVtopago"

If (rs.EOF And rs.BOF) = False Then
    rs.MoveFirst
    Do While Not rs.EOF
        With gridDetalle
            .AddItem ""
            
            
            
            
            .TextMatrix(.Rows - 1, 1) = rs.Fields!f
            
            If rs.Fields!TipoF = "001" Then
            
                If rs.Fields!letra = "A" Then
                    .TextMatrix(.Rows - 1, 2) = Format(4, "000")
                ElseIf rs.Fields!letra = "B" Then
                    .TextMatrix(.Rows - 1, 2) = Format(9, "000")
                End If
            
            
            ElseIf rs.Fields!TipoF = "003" Then
                If rs.Fields!letra = "A" Then
                    .TextMatrix(.Rows - 1, 2) = Format(3, "000")
                ElseIf rs.Fields!letra = "B" Then
                    .TextMatrix(.Rows - 1, 2) = Format(8, "000")
                End If
            
            ElseIf rs.Fields!TipoF = "002" Then
                If rs.Fields!letra = "A" Then
                    .TextMatrix(.Rows - 1, 2) = Format(2, "000")
                ElseIf rs.Fields!letra = "B" Then
                    .TextMatrix(.Rows - 1, 2) = Format(7, "000")
                End If

            
            End If
            
            
            .TextMatrix(.Rows - 1, 3) = rs.Fields!suc
            .TextMatrix(.Rows - 1, 4) = Trim$(rs!Nrofact)
            .TextMatrix(.Rows - 1, 5) = Trim$(rs!NroFact2)
            
            
            Dim aaass As String
            
            
             aaass = Format(Replace(rs.Fields!Ncuit, "-", ""), "00000000000000000000")
            
            
            
            
            If rs.Fields!letra = "B" And aaass = "00000000000000000000" And rs.Fields!total < 1000 Then
                .TextMatrix(.Rows - 1, 6) = "99"
            ElseIf rs.Fields!letra = "B" And aaass = "00000000000000000000" And rs.Fields!total >= 1000 Then
                .TextMatrix(.Rows - 1, 6) = "96"
                 aaass = Format(Replace(rs.Fields!nrodoc, "-", ""), "00000000000000000000")
            Else
                .TextMatrix(.Rows - 1, 6) = "80"
            End If
            
            
            .TextMatrix(.Rows - 1, 7) = aaass
            .TextMatrix(.Rows - 1, 8) = rs!nomb
            
            
            
            
            .TextMatrix(.Rows - 1, 9) = Trim$(rs!TotalOP2)
            .TextMatrix(.Rows - 1, 10) = Trim$(rs!NGrav2)
            
            
            
            
            
            .TextMatrix(.Rows - 1, 11) = Trim$(rs!NOINF11)
            .TextMatrix(.Rows - 1, 12) = Trim$(rs!NOINF11)
            .TextMatrix(.Rows - 1, 13) = Trim$(rs!NOINF11)
            .TextMatrix(.Rows - 1, 14) = Trim$(rs!NOINF11)
            .TextMatrix(.Rows - 1, 15) = Trim$(rs!NOINF11)
            .TextMatrix(.Rows - 1, 16) = Trim$(rs!NOINF11)
            
            .TextMatrix(.Rows - 1, 17) = "PES"
            .TextMatrix(.Rows - 1, 18) = "0001000000"
            .TextMatrix(.Rows - 1, 19) = "1"
            
            .TextMatrix(.Rows - 1, 20) = "0"
            
            .TextMatrix(.Rows - 1, 21) = Trim$(rs!NOINF11)
            .TextMatrix(.Rows - 1, 22) = rs.Fields!Fvto
        
        End With
        
        
        '.TextMatrix(0, 1) = "Tipo"  'Tipo de registro
        '.TextMatrix(0, 2) = "Pvta"
        '.TextMatrix(0, 3) = "Nro"
        '.TextMatrix(0, 4) = "Neto"
        '.TextMatrix(0, 5) = "IVA"
        '.TextMatrix(0, 6) = "Impto Liq"

        
        With gridDetalle2
            .AddItem ""
            
            If rs.Fields!TipoF = "001" Then
                If rs.Fields!letra = "A" Then
                    .TextMatrix(.Rows - 1, 1) = Format(4, "000")
                ElseIf rs.Fields!letra = "B" Then
                    .TextMatrix(.Rows - 1, 1) = Format(9, "000")
                End If
            
            ElseIf rs.Fields!TipoF = "003" Then
                If rs.Fields!letra = "A" Then
                    .TextMatrix(.Rows - 1, 1) = Format(3, "000")
                ElseIf rs.Fields!letra = "B" Then
                    .TextMatrix(.Rows - 1, 1) = Format(8, "000")
                End If
            
            ElseIf rs.Fields!TipoF = "002" Then
                If rs.Fields!letra = "A" Then
                    .TextMatrix(.Rows - 1, 1) = Format(2, "000")
                ElseIf rs.Fields!letra = "B" Then
                    .TextMatrix(.Rows - 1, 1) = Format(7, "000")
                End If

            End If

            .TextMatrix(.Rows - 1, 2) = rs.Fields!suc
            .TextMatrix(.Rows - 1, 3) = Trim$(rs!Nrofact)
            
            
            xneto = rs.Fields!total / 1.105
            XIVA105 = xneto * 0.105
            
            xneto = Format(xneto, fmtIMPORTE2)
            XIVA105 = Format(XIVA105, fmtIMPORTE2)

            
            If rs.Fields!TipoF = "003" Then
                sumaxneto = sumaxneto - xneto
                sumaXIVA105 = sumaXIVA105 - XIVA105
                sumatotal = sumatotal - rs.Fields!total
            Else
                sumaxneto = sumaxneto + xneto
                sumaXIVA105 = sumaXIVA105 + XIVA105
                sumatotal = sumatotal + rs.Fields!total
            End If
            
            
            Me.lblIVA.Caption = Format(sumaXIVA105, fmtIMPORTE2)
            Me.lblSubTotal1.Caption = Format(sumaxneto, fmtIMPORTE2)
            Me.lblTotalciti.Caption = Format(sumatotal, fmtIMPORTE2)
            
            
            
            xneto = xneto * 100
            XIVA105 = XIVA105 * 100
            
            .TextMatrix(.Rows - 1, 4) = Format(xneto, "000000000000000")
            .TextMatrix(.Rows - 1, 5) = Format(4, "0000")
            .TextMatrix(.Rows - 1, 6) = Format(XIVA105, "000000000000000")
                
        End With
        
        rs.MoveNext
    Loop
End If

rs.Close


End Function
         
         
Private Function generartxtiibb(nombruta As String)

Dim BL As String
Dim nDesp As Integer
BL$ = "                                                                                                                                                                                                         "
    
Dim vx As Integer
    
Open nombruta For Output As #1



        '.TextMatrix(0, 1) = "Fecha"  'Tipo de registro
        '.TextMatrix(0, 2) = "Tipo"
        '.TextMatrix(0, 3) = "Pvta"
        '.TextMatrix(0, 4) = "Nro"
        '.TextMatrix(0, 5) = "Nro hasta"
        '.TextMatrix(0, 6) = "CDoc"
        '.TextMatrix(0, 7) = "NroID"
        '.TextMatrix(0, 8) = "Nombre"
        '.TextMatrix(0, 9) = "Total"
        '.TextMatrix(0, 10) = "No Grav"
        
        '.TextMatrix(0, 11) = "No_Informa"
        '.TextMatrix(0, 12) = "No_Informa"
        '.TextMatrix(0, 13) = "No_Informa"
        '.TextMatrix(0, 14) = "No_Informa"
        '.TextMatrix(0, 15) = "No_Informa"
        '.TextMatrix(0, 16) = "No_Informa" ' NI N15
        
        '.TextMatrix(0, 17) = "Cod_Moneda"
        '.TextMatrix(0, 18) = "T_cambio" '
        '.TextMatrix(0, 19) = "Cant_AlicIVA"  '
        '.TextMatrix(0, 20) = "Cod_OP" '
        '.TextMatrix(0, 21) = "Otros Tributos"
        '.TextMatrix(0, 22) = "FechaVtopago"







For nDesp = 1 To gridDetalle.Rows - 1
    
        Print #1, Spc(0); gridDetalle.TextMatrix(nDesp, 1) & gridDetalle.TextMatrix(nDesp, 2) & _
        gridDetalle.TextMatrix(nDesp, 3) & gridDetalle.TextMatrix(nDesp, 4) & gridDetalle.TextMatrix(nDesp, 5) & _
        gridDetalle.TextMatrix(nDesp, 6) & gridDetalle.TextMatrix(nDesp, 7) & Left$(gridDetalle.TextMatrix(nDesp, 8) & "" + BL$, 30) & _
        gridDetalle.TextMatrix(nDesp, 9) & gridDetalle.TextMatrix(nDesp, 10) & gridDetalle.TextMatrix(nDesp, 11) & _
        gridDetalle.TextMatrix(nDesp, 12) & gridDetalle.TextMatrix(nDesp, 13) & gridDetalle.TextMatrix(nDesp, 14) & _
        gridDetalle.TextMatrix(nDesp, 15) & gridDetalle.TextMatrix(nDesp, 16) & gridDetalle.TextMatrix(nDesp, 17) & _
        gridDetalle.TextMatrix(nDesp, 18) & gridDetalle.TextMatrix(nDesp, 19) & gridDetalle.TextMatrix(nDesp, 20) & _
        gridDetalle.TextMatrix(nDesp, 21) & gridDetalle.TextMatrix(nDesp, 22)
        
Next nDesp
    

Close #1
    

End Function












Private Sub InitGrid22()
    Dim nDesp As Long
    Dim s As Integer
    
    With gridDetalle2
        .Clear
        .Cols = 10
        .Rows = 1
        .Font.Size = 8
        
        
        .TextMatrix(0, 0) = ""
        .TextMatrix(0, 1) = "Tipo"  'Tipo de registro
        .TextMatrix(0, 2) = "Pvta"
        .TextMatrix(0, 3) = "Nro"
        .TextMatrix(0, 4) = "Neto"
        .TextMatrix(0, 5) = "IVA"
        .TextMatrix(0, 6) = "Impto Liq"
        .TextMatrix(0, 7) = ""
        .TextMatrix(0, 8) = ""
        .TextMatrix(0, 9) = ""
        
        
        
        
        
        
        .ColWidth(0) = 0
        .ColWidth(1) = 1000
        .ColWidth(2) = 1000
        .ColWidth(3) = 1000
        .ColWidth(4) = 1000
        .ColWidth(5) = 1000
        .ColWidth(6) = 1000
        .ColWidth(7) = 0
        .ColWidth(8) = 0
        .ColWidth(9) = 0
        
        
        
        For s = 0 To 9
            .Row = 0
            .Col = s
            .CellFontBold = True
            .CellBackColor = vbCyan
        Next s

        
    
    
    
    End With
End Sub











Private Function Generaalicuotasvtas(nombruta As String)

Dim BL As String
Dim nDesp As Integer
BL$ = "                                                                                                                                                                                                         "
Dim vx As Integer
Open nombruta For Output As #1

'.TextMatrix(0, 0) = ""
'.TextMatrix(0, 1) = "Tipo"  'Tipo de registro
'.TextMatrix(0, 2) = "Pvta"
'.TextMatrix(0, 3) = "Nro"
'.TextMatrix(0, 4) = "Neto"
'.TextMatrix(0, 5) = "IVA"
'.TextMatrix(0, 6) = "Impto Liq"


With Me.gridDetalle2
    
    For nDesp = 1 To .Rows - 1
        Print #1, Spc(0); .TextMatrix(nDesp, 1) & .TextMatrix(nDesp, 2) & _
        .TextMatrix(nDesp, 3) & .TextMatrix(nDesp, 4) & .TextMatrix(nDesp, 5) & _
        .TextMatrix(nDesp, 6)
    Next nDesp

End With


Close #1
    

End Function




























Private Function Exportar_Excel(sOutputPath As String, FlexGrid As Object) As Boolean
      
        On Error GoTo Error_Handler
      
        Dim o_Excel     As Object
        Dim o_Libro     As Object
        Dim o_Hoja      As Object
        Dim Fila        As Long
        Dim Columna     As Long
          
        ' -- Crea el objeto Excel, el objeto workBook y el objeto sheet
        Set o_Excel = CreateObject("Excel.Application")
        Set o_Libro = o_Excel.Workbooks.Add
        Set o_Hoja = o_Libro.Worksheets.Add
          
          
        
        
        
        'para formatear a fecha:
        'objXL.Columns(x).Select
        'objXL.Selection.NumberFormat = "dd/MM/yyyy"

        'x es el numero de columna que quereis formatear y objXL el objeto Excel que habeis creado.
        
        
        
          
          
        ' -- Bucle para Exportar los datos
        With FlexGrid
            For Fila = 0 To .Rows - 1
                For Columna = 0 To .Cols - 1
                    
                    'o_Hoja.
                    
                    'If Columna = 1 And Fila >= 1 Then
                    '    o_Hoja.Cells(Fila + 1, Columna + 1).Value = .TextMatrix(Fila, Columna) & "."
                        
                        'o_Excel.Columns(Columna).Select
                        'o_Excel.Selection.NumberFormat = "DD/MM/AAAA"

                    
                    
                    'Else
                    '    o_Hoja.Cells(Fila + 1, Columna + 1).Value = .TextMatrix(Fila, Columna)
                    'End If
                    'MsgBox o_Hoja.Cells(Fila + 1, Columna + 1).Value
                    
                    
                    
                    o_Excel.Columns(Columna + 1).Select
                    o_Excel.Selection.NumberFormat = "@"
                    o_Hoja.Cells(Fila + 1, Columna + 1).Value = .TextMatrix(Fila, Columna)
                
                    
                    
                Next Columna
            Next
        End With
        o_Libro.Close True, sOutputPath
        ' -- Cerrar Excel
        o_Excel.Quit
        ' -- Terminar instancias
        Call ReleaseObjects(o_Excel, o_Libro, o_Hoja)
        Exportar_Excel = True
    Exit Function
      
    ' -- Controlador de Errores
Error_Handler:
        ' -- Cierra la hoja y el la aplicación Excel
        If Not o_Libro Is Nothing Then: o_Libro.Close False
        If Not o_Excel Is Nothing Then: o_Excel.Quit
        Call ReleaseObjects(o_Excel, o_Libro, o_Hoja)
        If Err.Number <> 1004 Then MsgBox Err.Description, vbCritical
    End Function











  
    ' -------------------------------------------------------------------
    ' \\ -- Eliminar objetos para liberar recursos
    ' -------------------------------------------------------------------
    Private Sub ReleaseObjects(o_Excel As Object, o_Libro As Object, o_Hoja As Object)
        If Not o_Excel Is Nothing Then Set o_Excel = Nothing
        If Not o_Libro Is Nothing Then Set o_Libro = Nothing
        If Not o_Hoja Is Nothing Then Set o_Hoja = Nothing
    End Sub
    
    
    
    
    
    
    
    
    
    
    
    
    
    
    
    
Private Sub IniGrdCpbtesCOMPRAS()

Dim nDesp As Long
Dim s As Integer
    
    With Me.GrdCptesCopras
        .Clear
        .Cols = 33
        .Rows = 1
        .Font.Size = 8
        
        
        .TextMatrix(0, 0) = ""
        .TextMatrix(0, 1) = "Fecha"  'Tipo de registro
        .TextMatrix(0, 2) = "Tipo"
        .TextMatrix(0, 3) = "Pvta"
        .TextMatrix(0, 4) = "Nro"
        .TextMatrix(0, 5) = "NroDespacho"
        .TextMatrix(0, 6) = "CDocVendedor"
        .TextMatrix(0, 7) = "NroID"
        .TextMatrix(0, 8) = "Nombre_Vendedor"
        .TextMatrix(0, 9) = "Total"
        .TextMatrix(0, 10) = "No Grav"
        .TextMatrix(0, 11) = "Exentas"
        .TextMatrix(0, 12) = "PercepIVA"
        .TextMatrix(0, 13) = "PercepNac"
        .TextMatrix(0, 14) = "PercepIIBB"
        .TextMatrix(0, 15) = "PercepMuni"
        .TextMatrix(0, 16) = "Impuestos_Internos" ' NI N15
        .TextMatrix(0, 17) = "Cod_Moneda"
        .TextMatrix(0, 18) = "T_cambio" '
        .TextMatrix(0, 19) = "Cant_AlicIVA"  '
        .TextMatrix(0, 20) = "Cod_OP" '
        .TextMatrix(0, 21) = "CredtoFiscalComputable"
        .TextMatrix(0, 22) = "OtrosTributos"
        .TextMatrix(0, 23) = "CUITEmisor"
        .TextMatrix(0, 24) = "Denominacion_del_Emisor/Corredor"
        .TextMatrix(0, 25) = "IVAComision"
        .TextMatrix(0, 26) = ""
        .TextMatrix(0, 27) = ""
        .TextMatrix(0, 28) = ""
        .TextMatrix(0, 29) = ""
        .TextMatrix(0, 30) = ""
        .TextMatrix(0, 31) = ""
        .TextMatrix(0, 32) = ""
        
        
        
        
        
        .ColWidth(0) = 0
        .ColWidth(1) = 1000
        .ColWidth(2) = 1000
        .ColWidth(3) = 1000
        .ColWidth(4) = 1000
        .ColWidth(5) = 1000
        .ColWidth(6) = 1000
        .ColWidth(7) = 1000
        .ColWidth(8) = 1000
        .ColWidth(9) = 1000
        .ColWidth(10) = 1000
        .ColWidth(11) = 1000
        .ColWidth(12) = 1000
        .ColWidth(13) = 1000
        .ColWidth(14) = 1000
        .ColWidth(15) = 1000
        .ColWidth(16) = 1000
        .ColWidth(17) = 1000
        .ColWidth(18) = 1000
        .ColWidth(19) = 1000
        .ColWidth(20) = 1000
        .ColWidth(21) = 1000
        .ColWidth(22) = 1000
        
        .ColWidth(23) = 1000
        .ColWidth(24) = 1000
        .ColWidth(25) = 1000
        .ColWidth(26) = 0
        .ColWidth(27) = 0
        .ColWidth(28) = 0
        .ColWidth(29) = 0
        .ColWidth(30) = 0
        .ColWidth(31) = 0
        .ColWidth(32) = 0
        
        
        
        For s = 0 To 32
            .Row = 0
            .Col = s
            .CellFontBold = True
            .CellBackColor = vbCyan
        Next s

        
    
    
    
    End With
End Sub


    
    






Private Sub IniGrdAlicuotasCOMPRAS()

Dim nDesp As Long
Dim s As Integer
    
    With Me.GrdAlicuotasCpras
        .Clear
        .Cols = 11
        .Rows = 1
        .Font.Size = 8
        
        
        .TextMatrix(0, 0) = ""
        .TextMatrix(0, 1) = "Tipo"
        .TextMatrix(0, 2) = "Pvta"
        .TextMatrix(0, 3) = "Nro"
        .TextMatrix(0, 4) = "Codigo DOC del Vendedor"
        .TextMatrix(0, 5) = "NroIDdelVendedor"
        .TextMatrix(0, 6) = "Neto Gravado"
        .TextMatrix(0, 7) = "Alicuota IVA"
        .TextMatrix(0, 8) = "Impuesto Liquidado"
        .TextMatrix(0, 9) = ""
        .TextMatrix(0, 10) = ""
        
        .ColWidth(0) = 0
        .ColWidth(1) = 1000
        .ColWidth(2) = 1000
        .ColWidth(3) = 1000
        .ColWidth(4) = 1000
        .ColWidth(5) = 1000
        .ColWidth(6) = 1000
        .ColWidth(7) = 1000
        .ColWidth(8) = 1000
        .ColWidth(9) = 0
        .ColWidth(10) = 0

        
        
        For s = 0 To 10
            .Row = 0
            .Col = s
            .CellFontBold = True
            .CellBackColor = vbCyan
        Next s

        
    
    
    
    End With
End Sub


    

















Private Function CitiComprasss()











Dim sql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset


Dim i As Integer

Dim xnumero As Long


Dim xTotIVA As Double


Dim xneto As Double
Dim xpercep As Double
Dim XIVA105 As Double



Dim sumaxneto As Double
Dim sumaxpercep As Double
Dim sumaXIVA105 As Double
Dim sumatotal As Double

Dim sumaretencion As Double

Dim sumaNOGravExento As Double


Dim fdesde As String
Dim fhasta As String


Dim tipocpte As String



sumaxneto = 0
sumaxpercep = 0
sumaXIVA105 = 0
sumatotal = 0

sumaretencion = 0

sumaNOGravExento = 0


Me.lblSubtotGravadocpras.Caption = "0.00"
Me.lblsubtotalIVACpras.Caption = "0.00"
Me.lblsubtotExentocpras.Caption = "0.00"
Me.lblsubtotalRetencionescpras.Caption = "0.00"
Me.lbltotalcpras.Caption = "0.00"












'sql = " SELECT Format([Fecha],'yyyymmdd') AS F, Format([Tipo],'000') AS TipoF, Format([Nrosuc],'00000') AS SUC, Format([NroCompbte],'00000000000000000000') AS NroFact, Format([NroCompbte],'00000000000000000000') AS NroFact2, IIf([CCIVA]='0','96','80') AS CI, Ctacte.NroCuit AS Ncuit, Format([Nombre],30) AS Nomb, Format([TotalOP],'000000000000000') AS TotalOP2, " & _
     " Format([NGrav],'000000000000000') AS NGrav2, Format('0','000000000000000') AS NOINF11, Format('0','000000000000000') AS NOINF12, Format('0','000000000000000') AS NOINF13, Format('0','000000000000000') AS NOINF14, Format('0','000000000000000') AS NOINF15, Format('0','000000000000000') AS NOINF16, 'PES' AS CODMONEDA, '0001000000' AS Tipocambio, 1 AS CantAlicuotas, IIf([letra]='A',[Neto],[Neto]) AS NetoG, '1050' AS AIVA, IIf([letra]='A',[IVA21],[IVA21]) AS IVA021, Format('0','000000000000000') AS Exentas, Format('0','000000000000000') AS NOINF21, Space(3) AS NOINF23, Format('0','00000000') AS FPRet, Format('0','000000000000000') AS Ret, Ctacte.Letra, Ctacte.Fecha, " & _
     " Ctacte.Total, Ctacte.flato, Ctacte.Anulado, [total]*100 AS TotalOP, [NetoNoGrav]*100 AS NGrav, Ctacte.Autorizado, Ctacte.Doctipo, Ctacte.NroDoc, Left$([ctacte].[CondIva],1) AS CCIVA, Ctacte.NroCompbte, Ctacte.[IVA10,5] AS IVA1050, Format([ctacte].[FVtodepago],'yyyymmdd') AS Fvto " & _
     " From Ctacte " & _
     " WHERE (((Format([Tipo],'000'))=1 Or (Format([Tipo],'000'))=3  Or (Format([Tipo],'000'))=2 ) AND ((Ctacte.Fecha) Between  #" & Format(TextFechaDesde.Text, "mm/dd/yyyy") & "#" & " and # " & Format(TextFechaHasta.Text, "mm/dd/yyyy") & "#) AND ((Ctacte.Total)>0) AND ((Ctacte.flato)=0) AND ((Ctacte.Anulado)=False) AND ((Ctacte.Autorizado)=True)) " & _
     " ORDER BY Ctacte.Letra, Ctacte.Fecha, Ctacte.NroCompbte"







'sql = " SELECT altas_de_datos.ID, altas_de_datos.FECHA, altas_de_datos.TIPO, altas_de_datos.GOC, altas_de_datos.COMPBTE, altas_de_datos.LETRA, altas_de_datos.NROSUC, altas_de_datos.NUMERO, altas_de_datos.Idprov, Proveedores.IVA, altas_de_datos.CUIT, altas_de_datos.RAZONSOCIAL, altas_de_datos.TOTAL, altas_de_datos.NOGRAVADO, altas_de_datos.EXENTO, altas_de_datos.RETENIVA, altas_de_datos.RETENIBR, altas_de_datos.RETGANAN, altas_de_datos.NETO, altas_de_datos.NETO2, altas_de_datos.NETO3, " & _
      " altas_de_datos.NETO4 , altas_de_datos.[IVA 21], altas_de_datos.[IVA 105], altas_de_datos.Iva27, altas_de_datos.Iva25, altas_de_datos.FLATO " & _
      " FROM altas_de_datos INNER JOIN Proveedores ON altas_de_datos.Idprov = Proveedores.Id " & _
      " WHERE ((( altas_de_datos.FECHA) Between #" & Format(TextFechaDesdecompras.Text, "mm/dd/yyyy") & "#" & " and # " & Format(TextFechaHastacompras.Text, "mm/dd/yyyy") & "#  ) AND ((altas_de_datos.TIPO)<>7) AND ((altas_de_datos.FLATO)=0))"












'sql = " SELECT altas_de_datos.ID, altas_de_datos.FECHA, altas_de_datos.TIPO, altas_de_datos.GOC, altas_de_datos.COMPBTE, altas_de_datos.LETRA, altas_de_datos.NROSUC, altas_de_datos.NUMERO, altas_de_datos.Idprov, Proveedores.IVA, altas_de_datos.CUIT, altas_de_datos.RAZONSOCIAL, altas_de_datos.TOTAL, altas_de_datos.NOGRAVADO, altas_de_datos.EXENTO, altas_de_datos.RETENIVA, altas_de_datos.RETENIBR, altas_de_datos.RETGANAN, altas_de_datos.NETO, altas_de_datos.NETO2, altas_de_datos.NETO3, altas_de_datos.[IVA 21], altas_de_datos.[IVA 105], altas_de_datos.Iva27, altas_de_datos.FLATO " & _
      " FROM altas_de_datos INNER JOIN Proveedores ON altas_de_datos.Idprov = Proveedores.Id " & _
      " WHERE (((altas_de_datos.FECHA) Between #" & Format(TextFechaDesdecompras.Text, "mm/dd/yyyy") & "#" & " and # " & Format(TextFechaHastacompras.Text, "mm/dd/yyyy") & "# ) AND ((altas_de_datos.TIPO)<>7) AND ((altas_de_datos.FLATO)=0)) "







Dim sss As String



sss = Me.CmbMes.Text & "/" & Me.cmbyear.Text





sql = " SELECT altas_de_datos.ID, altas_de_datos.FECHA, altas_de_datos.TIPO, altas_de_datos.GOC, altas_de_datos.COMPBTE, altas_de_datos.LETRA, altas_de_datos.NROSUC, altas_de_datos.NUMERO, altas_de_datos.Idprov, Proveedores.IVA, altas_de_datos.CUIT, altas_de_datos.RAZONSOCIAL, altas_de_datos.TOTAL, altas_de_datos.NOGRAVADO, altas_de_datos.EXENTO, altas_de_datos.RETENIVA, altas_de_datos.RETENIBR, altas_de_datos.RETGANAN, altas_de_datos.NETO, altas_de_datos.NETO2, altas_de_datos.NETO3, altas_de_datos.[IVA 21], altas_de_datos.[IVA 105], altas_de_datos.Iva27, altas_de_datos.FLATO, altas_de_datos.FECHA, altas_de_datos.Imputacion " & _
     " FROM altas_de_datos INNER JOIN Proveedores ON altas_de_datos.Idprov = Proveedores.Id " & _
     " WHERE (((altas_de_datos.TIPO)<>7) AND ((altas_de_datos.FLATO)=0) AND ((altas_de_datos.Imputacion)= '" & sss & "'))"













rs.Open sql, conn, adLockOptimistic





        
        '.TextMatrix(0, 1) = "Fecha"  'Tipo de registro
        '.TextMatrix(0, 2) = "Tipo"
        '.TextMatrix(0, 3) = "Pvta"
        '.TextMatrix(0, 4) = "Nro"
        '.TextMatrix(0, 5) = "NroDespacho"
        '.TextMatrix(0, 6) = "CDocVendedor"
        '.TextMatrix(0, 7) = "NroID"
        '.TextMatrix(0, 8) = "Nombre_Vendedor"
        '.TextMatrix(0, 9) = "Total"
        '.TextMatrix(0, 10) = "No Grav"
        '.TextMatrix(0, 11) = "Exentas"
        '.TextMatrix(0, 12) = "PercepIVA"
        '.TextMatrix(0, 13) = "PercepNac"
        '.TextMatrix(0, 14) = "PercepIIBB"
        '.TextMatrix(0, 15) = "PercepMuni"
        '.TextMatrix(0, 16) = "Impuestos_Internos" ' NI N15
        '.TextMatrix(0, 17) = "Cod_Moneda"
        '.TextMatrix(0, 18) = "T_cambio" '
        '.TextMatrix(0, 19) = "Cant_AlicIVA"  '
        '.TextMatrix(0, 20) = "Cod_OP" '
        '.TextMatrix(0, 21) = "CredtoFiscalComputable"
        '.TextMatrix(0, 22) = "OtrosTributos"
        '.TextMatrix(0, 23) = "CUITEmisor"
        '.TextMatrix(0, 24) = "Denominacion_del_Emisor/Corredor"
        '.TextMatrix(0, 25) = "IVAComision"


If (rs.EOF And rs.BOF) = False Then
    rs.MoveFirst
    Do While Not rs.EOF
        With Me.GrdCptesCopras
            .AddItem ""
            .TextMatrix(.Rows - 1, 1) = Format(rs.Fields!Fecha, "yyyymmdd")
            
            
            tipocpte = ""
            
            Select Case rs.Fields!Compbte
                Case "Factura"
                    If rs.Fields!letra = "A" Then
                        .TextMatrix(.Rows - 1, 2) = Format(1, "000")
                    ElseIf rs.Fields!letra = "B" Then
                        .TextMatrix(.Rows - 1, 2) = Format(6, "000")
                    End If
                    tipocpte = ""
                    
                Case "N.Débito"
                    If rs.Fields!letra = "A" Then
                        .TextMatrix(.Rows - 1, 2) = Format(2, "000")
                    ElseIf rs.Fields!letra = "B" Then
                        .TextMatrix(.Rows - 1, 2) = Format(7, "000")
                    End If
                    tipocpte = ""
                    
                Case "N.Crédito"
                    If rs.Fields!letra = "A" Then
                        .TextMatrix(.Rows - 1, 2) = Format(3, "000")
                    ElseIf rs.Fields!letra = "B" Then
                        .TextMatrix(.Rows - 1, 2) = Format(8, "000")
                    End If
                    tipocpte = "NC"
                    
                Case "Ticket"
                    If rs.Fields!letra = "A" Then
                        .TextMatrix(.Rows - 1, 2) = Format(81, "000")
                    ElseIf rs.Fields!letra = "B" Then
                        .TextMatrix(.Rows - 1, 2) = Format(82, "000")
                    ElseIf IsNull(rs.Fields!letra) Or rs.Fields!letra <> "A" Then
                         .TextMatrix(.Rows - 1, 2) = Format(83, "000")
                    End If
                    tipocpte = ""
                    
                Case "Recibo"
                    If rs.Fields!letra = "A" Then
                        .TextMatrix(.Rows - 1, 2) = Format(4, "000")
                    ElseIf rs.Fields!letra = "B" Then
                        .TextMatrix(.Rows - 1, 2) = Format(9, "000")
                    End If
                    tipocpte = ""
                    
                
                Case Else
                
            
                    
                    If rs.Fields!letra = "A" Then
                        .TextMatrix(.Rows - 1, 2) = Format(81, "000")
                    ElseIf rs.Fields!letra = "B" Then
                        .TextMatrix(.Rows - 1, 2) = Format(82, "000")
                    ElseIf IsNull(rs.Fields!letra) Or rs.Fields!letra <> "A" Then
                         .TextMatrix(.Rows - 1, 2) = Format(83, "000")
                    End If
                    tipocpte = ""
                    
                    
            
            
            End Select
            .TextMatrix(.Rows - 1, 3) = Format(rs.Fields!NroSuc, "00000")
            .TextMatrix(.Rows - 1, 4) = Format(rs!Numero, "00000000000000000000")
            .TextMatrix(.Rows - 1, 5) = ""
            
            
            If Left$(rs.Fields!Iva, 1) = 0 Then
                .TextMatrix(.Rows - 1, 6) = "99"
            Else
                .TextMatrix(.Rows - 1, 6) = "80"
            End If
            
            Dim aaass As String
            aaass = Format(Replace(rs.Fields!Cuit, "-", ""), "00000000000000000000")
            .TextMatrix(.Rows - 1, 7) = aaass
            .TextMatrix(.Rows - 1, 8) = rs!RazonSocial
            
                
                
                
            xnumero = rs!total * 100
            .TextMatrix(.Rows - 1, 9) = Format(xnumero, "000000000000000")
            
            If tipocpte = "NC" Then
                sumatotal = sumatotal - rs.Fields!total
            Else
                sumatotal = sumatotal + rs.Fields!total
            End If
            
            
            xnumero = rs!NOGRAVADO * 100
            .TextMatrix(.Rows - 1, 10) = Format(xnumero, "000000000000000")
            
            xnumero = rs!EXENTO * 100
            .TextMatrix(.Rows - 1, 11) = Format(xnumero, "000000000000000")
            
            
            If tipocpte = "NC" Then
                sumaNOGravExento = sumaNOGravExento - rs.Fields!NOGRAVADO - rs.Fields!EXENTO
            Else
                sumaNOGravExento = sumaNOGravExento + rs.Fields!NOGRAVADO + rs.Fields!EXENTO
            End If
            
            
            xnumero = rs!reteniva * 100
            .TextMatrix(.Rows - 1, 12) = Format(xnumero, "000000000000000")
            
            xnumero = rs!RETGANAN * 100
            .TextMatrix(.Rows - 1, 13) = Format(xnumero, "000000000000000")
            
            xnumero = rs!retenibr * 100
            .TextMatrix(.Rows - 1, 14) = Format(xnumero, "000000000000000")
            
            
            If tipocpte = "NC" Then
                sumaretencion = sumaretencion - rs.Fields!reteniva - rs.Fields!RETGANAN - rs.Fields!retenibr
            Else
                sumaretencion = sumaretencion + rs.Fields!reteniva + rs.Fields!RETGANAN + rs.Fields!retenibr
            End If
            
            .TextMatrix(.Rows - 1, 15) = Format(0, "000000000000000")
            
            .TextMatrix(.Rows - 1, 16) = Format(0, "000000000000000")
            .TextMatrix(.Rows - 1, 17) = "PES"
            .TextMatrix(.Rows - 1, 18) = "0001000000"
            
            
            
            xnumero = 0
            
            If rs.Fields!neto > 0 Then
                xnumero = xnumero + 1
            End If
            
            If rs.Fields!neto2 > 0 Then
                xnumero = xnumero + 1
            End If
            
            
            If rs.Fields!neto3 > 0 Then
                xnumero = xnumero + 1
            End If
            
            
            'If rs.Fields!NETO4 > 0 Then
            '    xnumero = xnumero + 1
            'End If
            
            
            
            .TextMatrix(.Rows - 1, 19) = xnumero
            .TextMatrix(.Rows - 1, 20) = "0"
            
            
            xnumero = 0
            
            
            xTotIVA = 0
            
            xTotIVA = rs.Fields("IVA 21") + rs.Fields("IVA 105") + rs.Fields("Iva27") '+ rs.Fields("Iva25")
            
            If tipocpte = "NC" Then
                sumaXIVA105 = sumaXIVA105 - xTotIVA
            Else
                sumaXIVA105 = sumaXIVA105 + xTotIVA
            End If
            
            
            xTotIVA = xTotIVA * 100
            .TextMatrix(.Rows - 1, 21) = Format(xTotIVA, "000000000000000")
            
            
            
            
            .TextMatrix(.Rows - 1, 22) = Format(0, "000000000000000")
            
            .TextMatrix(.Rows - 1, 23) = Format(0, "00000000000")
            
            
            .TextMatrix(.Rows - 1, 24) = ""
            
            
            
            .TextMatrix(.Rows - 1, 25) = Format(0, "000000000000000")
        End With
        
        
        With Me.GrdAlicuotasCpras
            
            If rs.Fields!neto > 0 Then
                .AddItem ""
                .TextMatrix(.Rows - 1, 1) = comptipoX(rs.Fields!Compbte, rs.Fields!letra)
                .TextMatrix(.Rows - 1, 2) = Format(rs.Fields!NroSuc, "00000")
                .TextMatrix(.Rows - 1, 3) = Format(rs!Numero, "00000000000000000000")
                
                If Left$(rs.Fields!Iva, 1) = 0 Then
                    .TextMatrix(.Rows - 1, 4) = "99"
                Else
                    .TextMatrix(.Rows - 1, 4) = "80"
                End If
                aaass = Format(Replace(rs.Fields!Cuit, "-", ""), "00000000000000000000")
                .TextMatrix(.Rows - 1, 5) = aaass
                
                xTotIVA = rs.Fields!neto * 100
                .TextMatrix(.Rows - 1, 6) = Format(xTotIVA, "000000000000000")
                
                .TextMatrix(.Rows - 1, 7) = Format(5, "0000")
                xTotIVA = rs.Fields("IVA 21") * 100
                .TextMatrix(.Rows - 1, 8) = Format(xTotIVA, "000000000000000")
            
                
                If tipocpte = "NC" Then
                    sumaxneto = sumaxneto - rs.Fields!neto
                Else
                    sumaxneto = sumaxneto + rs.Fields!neto
                End If
                
            End If
            
            
            If rs.Fields!neto2 > 0 Then
                .AddItem ""
                .TextMatrix(.Rows - 1, 1) = comptipoX(rs.Fields!Compbte, rs.Fields!letra)
                .TextMatrix(.Rows - 1, 2) = Format(rs.Fields!NroSuc, "00000")
                .TextMatrix(.Rows - 1, 3) = Format(rs!Numero, "00000000000000000000")
                If Left$(rs.Fields!Iva, 1) = 0 Then
                    .TextMatrix(.Rows - 1, 4) = "99"
                Else
                    .TextMatrix(.Rows - 1, 4) = "80"
                End If
                aaass = Format(Replace(rs.Fields!Cuit, "-", ""), "00000000000000000000")
                .TextMatrix(.Rows - 1, 5) = aaass
                
                xTotIVA = rs.Fields!neto2 * 100
                .TextMatrix(.Rows - 1, 6) = Format(xTotIVA, "000000000000000")
                .TextMatrix(.Rows - 1, 7) = Format(4, "0000")
                
                xTotIVA = rs.Fields("IVA 105") * 100
                .TextMatrix(.Rows - 1, 8) = Format(xTotIVA, "000000000000000")
                
                If tipocpte = "NC" Then
                    sumaxneto = sumaxneto - rs.Fields!neto2
                Else
                    sumaxneto = sumaxneto + rs.Fields!neto2
                End If
                
                
            End If
            
            
            If rs.Fields!neto3 > 0 Then
                .AddItem ""
                .TextMatrix(.Rows - 1, 1) = comptipoX(rs.Fields!Compbte, rs.Fields!letra)
                .TextMatrix(.Rows - 1, 2) = Format(rs.Fields!NroSuc, "00000")
                .TextMatrix(.Rows - 1, 3) = Format(rs!Numero, "00000000000000000000")
                If Left$(rs.Fields!Iva, 1) = 0 Then
                    .TextMatrix(.Rows - 1, 4) = "99"
                Else
                    .TextMatrix(.Rows - 1, 4) = "80"
                End If
                aaass = Format(Replace(rs.Fields!Cuit, "-", ""), "00000000000000000000")
                .TextMatrix(.Rows - 1, 5) = aaass
                
                xTotIVA = rs.Fields!neto3 * 100
                .TextMatrix(.Rows - 1, 6) = Format(xTotIVA, "000000000000000")
                .TextMatrix(.Rows - 1, 7) = Format(6, "0000")
                
                xTotIVA = rs.Fields("Iva27") * 100
                .TextMatrix(.Rows - 1, 8) = Format(xTotIVA, "000000000000000")
                
                
                
                
                If tipocpte = "NC" Then
                    sumaxneto = sumaxneto - rs.Fields!neto3
                Else
                    sumaxneto = sumaxneto + rs.Fields!neto3
                End If
                
                
            End If
            
            
            
            'If rs.Fields!NETO4 > 0 Then
            '    .AddItem ""
                
            '    .TextMatrix(.Rows - 1, 1) = comptipoX(rs.Fields!COMPBTE, rs.Fields!letra)
            '    .TextMatrix(.Rows - 1, 2) = Format(rs.Fields!Nrosuc, "00000")
            '    .TextMatrix(.Rows - 1, 3) = Format(rs!Numero, "00000000000000000000")
                
            '    If Left$(rs.Fields!Iva, 1) = 0 Then
            '        .TextMatrix(.Rows - 1, 4) = "99"
            '    Else
            '        .TextMatrix(.Rows - 1, 4) = "80"
            '    End If
                
             '   aaass = Format(Replace(rs.Fields!Cuit, "-", ""), "00000000000000000000")
             '   .TextMatrix(.Rows - 1, 5) = aaass
                
             '   xnumero = rs.Fields!NETO4 * 100
             '   .TextMatrix(.Rows - 1, 6) = Format(xnumero, "000000000000000")
             '   .TextMatrix(.Rows - 1, 7) = Format(6, "0000")
                
             '   xnumero = rs.Fields("Iva25") * 100
             '   .TextMatrix(.Rows - 1, 8) = Format(xnumero, "000000000000000")
                
                
                    
                    
                'If tipocpte = "NC" Then
                '    sumaxneto = sumaxneto - rs.Fields!neto4
                'Else
                '    sumaxneto = sumaxneto + rs.Fields!neto4
                'End If
                    
            
            
            'End If
        
        End With
        
        rs.MoveNext
    Loop

    lblSubtotGravadocpras.Caption = Format(sumaxneto, fmtIMPORTE2)
    lblsubtotalIVACpras.Caption = Format(sumaXIVA105, fmtIMPORTE2)
    lblsubtotExentocpras.Caption = Format(sumaNOGravExento, fmtIMPORTE2)
    lblsubtotalRetencionescpras.Caption = Format(sumaretencion, fmtIMPORTE2)
    
    Me.lbltotalcpras.Caption = Format(sumatotal, fmtIMPORTE2)
    
    


End If

rs.Close


End Function














Private Function comptipoX(xtipo As String, letra As String) As String
    Select Case xtipo
        Case "Factura"
            If letra = "A" Then
                comptipoX = Format(1, "000")
            ElseIf letra = "B" Then
                comptipoX = Format(6, "000")
            End If
        Case "N.Débito"
            If letra = "A" Then
                comptipoX = Format(2, "000")
            ElseIf letra = "B" Then
                comptipoX = Format(7, "000")
            End If
        Case "N.Crédito"
            If letra = "A" Then
                comptipoX = Format(3, "000")
            ElseIf letra = "B" Then
                comptipoX = Format(8, "000")
            End If
        
        Case "Ticket"
            If letra = "A" Then
                comptipoX = Format(81, "000")
            ElseIf letra = "B" Then
                comptipoX = Format(82, "000")
            ElseIf letra = "" Then
                comptipoX = Format(83, "000")
            End If
        Case "Recibo"
            If letra = "A" Then
                comptipoX = Format(4, "000")
            ElseIf letra = "B" Then
                comptipoX = Format(9, "000")
            End If
    End Select
End Function



         















Private Function CitiComprasCptes(nombruta As String)

Dim BL As String
Dim nDesp As Integer
BL$ = "                                                                                                                                                                                                         "
    
Dim vx As Integer
    
Open nombruta For Output As #1


With Me.GrdCptesCopras

    For nDesp = 1 To .Rows - 1
        Print #1, Spc(0); .TextMatrix(nDesp, 1) & .TextMatrix(nDesp, 2) & _
            .TextMatrix(nDesp, 3) & .TextMatrix(nDesp, 4) & .TextMatrix(nDesp, 5) & _
            .TextMatrix(nDesp, 6) & .TextMatrix(nDesp, 7) & Left$(.TextMatrix(nDesp, 8) & "" + BL$, 30) & _
            .TextMatrix(nDesp, 9) & .TextMatrix(nDesp, 10) & .TextMatrix(nDesp, 11) & _
            .TextMatrix(nDesp, 12) & .TextMatrix(nDesp, 13) & .TextMatrix(nDesp, 14) & _
            .TextMatrix(nDesp, 15) & .TextMatrix(nDesp, 16) & .TextMatrix(nDesp, 17) & _
            .TextMatrix(nDesp, 18) & .TextMatrix(nDesp, 19) & .TextMatrix(nDesp, 20) & _
            .TextMatrix(nDesp, 21) & .TextMatrix(nDesp, 22)
    Next nDesp

End With


Close #1
    

End Function















Private Function FuncionCITIVentasolddddddddd()

Dim sql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim xneto As Double
Dim xpercep As Double
Dim XIVA105 As Double


Dim sumaxneto As Double
Dim sumaxpercep As Double
Dim sumaXIVA105 As Double
Dim sumatotal As Double




Dim fdesde As String
Dim fhasta As String



Call InitGrid
Call InitGrid22


xneto = 0
xpercep = 0
XIVA105 = 0


sumaxneto = 0
sumaxpercep = 0
sumaXIVA105 = 0
sumatotal = 0

Me.lblIVA.Caption = "0.00"
Me.lblSubTotal1.Caption = "0.00"
Me.lblTotalciti.Caption = "0.00"




'sql = " SELECT Format([Fecha],'yyyymmdd') AS F, Format([Tipo],'000') AS TipoF, Format([Nrosuc],'00000') AS SUC, Format([NroCompbte],'00000000000000000000') AS NroFact, Format([NroCompbte],'00000000000000000000') AS NroFact2, IIf([CCIVA]='0','96','80') AS CI, Ctacte.NroCuit AS Ncuit, Format([Nombre],30) AS Nomb, Format([TotalOP],'000000000000000') AS TotalOP2, Format([NGrav],'000000000000000') AS NGrav2, Format('0','000000000000000') AS NOINF11, Format('0','000000000000000') AS NOINF12, Format('0','000000000000000') AS NOINF13, Format('0','000000000000000') AS NOINF14, " & _
      " Format('0','000000000000000') AS NOINF15, Format('0','000000000000000') AS NOINF16, 'PES' AS CODMONEDA, '0001000000' AS Tipocambio, 1 AS CantAlicuotas, IIf([letra]='A',[Neto],[Neto]) AS NetoG, '1050' AS AIVA, IIf([letra]='A',[IVA21],[NetoG]*0.21) AS IVA021, Format('0','000000000000000') AS Exentas, Format('0','000000000000000') AS NOINF21, Space(3) AS NOINF23, Format('0','00000000') AS FPRet, Format('0','000000000000000') AS Ret, Ctacte.Letra,  " & _
      " Ctacte.fecha, Ctacte.Total, Ctacte.flato, Ctacte.Anulado, [total]*100 AS TotalOP, [NetoNoGrav]*100 AS NGrav, Ctacte.Autorizado, Ctacte.Doctipo, Ctacte.NroDoc, Left$([ctacte].[CondIva],1) AS CCIVA, Ctacte.NroCompbte, Ctacte.[IVA10,5]  " & _
      " From Ctacte " & _
      " WHERE (((Format([Tipo],'000'))=1 Or (Format([Tipo],'000'))=3) AND ((Ctacte.Fecha) Between #" & Format(TextFechaDesde.Text, "mm/dd/yyyy") & "#" & " and # " & Format(TextFechaHasta.Text, "mm/dd/yyyy") & "#) AND ((Ctacte.Total)>0) AND ((Ctacte.flato)=0) AND ((Ctacte.Anulado)=False) AND ((Ctacte.Autorizado)=True)) " & _
      " ORDER BY Ctacte.Letra, Ctacte.Fecha, Ctacte.NroCompbte "


'sql = " SELECT Format([Fecha],'yyyymmdd') AS F, Format([Tipo],'000') AS TipoF, Format([Nrosuc],'00000') AS SUC, Format([NroCompbte],'00000000000000000000') AS NroFact, Format([NroCompbte],'00000000000000000000') AS NroFact2, IIf([CCIVA]='0','96','80') AS CI, Ctacte.NroCuit AS Ncuit, Format([Nombre],30) AS Nomb, Format([TotalOP],'000000000000000') AS TotalOP2, Format([NGrav],'000000000000000') AS NGrav2, Format('0','000000000000000') AS NOINF11, Format('0','000000000000000') AS NOINF12, Format('0','000000000000000') AS NOINF13, Format('0','000000000000000') AS NOINF14, " & _
     " Format('0','000000000000000') AS NOINF15, Format('0','000000000000000') AS NOINF16, 'PES' AS CODMONEDA, '0001000000' AS Tipocambio, 1 AS CantAlicuotas, IIf([ctacte].[tipo]=3,IIf([letra]='A',([Neto]*-1),([Neto]*-1)),IIf([letra]='A',[Neto],[Neto])) AS NetoG, '1050' AS AIVA, IIf([letra]='A',[IVA21],[NetoG]*0.21) AS IVA021, Format('0','000000000000000') AS Exentas, Format('0','000000000000000') AS NOINF21, Space(3) AS NOINF23, " & _
     " Format('0','00000000') AS FPRet, Format('0','000000000000000') AS Ret, Ctacte.Letra, Ctacte.Fecha, Ctacte.Total, Ctacte.flato, Ctacte.Anulado, IIf([ctacte].[tipo]=3,(([total]*100)*-1),[total]*100) AS TotalOP, IIf([ctacte].[tipo]=3,(([NetoNoGrav]*100)*-1),[NetoNoGrav]*100) AS NGrav, Ctacte.Autorizado, Ctacte.Doctipo, Ctacte.NroDoc, Left$([ctacte].[CondIva],1) AS CCIVA, Ctacte.NroCompbte, IIf([ctacte].[tipo]=3,[ctacte].[IVA10,5]*-1,[ctacte].[IVA10,5]) AS IVA1050 " & _
     " From Ctacte " & _
     " WHERE (((Format([Tipo],'000'))=1 Or (Format([Tipo],'000'))=3) AND ((Ctacte.Fecha) Between #" & Format(TextFechaDesde.Text, "mm/dd/yyyy") & "#" & " and # " & Format(TextFechaHasta.Text, "mm/dd/yyyy") & "# ) AND ((Ctacte.Total)>0) AND ((Ctacte.flato)=0) AND ((Ctacte.Anulado)=False) AND ((Ctacte.Autorizado)=True)) " & _
     " ORDER BY Ctacte.Letra, Ctacte.Fecha, Ctacte.NroCompbte "









sql = " SELECT Format([Fecha],'yyyymmdd') AS F, Format([Tipo],'000') AS TipoF, Format([Nrosuc],'00000') AS SUC, Format([NroCompbte],'00000000000000000000') AS NroFact, Format([NroCompbte],'00000000000000000000') AS NroFact2, IIf([CCIVA]='0','96','80') AS CI, Ctacte.NroCuit AS Ncuit, Format([Nombre],30) AS Nomb, Format([TotalOP],'000000000000000') AS TotalOP2, " & _
     " Format([NGrav],'000000000000000') AS NGrav2, Format('0','000000000000000') AS NOINF11, Format('0','000000000000000') AS NOINF12, Format('0','000000000000000') AS NOINF13, Format('0','000000000000000') AS NOINF14, Format('0','000000000000000') AS NOINF15, Format('0','000000000000000') AS NOINF16, 'PES' AS CODMONEDA, '0001000000' AS Tipocambio, 1 AS CantAlicuotas, IIf([letra]='A',[Neto],[Neto]) AS NetoG, '1050' AS AIVA, IIf([letra]='A',[IVA21],[IVA21]) AS IVA021, Format('0','000000000000000') AS Exentas, Format('0','000000000000000') AS NOINF21, Space(3) AS NOINF23, Format('0','00000000') AS FPRet, Format('0','000000000000000') AS Ret, Ctacte.Letra, Ctacte.Fecha, " & _
     " Ctacte.Total, Ctacte.flato, Ctacte.Anulado, [total]*100 AS TotalOP, [NetoNoGrav]*100 AS NGrav, Ctacte.Autorizado, Ctacte.Doctipo, Ctacte.NroDoc, Left$([ctacte].[CondIva],1) AS CCIVA, Ctacte.NroCompbte, Ctacte.[IVA10,5] AS IVA1050, Format([ctacte].[FVtodepago],'yyyymmdd') AS Fvto " & _
     " From Ctacte " & _
     " WHERE (((Format([Tipo],'000'))=1 Or (Format([Tipo],'000'))=3  Or (Format([Tipo],'000'))=2 ) AND ((Ctacte.Fecha) Between  #" & Format(TextFechaDesde.Text, "mm/dd/yyyy") & "#" & " and # " & Format(TextFechaHasta.Text, "mm/dd/yyyy") & "#) AND ((Ctacte.Total)>0) AND ((Ctacte.flato)=0) AND ((Ctacte.Anulado)=False) AND ((Ctacte.Autorizado)=True)) " & _
     " ORDER BY Ctacte.Letra, Ctacte.Fecha, Ctacte.NroCompbte"




rs.Open sql, conn, adLockOptimistic


        
        '.TextMatrix(0, 1) = "Fecha"  'Tipo de registro
        '.TextMatrix(0, 2) = "Tipo"
        '.TextMatrix(0, 3) = "Pvta"
        '.TextMatrix(0, 4) = "Nro"
        '.TextMatrix(0, 5) = "Nro hasta"
        '.TextMatrix(0, 6) = "CDoc"
        '.TextMatrix(0, 7) = "NroID"
        '.TextMatrix(0, 8) = "Nombre"
        '.TextMatrix(0, 9) = "Total"
        '.TextMatrix(0, 10) = "No Grav"
        
        '.TextMatrix(0, 11) = "No_Informa"
        '.TextMatrix(0, 12) = "No_Informa"
        '.TextMatrix(0, 13) = "No_Informa"
        '.TextMatrix(0, 14) = "No_Informa"
        '.TextMatrix(0, 15) = "No_Informa"
        '.TextMatrix(0, 16) = "No_Informa" ' NI N15
        
        '.TextMatrix(0, 17) = "Cod_Moneda"
        '.TextMatrix(0, 18) = "T_cambio" '
        '.TextMatrix(0, 19) = "Cant_AlicIVA"  '
        '.TextMatrix(0, 20) = "Cod_OP" '
        '.TextMatrix(0, 21) = "Otros Tributos"
        '.TextMatrix(0, 22) = "FechaVtopago"

If (rs.EOF And rs.BOF) = False Then
    rs.MoveFirst
    Do While Not rs.EOF
        With gridDetalle
            .AddItem ""
            
            
            
            
            .TextMatrix(.Rows - 1, 1) = rs.Fields!f
            
            
            If rs.Fields!TipoF = "001" Then
                If rs.Fields!letra = "A" Then
                    .TextMatrix(.Rows - 1, 2) = Format(1, "000")
                ElseIf rs.Fields!letra = "B" Then
                    .TextMatrix(.Rows - 1, 2) = Format(6, "000")
                End If
            
            ElseIf rs.Fields!TipoF = "003" Then
                If rs.Fields!letra = "A" Then
                    .TextMatrix(.Rows - 1, 2) = Format(3, "000")
                ElseIf rs.Fields!letra = "B" Then
                    .TextMatrix(.Rows - 1, 2) = Format(8, "000")
                End If
            
            ElseIf rs.Fields!TipoF = "002" Then
                If rs.Fields!letra = "A" Then
                    .TextMatrix(.Rows - 1, 2) = Format(2, "000")
                ElseIf rs.Fields!letra = "B" Then
                    .TextMatrix(.Rows - 1, 2) = Format(7, "000")
                End If
            End If
            
            
            .TextMatrix(.Rows - 1, 3) = rs.Fields!suc
            .TextMatrix(.Rows - 1, 4) = Trim$(rs!Nrofact)
            .TextMatrix(.Rows - 1, 5) = Trim$(rs!NroFact2)
            
            
            Dim aaass As String
            
            
             aaass = Format(Replace(rs.Fields!Ncuit, "-", ""), "00000000000000000000")
            
            
            
            
            If rs.Fields!letra = "B" And aaass = "00000000000000000000" And rs.Fields!total < 1000 Then
                .TextMatrix(.Rows - 1, 6) = "99"
            ElseIf rs.Fields!letra = "B" And aaass = "00000000000000000000" And rs.Fields!total >= 1000 Then
                .TextMatrix(.Rows - 1, 6) = "96"
                 aaass = Format(Replace(rs.Fields!nrodoc, "-", ""), "00000000000000000000")
            Else
                .TextMatrix(.Rows - 1, 6) = "80"
            End If
            
            
            .TextMatrix(.Rows - 1, 7) = aaass
            .TextMatrix(.Rows - 1, 8) = rs!nomb
            
            
            'If rs.Fields!TipoF = "003" Then
            
            'Mid(string, start[, length])


            
            
            '.TextMatrix(.Rows - 1, 9) = "-" & Mid$(Trim$(rs!TotalOP2), 1, 13)
            '.TextMatrix(.Rows - 1, 10) = "-" & Mid$(Trim$(rs!NGrav2), 1, 13)
            
            
            '.TextMatrix(.Rows - 1, 9) = "-" & Format(rs!TotalOP, "00000000000000")
            '.TextMatrix(.Rows - 1, 10) = "-" & Format(rs!NGrav, "00000000000000")
            
            
            'Else
            
            .TextMatrix(.Rows - 1, 9) = Trim$(rs!TotalOP2)
            .TextMatrix(.Rows - 1, 10) = Trim$(rs!NGrav2)
            
            'End If
            
            
            
            
            .TextMatrix(.Rows - 1, 11) = Trim$(rs!NOINF11)
            .TextMatrix(.Rows - 1, 12) = Trim$(rs!NOINF11)
            .TextMatrix(.Rows - 1, 13) = Trim$(rs!NOINF11)
            .TextMatrix(.Rows - 1, 14) = Trim$(rs!NOINF11)
            .TextMatrix(.Rows - 1, 15) = Trim$(rs!NOINF11)
            .TextMatrix(.Rows - 1, 16) = Trim$(rs!NOINF11)
            
            .TextMatrix(.Rows - 1, 17) = "PES"
            .TextMatrix(.Rows - 1, 18) = "0001000000"
            .TextMatrix(.Rows - 1, 19) = "1"
            
            .TextMatrix(.Rows - 1, 20) = "0"
            
            .TextMatrix(.Rows - 1, 21) = Trim$(rs!NOINF11)
            .TextMatrix(.Rows - 1, 22) = rs.Fields!Fvto
        
        End With
        
        
        '.TextMatrix(0, 1) = "Tipo"  'Tipo de registro
        '.TextMatrix(0, 2) = "Pvta"
        '.TextMatrix(0, 3) = "Nro"
        '.TextMatrix(0, 4) = "Neto"
        '.TextMatrix(0, 5) = "IVA"
        '.TextMatrix(0, 6) = "Impto Liq"

        
        With gridDetalle2
            .AddItem ""
            
            
            'If rs.Fields!Letra = "A" Then
            '    .TextMatrix(.Rows - 1, 1) = Format(1, "000")
            'ElseIf rs.Fields!Letra = "B" Then
            '    .TextMatrix(.Rows - 1, 1) = Format(6, "000")
            'End If
            
            If rs.Fields!TipoF = "001" Then
                If rs.Fields!letra = "A" Then
                    .TextMatrix(.Rows - 1, 1) = Format(1, "000")
                ElseIf rs.Fields!letra = "B" Then
                    .TextMatrix(.Rows - 1, 1) = Format(6, "000")
                End If
            ElseIf rs.Fields!TipoF = "003" Then
                If rs.Fields!letra = "A" Then
                    .TextMatrix(.Rows - 1, 1) = Format(3, "000")
                ElseIf rs.Fields!letra = "B" Then
                    .TextMatrix(.Rows - 1, 1) = Format(8, "000")
                End If
            
            ElseIf rs.Fields!TipoF = "002" Then
                If rs.Fields!letra = "A" Then
                    .TextMatrix(.Rows - 1, 1) = Format(2, "000")
                ElseIf rs.Fields!letra = "B" Then
                    .TextMatrix(.Rows - 1, 1) = Format(7, "000")
                End If
            
            End If

            .TextMatrix(.Rows - 1, 2) = rs.Fields!suc
            .TextMatrix(.Rows - 1, 3) = Trim$(rs!Nrofact)
            
            
            
            
            
            'xneto = (rs!NetoG * 100)
            'XIVA105 = (rs!IVA1050 * 100)
            
            
            
            
            
            
            
            If ProrrateoIVA1 > 0 Then
                xneto = (rs.Fields!total / 1.105) + ProrrateoIVA1
                XIVA105 = rs.Fields!total - xneto
                ProrrateoIVA1 = 0
            
            Else
                xneto = rs.Fields!total / 1.105
                XIVA105 = xneto * 0.105
            End If
            
            
            xneto = Format(xneto, fmtIMPORTE2)
            XIVA105 = Format(XIVA105, fmtIMPORTE2)

            
            
            
            If rs.Fields!TipoF = "003" Then
                sumaxneto = sumaxneto - xneto
                sumaXIVA105 = sumaXIVA105 - XIVA105
                sumatotal = sumatotal - rs.Fields!total
            Else
                sumaxneto = sumaxneto + xneto
                sumaXIVA105 = sumaXIVA105 + XIVA105
                sumatotal = sumatotal + rs.Fields!total
            End If
            
            
            Me.lblIVA.Caption = Format(sumaXIVA105, fmtIMPORTE2)
            Me.lblSubTotal1.Caption = Format(sumaxneto, fmtIMPORTE2)
            Me.lblTotalciti.Caption = Format(sumatotal, fmtIMPORTE2)
            
            
            
            xneto = xneto * 100
            XIVA105 = XIVA105 * 100
            
            
            
            
            
            
            'If rs.Fields!TipoF = "003" Then
            
           '     .TextMatrix(.Rows - 1, 4) = "-" & Format(xneto, "00000000000000")
           '     .TextMatrix(.Rows - 1, 5) = Format(4, "0000")
           '     .TextMatrix(.Rows - 1, 6) = "-" & Format(XIVA105, "00000000000000")
            
            
            'Else
                
                
                .TextMatrix(.Rows - 1, 4) = Format(xneto, "000000000000000")
                .TextMatrix(.Rows - 1, 5) = Format(4, "0000")
                .TextMatrix(.Rows - 1, 6) = Format(XIVA105, "000000000000000")
                
            'End If
            
        
        End With
        
        rs.MoveNext
    
    Loop
End If

rs.Close


End Function















Private Function ProrrateoIVA(tt As Double, tneto As Double) As Double

Dim neto1 As Double
neto1 = Format(tt / 1.105, fmtIMPORTE2)
ProrrateoIVA = neto1 - tneto

End Function

























Private Function FuncionCITIVentas()

Dim sql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim xneto As Double
Dim xpercep As Double


Dim fdesde As String
Dim fhasta As String



Me.lblNOGravado.Caption = "0.00"
Me.lblimpuestos.Caption = "0.00"
lblSubTotal1.Caption = "0.00"
lblIVA.Caption = "0.00"
lblTotalciti.Caption = "0.00"


'Me.lbliva21.Caption  = "0.00"
'Me.lblNoGravado.Caption = "0.00"






Dim tneto As Double
Dim Totneto As Double
Dim tIva As Double
Dim TotIVA As Double


Dim TotImpuesto As Double
Dim TotTotal As Double
Dim TotNOGravado As Double




'sql = " SELECT Format([Fecha],'yyyymmdd') AS F, Format([Tipo],'000') AS TipoF, Format([Nrosuc],'00000') AS SUC, Format([NroCompbte],'00000000000000000000') AS NroFact, Format([NroCompbte],'00000000000000000000') AS NroFact2, IIf([letra]='A','80','80') AS CI, Ctacte.NroCuit AS Ncuit, Format([Nombre],30) AS Nomb, Format([TotalOP],'000000000000000') AS TotalOP2, Format([NGrav],'000000000000000') AS NGrav2, " & _
      " Format('0','000000000000000') AS NOINF11, Format('0','000000000000000') AS NOINF12, Format('0','000000000000000') AS NOINF13, Format('0','000000000000000') AS NOINF14, Format('0','000000000000000') AS NOINF15, Format('0','000000000000000') AS NOINF16, 'PES' AS CODMONEDA, '0001000000' AS Tipocambio, 1 AS CantAlicuotas, IIf([letra]='A',[Neto],[Neto]/1.21) AS NetoG, '2100' AS AIVA, IIf([letra]='A',[IVA21],[NetoG]*0.21) AS IVA021, Format('0','000000000000000') AS Exentas, Format('0','000000000000000') AS NOINF21, Space(3) AS NOINF23, Format('0','00000000') AS FPRet, Format('0','000000000000000') AS Ret, Ctacte.Fecha, " & _
      " Ctacte.Letra, Ctacte.Total, Ctacte.flato, Ctacte.Anulado, [total]*100 AS TotalOP, [NetoNoGrav]*100 AS NGrav, [Retenibr]*100 AS Perc, Ctacte.Retenibr, Ctacte.NetoNoGrav, Ctacte.Autorizado, Ctacte.Fecha " & _
      " From Ctacte " & _
      " WHERE (((Format([Tipo],'000'))=1 Or (Format([Tipo],'000'))=3 Or (Format([Tipo],'000'))=2) AND ((Ctacte.Total)>0) AND ((Ctacte.flato)=0) AND ((Ctacte.Anulado)=False) AND ((Ctacte.Autorizado)=True Or [ctacte].[nrosuc]<>'0004') AND ((Ctacte.Fecha) Between    #" & Format(TextFechaDesde.Text, "mm/dd/yyyy") & "#" & " and # " & Format(TextFechaHasta.Text, "mm/dd/yyyy") & "# )) " & _
      " ORDER BY Format([NroCompbte],'00000000000000000000'), Ctacte.Fecha "









sql = " SELECT Format([Fecha],'yyyymmdd') AS F, Format([Tipo],'000') AS TipoF, Format([Nrosuc],'00000') AS SUC, Format([NroCompbte],'00000000000000000000') AS NroFact, Format([NroCompbte],'00000000000000000000') AS NroFact2, IIf([letra]='A','80','80') AS CI, Ctacte.NroCuit AS Ncuit, Format([Nombre],30) AS Nomb, Format([TotalOP],'000000000000000') AS TotalOP2, Format([NGrav],'000000000000000') AS NGrav2, " & _
      " Format('0','000000000000000') AS NOINF11, Format('0','000000000000000') AS NOINF12, Format('0','000000000000000') AS NOINF13, Format('0','000000000000000') AS NOINF14, Format('0','000000000000000') AS NOINF15, Format('0','000000000000000') AS NOINF16, 'PES' AS CODMONEDA, '0001000000' AS Tipocambio, 1 AS CantAlicuotas, IIf([letra]='A',[Neto],[Neto]/1.21) AS NetoG, '2100' AS AIVA, IIf([letra]='A',[IVA21],[NetoG]*0.21) AS IVA021, Format('0','000000000000000') AS Exentas, Format('0','000000000000000') AS NOINF21, Space(3) AS NOINF23, Format('0','00000000') AS FPRet, Format('0','000000000000000') AS Ret, Ctacte.Fecha, " & _
      " Ctacte.Letra, Ctacte.Total, Ctacte.flato, Ctacte.Anulado, [total]*100 AS TotalOP, [NetoNoGrav]*100 AS NGrav, [Retenibr]*100 AS Perc, Ctacte.Retenibr, Ctacte.NetoNoGrav, Ctacte.Autorizado, Ctacte.Fecha " & _
      " From Ctacte " & _
      " WHERE (((Format([Tipo],'000'))=1 Or (Format([Tipo],'000'))=3 Or (Format([Tipo],'000'))=2) AND ((Ctacte.Total)>0) AND ((Ctacte.flato)=0) AND ((Ctacte.Anulado)=False) AND ((Ctacte.Autorizado)=True Or [ctacte].[Nrosuc]<>'0004')  AND ((Ctacte.Fecha) Between    #" & Format(TextFechaDesde.Text, "mm/dd/yyyy") & "#" & " and # " & Format(TextFechaHasta.Text, "mm/dd/yyyy") & "# )) " & _
      " ORDER BY Format([NroCompbte],'00000000000000000000'), Ctacte.Fecha "















     '((Ctacte.Autorizado)=True Or [ctacte].[Nrosuc]<>'0004')





rs.Open sql, conn, adLockOptimistic


        
        '.TextMatrix(0, 1) = "Fecha"  'Tipo de registro
        '.TextMatrix(0, 2) = "Tipo"
        '.TextMatrix(0, 3) = "Pvta"
        '.TextMatrix(0, 4) = "Nro"
        '.TextMatrix(0, 5) = "Nro hasta"
        '.TextMatrix(0, 6) = "CDoc"
        '.TextMatrix(0, 7) = "NroID"
        '.TextMatrix(0, 8) = "Nombre"
        '.TextMatrix(0, 9) = "Total"
        '.TextMatrix(0, 10) = "No Grav"
        
        '.TextMatrix(0, 11) = "No_Informa"
        '.TextMatrix(0, 12) = "No_Informa"
        '.TextMatrix(0, 13) = "No_Informa"
        '.TextMatrix(0, 14) = "No_Informa"
        '.TextMatrix(0, 15) = "No_Informa"
        '.TextMatrix(0, 16) = "No_Informa" ' NI N15
        
        '.TextMatrix(0, 17) = "Cod_Moneda"
        '.TextMatrix(0, 18) = "T_cambio" '
        '.TextMatrix(0, 19) = "Cant_AlicIVA"  '
        '.TextMatrix(0, 20) = "Cod_OP" '
        '.TextMatrix(0, 21) = "Otros Tributos"
        '.TextMatrix(0, 22) = "FechaVtopago"



If (rs.EOF And rs.BOF) = False Then
    rs.MoveFirst
    Do While Not rs.EOF
        With gridDetalle
            .AddItem ""
            .TextMatrix(.Rows - 1, 1) = rs.Fields!f
            
            'If rs.Fields!letra = "A" Then
            '    .TextMatrix(.Rows - 1, 2) = Format(1, "000")
            'ElseIf rs.Fields!letra = "B" Then
            '    .TextMatrix(.Rows - 1, 2) = Format(6, "000")
            'End If
            
            
            
            If rs.Fields!TipoF = "001" Then
                If rs.Fields!letra = "A" Then
                    .TextMatrix(.Rows - 1, 2) = Format(1, "000")
                ElseIf rs.Fields!letra = "B" Then
                    .TextMatrix(.Rows - 1, 2) = Format(6, "000")
                End If
            
            ElseIf rs.Fields!TipoF = "003" Then
                If rs.Fields!letra = "A" Then
                    .TextMatrix(.Rows - 1, 2) = Format(3, "000")
                ElseIf rs.Fields!letra = "B" Then
                    .TextMatrix(.Rows - 1, 2) = Format(8, "000")
                End If
            
            ElseIf rs.Fields!TipoF = "002" Then
                If rs.Fields!letra = "A" Then
                    .TextMatrix(.Rows - 1, 2) = Format(2, "000")
                ElseIf rs.Fields!letra = "B" Then
                    .TextMatrix(.Rows - 1, 2) = Format(7, "000")
                End If
            End If

            
            
            
            
            
            
            
            
            
            
            
            
            .TextMatrix(.Rows - 1, 3) = rs.Fields!suc
            .TextMatrix(.Rows - 1, 4) = Trim$(rs!Nrofact)
            .TextMatrix(.Rows - 1, 5) = Trim$(rs!NroFact2)
            
            
            Dim aaass As String
            
            
            If Len(Trim$(rs.Fields!Ncuit)) <= 10 Then
                aaass = "00000000000000000000"
            Else
                aaass = Format(Replace(rs.Fields!Ncuit, "-", ""), "00000000000000000000")
            End If
            
            
            
            'If rs.Fields!letra = "B" And aaass = "00000000000000000000" And rs.Fields!total < 1000 Then
            '    .TextMatrix(.Rows - 1, 6) = "99"
            'ElseIf rs.Fields!letra = "B" And aaass = "00000000000000000000" And rs.Fields!total > 1000 Then
            '    .TextMatrix(.Rows - 1, 6) = "99"
            '    aaass = "00000000000022222222"
            'Else
            '    .TextMatrix(.Rows - 1, 6) = "80"
            'End If
            
            
            
            
            
            
            
            
            
             If rs.Fields!letra = "B" And aaass = "00000000000000000000" And rs.Fields!total < 1000 Then
                .TextMatrix(.Rows - 1, 6) = "99"
            ElseIf rs.Fields!letra = "B" And aaass = "00000000000000000000" And rs.Fields!total >= 1000 Then
                .TextMatrix(.Rows - 1, 6) = "96"
                 aaass = Format(rs.Fields!Ncuit, "00000000000000000000")
            Else
                .TextMatrix(.Rows - 1, 6) = "80"
            End If
            

            
            
            
            
            
            
            
            
            
            
            
            .TextMatrix(.Rows - 1, 7) = aaass
            .TextMatrix(.Rows - 1, 8) = rs!nomb
            .TextMatrix(.Rows - 1, 9) = Trim$(rs!TotalOP2)
            .TextMatrix(.Rows - 1, 10) = Trim$(rs!NGrav2)
            
            .TextMatrix(.Rows - 1, 11) = Trim$(rs!NOINF11)
            .TextMatrix(.Rows - 1, 12) = Trim$(rs!NOINF11)
            .TextMatrix(.Rows - 1, 13) = Trim$(rs!NOINF11)
            .TextMatrix(.Rows - 1, 14) = Format(Trim$(rs!Perc), "000000000000000")
            .TextMatrix(.Rows - 1, 15) = Trim$(rs!NOINF11)
            .TextMatrix(.Rows - 1, 16) = Trim$(rs!NOINF11)
            
            .TextMatrix(.Rows - 1, 17) = "PES"
            .TextMatrix(.Rows - 1, 18) = "0001000000"
            .TextMatrix(.Rows - 1, 19) = "1"
            If rs.Fields!total - rs.Fields!retenibr - rs.Fields!NetoNoGrav = 0 Then
                .TextMatrix(.Rows - 1, 20) = "N"
            Else
                .TextMatrix(.Rows - 1, 20) = "0"
            End If
            .TextMatrix(.Rows - 1, 21) = Trim$(rs!NOINF11)
            .TextMatrix(.Rows - 1, 22) = "00000000"
        End With
        
        
        '.TextMatrix(0, 1) = "Tipo"  'Tipo de registro
        '.TextMatrix(0, 2) = "Pvta"
        '.TextMatrix(0, 3) = "Nro"
        '.TextMatrix(0, 4) = "Neto"
        '.TextMatrix(0, 5) = "IVA"
        '.TextMatrix(0, 6) = "Impto Liq"

        
        With gridDetalle2
            .AddItem ""
            
            tneto = 0
            tIva = 0
            
            
            
            
            
            
            'lblTotalciti.Caption = Format(TotTotal, fmtIMPORTE2)
            'lblimpuestos.Caption = Format(TotImpuesto, fmtIMPORTE2)

            
            
            
            
            'If rs.Fields!letra = "A" Then
            '    .TextMatrix(.Rows - 1, 1) = Format(1, "000")
            'ElseIf rs.Fields!letra = "B" Then
            '    .TextMatrix(.Rows - 1, 1) = Format(6, "000")
            'End If
            
            
            
            
            If rs.Fields!TipoF = "001" Then
                If rs.Fields!letra = "A" Then
                    .TextMatrix(.Rows - 1, 1) = Format(1, "000")
                ElseIf rs.Fields!letra = "B" Then
                    .TextMatrix(.Rows - 1, 1) = Format(6, "000")
                End If
            ElseIf rs.Fields!TipoF = "003" Then
                If rs.Fields!letra = "A" Then
                    .TextMatrix(.Rows - 1, 1) = Format(3, "000")
                ElseIf rs.Fields!letra = "B" Then
                    .TextMatrix(.Rows - 1, 1) = Format(8, "000")
                End If
            
            ElseIf rs.Fields!TipoF = "002" Then
                If rs.Fields!letra = "A" Then
                    .TextMatrix(.Rows - 1, 1) = Format(2, "000")
                ElseIf rs.Fields!letra = "B" Then
                    .TextMatrix(.Rows - 1, 1) = Format(7, "000")
                End If
            
            End If

            
            
            tneto = rs.Fields!total - rs.Fields!retenibr - rs.Fields!NetoNoGrav
            tneto = tneto / 1.21
            tIva = tneto * 0.21

            
            
            
            .TextMatrix(.Rows - 1, 2) = rs.Fields!suc
            .TextMatrix(.Rows - 1, 3) = Trim$(rs!Nrofact)
            'xneto = Format(rs!NetoG, fmtNro)
            .TextMatrix(.Rows - 1, 4) = Format(tneto * 100, "000000000000000")
            
            
            If tneto = 0 Then
            
                .TextMatrix(.Rows - 1, 5) = Format(3, "0000")
                'xneto = Format(rs!IVA021, fmtNro)
            Else
                .TextMatrix(.Rows - 1, 5) = Format(5, "0000")
                'xneto = Format(rs!IVA021, fmtNro)
            
            End If
            
            
            .TextMatrix(.Rows - 1, 6) = Format(tIva * 100, "000000000000000")
            
            
            
            
            
            
            
            
            If rs.Fields!TipoF = "003" Then
                Totneto = Totneto - tneto
                TotIVA = TotIVA - tIva
                TotTotal = TotTotal - rs.Fields!total
                TotImpuesto = TotImpuesto - rs.Fields!retenibr
                TotNOGravado = TotNOGravado - rs.Fields!NetoNoGrav
            Else
                Totneto = Totneto + tneto
                TotIVA = TotIVA + tIva
                TotTotal = TotTotal + rs.Fields!total
                TotImpuesto = TotImpuesto + rs.Fields!retenibr
                TotNOGravado = TotNOGravado + rs.Fields!NetoNoGrav
            End If

            
            
            
            
            
            
            
            
            
            
        
        
        End With
        
        rs.MoveNext
    
    Loop
    
    
    lblIVA.Caption = Format(TotIVA, fmtIMPORTE2)
    lblSubTotal1.Caption = Format(Totneto, fmtIMPORTE2)
    lblTotalciti.Caption = Format(TotTotal, fmtIMPORTE2)
    lblimpuestos.Caption = Format(TotImpuesto, fmtIMPORTE2)
    Me.lblNOGravado.Caption = Format(TotNOGravado, fmtIMPORTE2)



End If

rs.Close


End Function











Private Function GenerarCptescompras(nombruta As String)

Dim BL As String
Dim nDesp As Integer
BL$ = "                                                                                                                                                                                                         "
    
Dim vx As Integer
    
Open nombruta For Output As #1


With GrdCptesCopras
    For nDesp = 1 To .Rows - 1
        Print #1, Spc(0); .TextMatrix(nDesp, 1) & .TextMatrix(nDesp, 2) & _
            .TextMatrix(nDesp, 3) & .TextMatrix(nDesp, 4) & Left$(.TextMatrix(nDesp, 5) & "" + BL$, 16) & _
            .TextMatrix(nDesp, 6) & .TextMatrix(nDesp, 7) & Left$(.TextMatrix(nDesp, 8) & "" + BL$, 30) & _
            .TextMatrix(nDesp, 9) & .TextMatrix(nDesp, 10) & .TextMatrix(nDesp, 11) & _
            .TextMatrix(nDesp, 12) & .TextMatrix(nDesp, 13) & .TextMatrix(nDesp, 14) & _
            .TextMatrix(nDesp, 15) & .TextMatrix(nDesp, 16) & .TextMatrix(nDesp, 17) & _
            .TextMatrix(nDesp, 18) & .TextMatrix(nDesp, 19) & .TextMatrix(nDesp, 20) & _
            .TextMatrix(nDesp, 21) & .TextMatrix(nDesp, 22) & .TextMatrix(nDesp, 23) & Left$(.TextMatrix(nDesp, 24) & "" + BL$, 30) & .TextMatrix(nDesp, 25)
        
    Next nDesp
    

End With


Close #1
    

End Function






         








Private Function GeneraALIctasCps(nombruta As String)

Dim BL As String
Dim nDesp As Integer
BL$ = "                                                                                                                                                                                                         "
    
Dim vx As Integer
    
Open nombruta For Output As #1

With GrdAlicuotasCpras
    
    
    For nDesp = 1 To .Rows - 1
        Print #1, Spc(0); .TextMatrix(nDesp, 1) & .TextMatrix(nDesp, 2) & _
            .TextMatrix(nDesp, 3) & .TextMatrix(nDesp, 4) & .TextMatrix(nDesp, 5) & _
            .TextMatrix(nDesp, 6) & .TextMatrix(nDesp, 7) & .TextMatrix(nDesp, 8)

    Next nDesp
    

End With


Close #1
    

End Function














Private Sub llenocombsss()
    Dim i As Integer
    
    For i = 1 To 12
        CmbMes.AddItem Format(i, "00")
    Next i
    
    For i = 1990 To 2050
        Me.cmbyear.AddItem i
    Next i

    Me.cmbyear.Text = Year(Date)
    
    i = Format(Now, "mm")
    CmbMes.Text = Format(i, "00")
    
    

End Sub












