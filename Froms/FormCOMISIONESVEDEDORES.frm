VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form FormCOMISIONESVEDEDORES 
   Caption         =   "Listado de comisiones"
   ClientHeight    =   8115
   ClientLeft      =   2580
   ClientTop       =   2280
   ClientWidth     =   10110
   Icon            =   "FormCOMISIONESVEDEDORES.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   8115
   ScaleWidth      =   10110
   Begin VB.Frame Frame1 
      Height          =   1815
      Left            =   0
      TabIndex        =   4
      Top             =   0
      Width           =   6495
      Begin VB.CommandButton btnaddcliente 
         Caption         =   "...."
         Height          =   315
         Left            =   5520
         TabIndex        =   6
         Top             =   1380
         Width           =   375
      End
      Begin VB.CommandButton btnquitarnombre 
         Height          =   315
         Left            =   5880
         Picture         =   "FormCOMISIONESVEDEDORES.frx":0442
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   1380
         Width           =   375
      End
      Begin VB.Label lblcodcliente 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   120
         TabIndex        =   9
         Top             =   1380
         Width           =   855
      End
      Begin VB.Label lblnombrecliente 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   960
         TabIndex        =   8
         Top             =   1380
         Width           =   4575
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Cliente"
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
         Left            =   120
         TabIndex        =   7
         Top             =   1080
         Width           =   1575
      End
   End
   Begin VB.Frame Frame2 
      Height          =   1815
      Left            =   6480
      TabIndex        =   0
      Top             =   0
      Width           =   3615
      Begin VB.CommandButton cmdbuscar 
         Caption         =   "Buscar"
         Height          =   795
         Left            =   240
         Picture         =   "FormCOMISIONESVEDEDORES.frx":09CC
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   360
         Width           =   1035
      End
      Begin VB.CommandButton btnImprimir 
         Cancel          =   -1  'True
         Caption         =   "Imprimir"
         Height          =   795
         Left            =   1320
         Picture         =   "FormCOMISIONESVEDEDORES.frx":0FC9
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   360
         Width           =   1035
      End
      Begin VB.CommandButton btnCancelar 
         Caption         =   "Cerrar"
         Height          =   795
         Left            =   2400
         Picture         =   "FormCOMISIONESVEDEDORES.frx":2CC3
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   360
         Width           =   1050
      End
   End
   Begin MSFlexGridLib.MSFlexGrid grdsaldosclientes 
      Height          =   5655
      Left            =   0
      TabIndex        =   10
      Top             =   2280
      Width           =   10095
      _ExtentX        =   17806
      _ExtentY        =   9975
      _Version        =   393216
   End
   Begin VB.Label lblflato 
      Height          =   255
      Left            =   8400
      TabIndex        =   11
      Top             =   120
      Width           =   975
   End
End
Attribute VB_Name = "FormCOMISIONESVEDEDORES"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
