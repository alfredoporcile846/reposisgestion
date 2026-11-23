VERSION 5.00
Begin VB.Form frmTRANSPORTEPORFACTURA 
   BorderStyle     =   0  'None
   Caption         =   "Transporte"
   ClientHeight    =   2625
   ClientLeft      =   6270
   ClientTop       =   3600
   ClientWidth     =   4200
   Icon            =   "frmTRANSPORTEPORFACTURA.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2625
   ScaleWidth      =   4200
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton Btnconfirmar 
      Caption         =   "&Aceptar"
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
      Left            =   2760
      TabIndex        =   0
      Top             =   1800
      Width           =   1215
   End
   Begin VB.Frame Frame2 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2535
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   4095
      Begin VB.CommandButton btnquitarchofer 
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
         Height          =   300
         Left            =   3120
         Picture         =   "frmTRANSPORTEPORFACTURA.frx":0442
         TabIndex        =   14
         Top             =   960
         Width           =   855
      End
      Begin VB.CommandButton btnaddchofer 
         Caption         =   "Agregar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   2280
         Picture         =   "frmTRANSPORTEPORFACTURA.frx":070E
         TabIndex        =   13
         Top             =   960
         Width           =   855
      End
      Begin VB.CommandButton btnquitartransporte 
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
         Height          =   300
         Left            =   3120
         Picture         =   "frmTRANSPORTEPORFACTURA.frx":09DA
         TabIndex        =   12
         Top             =   240
         Width           =   855
      End
      Begin VB.CommandButton btnaddtranporte 
         Caption         =   "Agregar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   2280
         Picture         =   "frmTRANSPORTEPORFACTURA.frx":0CA6
         TabIndex        =   11
         Top             =   240
         Width           =   855
      End
      Begin VB.TextBox txtpatente 
         BackColor       =   &H00C0FFFF&
         Height          =   315
         Left            =   120
         TabIndex        =   10
         Top             =   2040
         Width           =   1215
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Patente:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   120
         TabIndex        =   9
         Top             =   1680
         Width           =   1035
      End
      Begin VB.Label lblnombchofer 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   720
         TabIndex        =   8
         Top             =   1320
         Width           =   3255
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Chofer:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   120
         TabIndex        =   7
         Top             =   960
         Width           =   900
      End
      Begin VB.Label lblcodchofer 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   120
         TabIndex        =   6
         Top             =   1320
         Width           =   615
      End
      Begin VB.Label lblnombtransporte 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   720
         TabIndex        =   5
         Top             =   600
         Width           =   3255
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Transporte:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   120
         TabIndex        =   4
         Top             =   240
         Width           =   1395
      End
      Begin VB.Label Lblcodtransporte 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   120
         TabIndex        =   3
         Top             =   600
         Width           =   615
      End
   End
   Begin VB.CommandButton btnsalir 
      Caption         =   "&Salir"
      Height          =   495
      Left            =   1680
      TabIndex        =   1
      Top             =   3000
      Width           =   1215
   End
End
Attribute VB_Name = "frmTRANSPORTEPORFACTURA"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub lbltipo_Click()

End Sub

Private Sub btnaddchofer_Click()

OPBusqueda = "CHOFERXFACTURA"
frmAMBChoferes.Show vbModal
OPBusqueda = ""




End Sub


Private Sub btnaddtranporte_Click()

OPBusqueda = "TRANSPORTEXFACTURA"
frmTransportes.Show vbModal
OPBusqueda = ""


End Sub



Private Sub btnconfirmar_Click()

Me.Visible = False


'Unload Me



End Sub

Private Sub btnquitarchofer_Click()

Me.lblcodchofer.Caption = ""

Me.lblnombchofer.Caption = ""


End Sub

Private Sub btnquitartransporte_Click()

Me.Lblcodtransporte.Caption = ""
Me.lblnombtransporte.Caption = ""

End Sub

Private Sub btnSalir_Click()

Me.Visible = False

'Unload Me
End Sub


Private Sub Command2_Click()

End Sub

Private Sub Form_Load()

CenterWin Me


    Call PieDeFormulario(Me)
End Sub




Private Sub txtpatente_KeyPress(KeyAscii As Integer)

Dim f As String
f = UCase(Chr(KeyAscii))
KeyAscii = Asc(f)

If KeyAscii = 13 Then
    KeyAscii = 0
    Me.Btnconfirmar.SetFocus
End If



End Sub
