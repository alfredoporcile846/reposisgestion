VERSION 5.00
Begin VB.Form frmCANTIDADINSUMOSPORPROD 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cantidad"
   ClientHeight    =   2745
   ClientLeft      =   4605
   ClientTop       =   4785
   ClientWidth     =   6465
   Icon            =   "frmCANTIDADINSUMOSPORPROD.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2745
   ScaleWidth      =   6465
   Begin VB.CommandButton Btnconfirmar 
      Caption         =   "&Confirmar"
      Height          =   495
      Left            =   3840
      TabIndex        =   8
      Top             =   2160
      Width           =   1215
   End
   Begin VB.CommandButton btnsalir 
      Caption         =   "&Salir"
      Height          =   495
      Left            =   5160
      TabIndex        =   7
      Top             =   2160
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
      Height          =   2055
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   6375
      Begin VB.TextBox txtcantidad 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Height          =   285
         Left            =   1680
         TabIndex        =   9
         Text            =   "0"
         Top             =   1440
         Width           =   855
      End
      Begin VB.Label Lblbusidinsumo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0"
         Height          =   285
         Left            =   3000
         TabIndex        =   11
         Top             =   1440
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Cantidad:"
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
         TabIndex        =   10
         Top             =   1440
         Width           =   1000
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Unidad:"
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
         TabIndex        =   6
         Top             =   1080
         Width           =   1000
      End
      Begin VB.Label Lblunidad 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   1680
         TabIndex        =   5
         Top             =   1080
         Width           =   2415
      End
      Begin VB.Label Lbldetalle 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   1680
         TabIndex        =   4
         Top             =   720
         Width           =   4335
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Codigo:"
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
         TabIndex        =   3
         Top             =   360
         Width           =   1000
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Detalle:"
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
         TabIndex        =   2
         Top             =   720
         Width           =   1000
      End
      Begin VB.Label Lblcodigo 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   1680
         TabIndex        =   1
         Top             =   360
         Width           =   2295
      End
   End
End
Attribute VB_Name = "frmCANTIDADINSUMOSPORPROD"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private Sub btnconfirmar_Click()
Dim i As Integer

'.TextMatrix(0, 0) = ""
'.TextMatrix(0, 1) = "" 'idproducto
'.TextMatrix(0, 2) = "" 'idinsumo
'.TextMatrix(0, 3) = "##"
'.TextMatrix(0, 4) = "Cod. de Insumo"
'.TextMatrix(0, 5) = "Descripción"
'.TextMatrix(0, 6) = "Cant."
'.TextMatrix(0, 7) = "Unidad"


If IsNumeric(Me.txtcantidad.Text) = False Then
    Exit Sub
End If

For i = 0 To frmINSUMOSPORPRODUCTOS.Grid.Rows - 1
    If Me.Lblcodigo.Caption = frmINSUMOSPORPRODUCTOS.Grid.TextMatrix(i, 4) Then
        frmINSUMOSPORPRODUCTOS.Grid.TextMatrix(i, 6) = Me.txtcantidad.Text
        Unload Me
        Exit Sub
    End If
Next i





With frmINSUMOSPORPRODUCTOS.Grid
    .AddItem "" & vbTab & ""
    .TextMatrix(.Rows - 1, 0) = ""
    .TextMatrix(.Rows - 1, 1) = ""
    .TextMatrix(.Rows - 1, 2) = Me.Lblbusidinsumo.Caption
    .TextMatrix(.Rows - 1, 3) = .Rows - 1
    .TextMatrix(.Rows - 1, 4) = Me.Lblcodigo.Caption
    .TextMatrix(.Rows - 1, 5) = Me.Lbldetalle.Caption
    .TextMatrix(.Rows - 1, 6) = Me.txtcantidad.Text
    .TextMatrix(.Rows - 1, 7) = Me.Lblunidad.Caption
End With


Unload Me



End Sub

Private Sub btnsalir_Click()
Unload Me
End Sub



Private Sub txtCantidad_GotFocus()
    txtcantidad.SelStart = 0
    txtcantidad.SelLength = Len(txtcantidad.Text)
End Sub

Private Sub txtcantidad_KeyPress(KeyAscii As Integer)

If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then
Else
    KeyAscii = 0
End If

End Sub
