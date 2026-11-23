VERSION 5.00
Begin VB.Form frmPRECIOPRODPORCLIENTE 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Precio de producto por cliente"
   ClientHeight    =   2730
   ClientLeft      =   6270
   ClientTop       =   4050
   ClientWidth     =   6645
   Icon            =   "frmPRECIOPRODPORCLIENTE.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2730
   ScaleWidth      =   6645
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
      TabIndex        =   3
      Top             =   0
      Width           =   6615
      Begin VB.TextBox txtprecio 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   1320
         TabIndex        =   0
         Text            =   "0.00"
         Top             =   1440
         Width           =   1455
      End
      Begin VB.Label Lblcodigo 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   1320
         TabIndex        =   11
         Top             =   360
         Width           =   1815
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
         Left            =   -300
         TabIndex        =   10
         Top             =   720
         Width           =   1500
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
         Left            =   -300
         TabIndex        =   9
         Top             =   360
         Width           =   1500
      End
      Begin VB.Label Lbldetalle 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   1320
         TabIndex        =   8
         Top             =   720
         Width           =   5055
      End
      Begin VB.Label Lblunidad 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   1320
         TabIndex        =   7
         Top             =   1080
         Width           =   1815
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
         Left            =   -300
         TabIndex        =   6
         Top             =   1080
         Width           =   1500
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         Caption         =   "Precio de venta:"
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
         Left            =   360
         TabIndex        =   5
         Top             =   1440
         Width           =   900
      End
      Begin VB.Label lblID 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0"
         Height          =   285
         Left            =   4320
         TabIndex        =   4
         Top             =   1200
         Visible         =   0   'False
         Width           =   975
      End
   End
   Begin VB.CommandButton btnsalir 
      Caption         =   "&Salir"
      Height          =   495
      Left            =   5400
      TabIndex        =   2
      Top             =   2160
      Width           =   1215
   End
   Begin VB.CommandButton Btnconfirmar 
      Caption         =   "&Confirmar"
      Height          =   495
      Left            =   4080
      TabIndex        =   1
      Top             =   2160
      Width           =   1215
   End
End
Attribute VB_Name = "frmPRECIOPRODPORCLIENTE"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public newgrid As Boolean



Private Sub Btnconfirmar_Click()
Dim i As Integer



        '.TextMatrix(0, 0) = ""
        '.TextMatrix(0, 1) = ""
        '.TextMatrix(0, 2) = "" 'idproducto
        '.TextMatrix(0, 3) = "##"
        '.TextMatrix(0, 4) = "Codigo"
        '.TextMatrix(0, 5) = "Descripción"
        '.TextMatrix(0, 6) = "Precio"











With frmABMCLIENTES.Grid
    
    
    If newgrid = True Then
        For i = 1 To .Rows - 1
            If .TextMatrix(i, 4) = Me.Lblcodigo.Caption Then
                MsgBox "El producto ya esta cargado", vbInformation, "Atencion"
                Exit Sub
            End If
        Next i
        .AddItem "" & vbTab & ""
        .TextMatrix(.Rows - 1, 2) = Me.lblID.Caption
        .TextMatrix(.Rows - 1, 3) = .Rows - 1
        .TextMatrix(.Rows - 1, 4) = Me.Lblcodigo.Caption
        .TextMatrix(.Rows - 1, 5) = Me.Lbldetalle.Caption
        .TextMatrix(.Rows - 1, 6) = Format(Me.txtprecio.Text, fmtIMPORTE)
    Else
        
        
    End If

End With
Unload Me





End Sub

Private Sub btnsalir_Click()
    Unload Me
End Sub

Private Sub txtprecio_GotFocus()
    
    txtprecio.SelStart = 0
    txtprecio.SelLength = Len(txtprecio.Text)

End Sub

Private Sub txtprecio_KeyPress(KeyAscii As Integer)

If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then

ElseIf KeyAscii = vbKeyReturn Then
    Me.Btnconfirmar.SetFocus
Else
    KeyAscii = 0
End If

End Sub
