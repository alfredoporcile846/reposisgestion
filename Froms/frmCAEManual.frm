VERSION 5.00
Begin VB.Form frmCAEManual 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Autorización manual de comprobante"
   ClientHeight    =   1425
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   5565
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1425
   ScaleWidth      =   5565
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   4080
      TabIndex        =   3
      Top             =   840
      Width           =   1215
   End
   Begin VB.CommandButton cmdAceptar 
      Caption         =   "Grabar"
      Height          =   375
      Left            =   4080
      TabIndex        =   2
      Top             =   360
      Width           =   1215
   End
   Begin VB.TextBox txtFechaVto 
      Height          =   315
      Left            =   600
      TabIndex        =   1
      Text            =   "txtFechaVto"
      Top             =   960
      Width           =   1575
   End
   Begin VB.TextBox txtCAE 
      Height          =   315
      Left            =   600
      TabIndex        =   0
      Text            =   "txtCAE"
      Top             =   360
      Width           =   2895
   End
   Begin VB.Label Label1 
      Caption         =   "Ingrese fecha vencimiento de CAE"
      Height          =   255
      Left            =   600
      TabIndex        =   5
      Top             =   720
      Width           =   3135
   End
   Begin VB.Label Label 
      Caption         =   "Ingrese numero de CAE"
      Height          =   255
      Left            =   600
      TabIndex        =   4
      Top             =   120
      Width           =   2415
   End
End
Attribute VB_Name = "frmCAEManual"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Option Explicit

' Datos que devolverá el formulario.
Public CAEIngresado As String
Public FechaVencimientoIngresada As Date
Public Aceptado As Boolean

Private Sub Form_Load()

    Aceptado = False
    CAEIngresado = ""
    
    txtCAE.Text = ""
    txtFechaVto.Text = ""

End Sub

Private Sub cmdAceptar_Click()

    Dim fecha As Date

    ' Validar CAE.
    If Trim$(txtCAE.Text) = "" Then
        MsgBox "Ingrese el CAE.", vbExclamation
        txtCAE.SetFocus
        Exit Sub
    End If

    If Not Trim$(txtCAE.Text) Like String$(14, "#") Then
        MsgBox "El CAE debe tener exactamente 14 dígitos.", vbExclamation
        txtCAE.SetFocus
        Exit Sub
    End If

    ' Validar fecha de vencimiento.
    If Trim$(txtFechaVto.Text) = "" Then
        MsgBox "Ingrese la fecha de vencimiento del CAE.", vbExclamation
        txtFechaVto.SetFocus
        Exit Sub
    End If

    If Not IsDate(txtFechaVto.Text) Then
        MsgBox "La fecha ingresada no es válida.", vbExclamation
        txtFechaVto.SetFocus
        Exit Sub
    End If

    fecha = CDate(txtFechaVto.Text)

    ' Devolver los datos al formulario que lo llamó.
    CAEIngresado = Trim$(txtCAE.Text)
    FechaVencimientoIngresada = fecha
    Aceptado = True

    Me.Hide

End Sub

Private Sub cmdCancelar_Click()

    Aceptado = False
    Me.Hide

End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)

    ' Si el usuario cierra con la X, se cancela.
    Aceptado = False

End Sub

Private Sub txtFechaVto_KeyPress(KeyAscii As Integer)
    KeyAscii = fmtFecha(txtFechaVto, KeyAscii)
End Sub
