VERSION 5.00
Begin VB.Form frmOpImprecionfact 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Opciones de Impresión"
   ClientHeight    =   2430
   ClientLeft      =   6870
   ClientTop       =   3750
   ClientWidth     =   4500
   Icon            =   "frmOpImprecionfact.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2430
   ScaleWidth      =   4500
   Begin VB.CommandButton cmdnuevo 
      Caption         =   "&Confirmar"
      Height          =   375
      Left            =   1920
      TabIndex        =   0
      Top             =   1920
      Width           =   1215
   End
   Begin VB.CommandButton cmdmod 
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   3240
      TabIndex        =   2
      Top             =   1920
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Height          =   1815
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   4455
      Begin VB.TextBox txtcopias 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   1440
         TabIndex        =   6
         Text            =   "2"
         Top             =   1080
         Width           =   855
      End
      Begin VB.ComboBox cmbopciones 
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
         Left            =   1440
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   480
         Width           =   2535
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Copias :"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   240
         TabIndex        =   5
         Top             =   1080
         Width           =   765
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Opciones :"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   240
         TabIndex        =   4
         Top             =   480
         Width           =   1005
      End
   End
End
Attribute VB_Name = "frmOpImprecionfact"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub cmbopciones_KeyPress(KeyAscii As Integer)
KeyAscii = 0
End Sub

Private Sub cmdmod_Click()
OPIMPRIMIR = ""
CANTIMPRIMIR = 0
Unload frmOpImprecionfact
End Sub

Private Sub cmdnuevo_Click()
OPIMPRIMIR = ""
CANTIMPRIMIR = Int(Me.txtcopias.Text)

If Me.cmbopciones.Text = "Factura/Remito" Then
    OPIMPRIMIR = "Factura/Remito"
ElseIf Me.cmbopciones.Text = "Factura" Then
    OPIMPRIMIR = "Factura"

ElseIf Me.cmbopciones.Text = "Remito" Then
    OPIMPRIMIR = "Remito"
ElseIf Me.cmbopciones.Text = "Recibos" Then
    OPIMPRIMIR = "Recibos"
ElseIf Me.cmbopciones.Text = "Nota de Credito" Then
    OPIMPRIMIR = "Nota de Credito"
ElseIf Me.cmbopciones.Text = "Nota de Debito" Then
    OPIMPRIMIR = "Nota de Debito"
End If


Unload frmOpImprecionfact

End Sub

Private Sub Form_Load()

Call CenterWin(Me)

cmbopciones.Clear


If OPIMPRIMIR = "Recibos" Then
    Me.cmbopciones.AddItem "Recibos"
    cmbopciones.Text = "Recibos"
    Me.txtcopias.Text = 1
    
ElseIf OPIMPRIMIR = "NotasC" Then
    Me.cmbopciones.AddItem "Nota de Credito"
    cmbopciones.Text = "Nota de Credito"
ElseIf OPIMPRIMIR = "NotasDebito" Then
    Me.cmbopciones.AddItem "Nota de Debito"
    cmbopciones.Text = "Nota de Debito"
ElseIf OPIMPRIMIR = "REMITOPROVISORIO" Then
    Me.cmbopciones.AddItem "Remito"
    cmbopciones.Text = "Remito"
ElseIf OPIMPRIMIR = "FACT" Then
    If FormFac.cmbTipo.Text = "Factura/Remito" Then
        Me.cmbopciones.AddItem "Factura/Remito"
        Me.cmbopciones.AddItem "Factura"
        Me.cmbopciones.AddItem "Remito"
        cmbopciones.Text = "Factura/Remito"
    Else
        Me.cmbopciones.AddItem "Factura"
        cmbopciones.Text = "Factura"
    End If
End If

    Call PieDeFormulario(Me)
End Sub

Private Sub txtcopias_GotFocus()

    txtcopias.SelStart = 0
    txtcopias.SelLength = Len(txtcopias.Text)



End Sub

Private Sub txtcopias_KeyPress(KeyAscii As Integer)
If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then
Else
    KeyAscii = 0
End If
End Sub

Private Sub txtcopias_LostFocus()

If IsNumeric(Me.txtcopias.Text) = False Then
    MsgBox "Error de dato"
    txtcopias.SetFocus
    
End If

End Sub
