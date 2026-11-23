VERSION 5.00
Begin VB.Form frmLetrasporColumnas 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "  Letras por columnas"
   ClientHeight    =   1155
   ClientLeft      =   5340
   ClientTop       =   4275
   ClientWidth     =   5670
   Icon            =   "frmLetrasporColumnas.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1155
   ScaleWidth      =   5670
   Begin VB.Frame Frame1 
      Height          =   735
      Left            =   240
      TabIndex        =   2
      Top             =   120
      Width           =   5175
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
         Left            =   3120
         TabIndex        =   0
         Text            =   "2"
         Top             =   240
         Width           =   1095
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Cantidad de letras"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   1200
         TabIndex        =   3
         Top             =   240
         Width           =   1560
      End
   End
   Begin VB.CommandButton cmdmod 
      Cancel          =   -1  'True
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   4200
      TabIndex        =   1
      Top             =   2880
      Width           =   1215
   End
   Begin VB.Label lbldestinofrom 
      BorderStyle     =   1  'Fixed Single
      Height          =   255
      Left            =   2400
      TabIndex        =   4
      Top             =   2160
      Width           =   5535
   End
End
Attribute VB_Name = "frmLetrasporColumnas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Dim lFirstActivate As Boolean


Dim f As String
Dim i As Integer



Private Sub cmdmod_Click()

Unload Me

End Sub


Private Sub Form_Activate()

If lFirstActivate Then
    lFirstActivate = False
    
    
    If Me.lbldestinofrom.Caption = "LIST_Afiliados" Then
        
        'With frmLISTADOAfiliadosMAC
        '    Me.txtcopias.Text = .Gridcamposelegidos.TextMatrix(.Gridcamposelegidos.RowSel, 5)
        'End With
        
    ElseIf Me.lbldestinofrom.Caption = "LIST_Empresas" Then
        
        'With frmLISTADOEmpresasMAC
        '    Me.txtcopias.Text = .Gridcamposelegidos.TextMatrix(.Gridcamposelegidos.RowSel, 5)
        'End With
    
    
    End If

    
    
    
    
End If




End Sub

Private Sub Form_Load()

Call CenterWin(Me)

lFirstActivate = True



    Call PieDeFormulario(Me)
End Sub

Private Sub txtcopias_GotFocus()

With txtcopias
    .BackColor = &HC0FFC0
    .SelStart = 0
    .SelLength = Len(.Text)
End With


End Sub

Private Sub txtcopias_KeyPress(KeyAscii As Integer)


If KeyAscii = 13 Then
    
    KeyAscii = 0
    
    
    
    
    
    If Me.lbldestinofrom.Caption = "LISTClientes" Then
        With frmLISTADOClientesPropeg
            .Gridcamposelegidos.TextMatrix(.Gridcamposelegidos.RowSel, 5) = txtcopias.Text
        End With
    
    
    
    
    ElseIf lbldestinofrom.Caption = "LISTProv" Then
        With frmLISTADOProveepropeg
            .Gridcamposelegidos.TextMatrix(.Gridcamposelegidos.RowSel, 5) = txtcopias.Text
        End With
    
    
    
    
    ElseIf Me.lbldestinofrom.Caption = "LIST_Empresas" Then
        
        'With frmLISTADOEmpresasMAC
        '    .Gridcamposelegidos.TextMatrix(.Gridcamposelegidos.RowSel, 5) = txtcopias.Text
        'End With
        
        
        
    End If

    Unload Me

End If



If InStr("0123456789." & Chr(8), Chr(KeyAscii)) = 0 Then KeyAscii = 0


End Sub

Private Sub txtcopias_LostFocus()

With txtcopias
    
    .BackColor = &H80000005
    If IsNumeric(.Text) = False Then
        MsgBox "Error de dato", vbCritical, "Atencion"
        .SetFocus
        Exit Sub
    End If

End With


End Sub
