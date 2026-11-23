VERSION 5.00
Begin VB.Form Formdescuentototalfac 
   BorderStyle     =   0  'None
   Caption         =   "Descuento al total"
   ClientHeight    =   1860
   ClientLeft      =   13485
   ClientTop       =   8220
   ClientWidth     =   4905
   ControlBox      =   0   'False
   Icon            =   "Formdescuentototalfac.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1860
   ScaleWidth      =   4905
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      Height          =   1695
      Left            =   0
      TabIndex        =   3
      Top             =   0
      Width           =   3135
      Begin VB.TextBox txtcantidad 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   120
         TabIndex        =   0
         Text            =   "0.00"
         Top             =   1200
         Width           =   1215
      End
      Begin VB.OptionButton Optporcentual 
         Caption         =   "Descuento porcentual al total"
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
         TabIndex        =   5
         Top             =   600
         Value           =   -1  'True
         Visible         =   0   'False
         Width           =   2895
      End
      Begin VB.OptionButton Optnumerico 
         Caption         =   "Descuento numerico al total"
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
         TabIndex        =   4
         Top             =   240
         Visible         =   0   'False
         Width           =   2775
      End
      Begin VB.Label Label1 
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
         Left            =   120
         TabIndex        =   6
         Top             =   960
         Visible         =   0   'False
         Width           =   825
      End
   End
   Begin VB.CommandButton btnquit 
      Cancel          =   -1  'True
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
      Height          =   600
      Left            =   7200
      Picture         =   "Formdescuentototalfac.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   600
      Width           =   1170
   End
   Begin VB.CommandButton btnguardar 
      Caption         =   "Guardar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   600
      Left            =   3600
      Picture         =   "Formdescuentototalfac.frx":058C
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   240
      Width           =   1170
   End
   Begin VB.Line Line1 
      X1              =   0
      X2              =   5040
      Y1              =   1800
      Y2              =   1800
   End
End
Attribute VB_Name = "Formdescuentototalfac"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub btnGuardar_Click()


Dim DBX1 As Double
Dim DBXIVA1 As Double


If IsNumeric(Me.txtcantidad.Text) = False Then
    MsgBox "Error", vbCritical, "Atencion"
    Exit Sub
End If


If OPIMPRIMIR = "DESFCTURAALTOTAL" Then
    With FormFac
        
        
        
        'If Optporcentual.Value = True Then
            
            
            'If .ComboIva.Text = "1 - Inscripto" Then
            '    .lblDescuento.Caption = ((CDbl(.lblSubTotal1.Caption) * CDbl(Me.txtcantidad.Text)) / 100)
            'Else
                
            '    If CDbl(.lblIva105.Caption) > 0 Then
            '        DBXIVA1 = 1.105
            '    Else
            '        DBXIVA1 = 1.21
            '    End If
                
            '    DBX1 = CDbl(.lblSubTotal1.Caption) / DBXIVA1
            '    .lblDescuento.Caption = ((DBX1 * CDbl(Me.txtcantidad.Text)) / 100)
            'End If
        
        'Else
        '    .lblDescuento.Caption = CDbl(Me.txtcantidad.Text)
        'End If
        
        
        
        
        Call .SumarTotales
    End With

ElseIf OPIMPRIMIR = "NOTADECREDITOBUSQ" Then
    
    With FormNOTASDECREDITOS
        If Optporcentual.Value = True Then
            .lblDescuento.Caption = ((CDbl(.lblSubTotal1.Caption) * CDbl(Me.txtcantidad.Text)) / 100)
        Else
            .lblDescuento.Caption = CDbl(Me.txtcantidad.Text)
        End If
        Call .SumarTotales
    End With



End If


Me.Visible = False




'Unload Me

End Sub

Private Sub btnquit_Click()



Me.Visible = False

End Sub

Private Sub Form_Load()
    Call CenterWin(Me)
    Call PieDeFormulario(Me)
End Sub

Private Sub txtCantidad_GotFocus()

txtcantidad.SelStart = 0
txtcantidad.SelLength = Len(txtcantidad.Text)



End Sub

Private Sub txtcantidad_KeyPress(KeyAscii As Integer)
If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then
    ElseIf KeyAscii = 13 Then
        btnGuardar.SetFocus
    Else
        KeyAscii = 0
End If
End Sub
