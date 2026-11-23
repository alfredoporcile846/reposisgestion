VERSION 5.00
Begin VB.Form frmINGPAGODEMASOP 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Ingreso de importe"
   ClientHeight    =   705
   ClientLeft      =   5580
   ClientTop       =   4470
   ClientWidth     =   7545
   Icon            =   "frmINGPAGODEMASOP.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   705
   ScaleWidth      =   7545
   Begin VB.CommandButton Command1 
      Cancel          =   -1  'True
      Caption         =   "Command1"
      Height          =   495
      Left            =   9480
      TabIndex        =   2
      Top             =   600
      Width           =   1215
   End
   Begin VB.TextBox txtvalortasa 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00C0FFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   5040
      TabIndex        =   0
      Text            =   "0.00"
      Top             =   240
      Width           =   2295
   End
   Begin VB.Label lblDestino 
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Label2"
      Height          =   375
      Left            =   4200
      TabIndex        =   3
      Top             =   1680
      Width           =   2415
   End
   Begin VB.Label Label1 
      Caption         =   "Ingrese Importe:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1920
      TabIndex        =   1
      Top             =   240
      Width           =   3015
   End
End
Attribute VB_Name = "frmINGPAGODEMASOP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim lFirstActivate As Boolean




Private Sub Command1_Click()

Unload Me



End Sub








Private Sub Form_Activate()
    If lFirstActivate Then
        lFirstActivate = False
        

        
    End If
End Sub





Private Sub Form_Load()
    
    Call CenterWin(Me)
    lFirstActivate = True



    Call PieDeFormulario(Me)
End Sub

Private Sub txtvalortasa_GotFocus()

txtvalortasa.SelStart = 0
txtvalortasa.SelLength = Len(txtvalortasa.Text)


End Sub

Private Sub txtvalortasa_KeyPress(KeyAscii As Integer)



If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then

ElseIf KeyAscii = 13 Then
    KeyAscii = 0
    'Me.btnconfirmar.SetFocus
    
    'If OPIMPRIMIR = "TASAFAC" Then
    '    FormFac.Lblvalortasaiibb.Caption = CDbl(Me.txtvalortasa.Text)
    'ElseIf OPIMPRIMIR = "TASANC" Then
    '    FormNOTASDECREDITOS.Lblvalortasaiibb.Caption = CDbl(Me.txtvalortasa.Text)
    'End If
    
    
    If IsNumeric(Me.txtvalortasa.Text) = False Then
        MsgBox "Error de dato no valido"
        Exit Sub
    End If

    
               ' .lblDestino.Caption = "INGPAGOManual"

    
    
    
    If Me.lbldestino.Caption = "INGDineroRC" Then
        
        With FormRECIBOS
            
            If CDbl(Me.txtvalortasa.Text) > CDbl(.ListView1.ListItems(.ListView1.SelectedItem.Index).SubItems(7)) Then
                MsgBox "No puede imputar un importe mayor al deudor del comprobante", vbInformation, "Atencion"
                Exit Sub
            Else
                .ListView1.ListItems(.ListView1.SelectedItem.Index).SubItems(8) = Format(txtvalortasa.Text, fmtIMPORTE2)
            End If
            
            
        End With
        Unload Me
        
    
    
    'INGPAGOManual
    
    
    
    
    ElseIf lbldestino.Caption = "INGPAGOManual" Then
        
        With frmordpago
        
            '.Listcompbte
        
            .Listcompbte.ListItems(.Listcompbte.SelectedItem.Index).SubItems(7) = Format(txtvalortasa.Text, fmtIMPORTE2)
        End With
        Unload Me
    
    
    
    
    
    
    Else
        
        
        
        With frmordpago
            .lblpagodemas.Caption = Format(txtvalortasa.Text, fmtIMPORTE2)
        End With
        Unload Me
    
    End If
    
    
Else
    KeyAscii = 0
End If




End Sub

Private Sub txtvalortasa_LostFocus()

If IsNumeric(Me.txtvalortasa.Text) = False Then
    MsgBox "Error de dato no valido"
    Exit Sub

End If


End Sub
