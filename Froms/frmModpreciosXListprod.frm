VERSION 5.00
Begin VB.Form frmModpreciosXListprod 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Modificar precios"
   ClientHeight    =   3945
   ClientLeft      =   8145
   ClientTop       =   2910
   ClientWidth     =   5025
   Icon            =   "frmModpreciosXListprod.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3945
   ScaleWidth      =   5025
   Begin VB.TextBox txtimpuestocaperco 
      Alignment       =   1  'Right Justify
      DataField       =   "Apellido"
      Height          =   315
      Left            =   3120
      Locked          =   -1  'True
      TabIndex        =   0
      Text            =   "0"
      Top             =   1200
      Width           =   1335
   End
   Begin VB.CommandButton Btnsalir 
      Cancel          =   -1  'True
      Caption         =   "&Salir"
      Height          =   495
      Left            =   3720
      TabIndex        =   13
      Top             =   3360
      Width           =   1215
   End
   Begin VB.CommandButton Btnconfirmar 
      Caption         =   "&Confirmar"
      Height          =   495
      Left            =   2520
      TabIndex        =   12
      Top             =   3360
      Width           =   1215
   End
   Begin VB.TextBox txtcodigo 
      BackColor       =   &H00C0E0FF&
      DataField       =   "Nombres"
      Height          =   315
      Left            =   0
      Locked          =   -1  'True
      TabIndex        =   10
      Top             =   0
      Width           =   2295
   End
   Begin VB.TextBox txtdescripcion 
      BackColor       =   &H00C0E0FF&
      DataField       =   "Apellido"
      Height          =   315
      Left            =   0
      Locked          =   -1  'True
      TabIndex        =   9
      Top             =   360
      Width           =   4935
   End
   Begin VB.PictureBox Picture1 
      BackColor       =   &H00C0FFFF&
      Height          =   1695
      Left            =   0
      ScaleHeight     =   1635
      ScaleWidth      =   4875
      TabIndex        =   1
      Top             =   1560
      Width           =   4935
      Begin VB.TextBox txtUtilidad 
         Alignment       =   1  'Right Justify
         DataField       =   "Apellido"
         Height          =   315
         Left            =   2160
         TabIndex        =   3
         Text            =   "0"
         Top             =   600
         Width           =   2295
      End
      Begin VB.TextBox txtPreciobase 
         Alignment       =   1  'Right Justify
         DataField       =   "Apellido"
         Height          =   315
         Left            =   2160
         TabIndex        =   2
         Text            =   "0"
         Top             =   240
         Width           =   2295
      End
      Begin VB.Label Label18 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
         Caption         =   "Precio Vta.:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   240
         Left            =   720
         TabIndex        =   7
         Top             =   1200
         Width           =   1215
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
         Caption         =   "Utilidad:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   240
         Left            =   1080
         TabIndex        =   6
         Top             =   600
         Width           =   885
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
         Caption         =   "Precio Base:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   240
         Left            =   600
         TabIndex        =   5
         Top             =   240
         Width           =   1350
      End
      Begin VB.Label LblprecioVTA 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   2160
         TabIndex        =   4
         Top             =   1080
         Width           =   2295
      End
   End
   Begin VB.Label lblprecioparaanterior 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   6120
      TabIndex        =   15
      Top             =   4680
      Width           =   2175
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackColor       =   &H00E0E0E0&
      Caption         =   "Impuesto:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   240
      Left            =   1920
      TabIndex        =   14
      Top             =   1200
      Width           =   1020
   End
   Begin VB.Label lbldesproveedor 
      BackColor       =   &H00C0E0FF&
      BorderStyle     =   1  'Fixed Single
      Height          =   315
      Left            =   8400
      TabIndex        =   11
      Top             =   2880
      Width           =   735
   End
   Begin VB.Label Lbltipodeproducto 
      BackColor       =   &H00C0E0FF&
      BorderStyle     =   1  'Fixed Single
      Height          =   315
      Left            =   0
      TabIndex        =   8
      Top             =   720
      Width           =   4935
   End
End
Attribute VB_Name = "frmModpreciosXListprod"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Const fmtNro = "####,##0.00"





Private Sub Btnconfirmar_Click()

If IsNumeric(Me.txtimpuestocaperco.Text) = False Then
    MsgBox "Error de datos invalidos", vbInformation, "Atencion"
    Exit Sub
End If





With frmListadoProdXprovee
    
    '.Grd.TextMatrix(.Grd.RowSel, 7) = Format(Me.txtimpuestocaperco.Text, fmtIMPORTE2)
    
    
    If CDbl(LblprecioVTA.Caption) <> CDbl(Me.lblprecioparaanterior.Caption) Then
        .Grd.TextMatrix(.Grd.RowSel, 7) = Format(lblprecioparaanterior.Caption, fmtIMPORTE2)
    End If
    
    
    .Grd.TextMatrix(.Grd.RowSel, 8) = Format(Me.txtPreciobase.Text, fmtIMPORTE2)
    .Grd.TextMatrix(.Grd.RowSel, 9) = Format(Me.txtUtilidad.Text, fmtIMPORTE2)
    .Grd.TextMatrix(.Grd.RowSel, 10) = Format(Me.LblprecioVTA.Caption, fmtIMPORTE2)
    
    .Grd.TextMatrix(.Grd.RowSel, 11) = "M"
    
    
    .Grd.TextMatrix(.Grd.RowSel, 12) = Chr(254)
    
    

End With




Unload Me




End Sub

Private Sub BtnSalir_Click()
    Unload Me
End Sub

Private Sub Form_Load()
    Call CenterWin(Me)

    Call PieDeFormulario(Me)
End Sub




Private Sub RecalcularPrecios()
    Dim nRecargo As Double
    
    If IsNumeric(Me.txtUtilidad.Text) = False Then
        txtUtilidad.Text = 0
    End If
    
    If IsNumeric(Me.txtPreciobase.Text) = False Then
        txtPreciobase.Text = 0
    End If
    
    nRecargo = 1 + (CDbl(txtUtilidad.Text) / 100)
    LblprecioVTA.Caption = (CDbl(Me.txtPreciobase.Text) * nRecargo)
End Sub


Private Sub txtimpuestocaperco_GotFocus()


    Me.txtimpuestocaperco.SelStart = 0
    Me.txtimpuestocaperco.SelLength = Len(Me.txtimpuestocaperco.Text)



End Sub

Private Sub txtimpuestocaperco_KeyPress(KeyAscii As Integer)
    
    If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then
    
    Else
        If KeyAscii = 13 Then
            KeyAscii = 0
            Me.txtPreciobase.SetFocus
        End If
        KeyAscii = 0
    End If

End Sub

Private Sub txtPreciobase_Change()
    Call RecalcularPrecios
End Sub

Private Sub txtPreciobase_GotFocus()
    txtPreciobase.SelStart = 0
    txtPreciobase.SelLength = Len(txtPreciobase.Text)

End Sub

Private Sub txtPreciobase_KeyPress(KeyAscii As Integer)
    
    If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then
    
    Else
        If KeyAscii = 13 Then
            KeyAscii = 0
            Me.txtUtilidad.SetFocus
            
            
            
            
        End If
        KeyAscii = 0
    End If

End Sub



Private Sub txtutilidad_Change()
    Call RecalcularPrecios
End Sub

Private Sub txtutilidad_GotFocus()
    Me.txtUtilidad.SelStart = 0
    Me.txtUtilidad.SelLength = Len(Me.txtUtilidad.Text)
End Sub

Private Sub txtUtilidad_KeyPress(KeyAscii As Integer)
    
    If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then
    
    Else
        If KeyAscii = 13 Then
            KeyAscii = 0
            Me.Btnconfirmar.SetFocus
        End If
        KeyAscii = 0
    End If


End Sub
