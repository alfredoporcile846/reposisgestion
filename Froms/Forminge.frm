VERSION 5.00
Begin VB.Form FormIngEfe 
   Appearance      =   0  'Flat
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Ingreso de Efectivo"
   ClientHeight    =   2025
   ClientLeft      =   5250
   ClientTop       =   4260
   ClientWidth     =   4785
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   8.25
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   ForeColor       =   &H80000008&
   Icon            =   "Forminge.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   2025
   ScaleWidth      =   4785
   Begin VB.TextBox txtImporte 
      Height          =   285
      Left            =   2160
      TabIndex        =   2
      Top             =   360
      Width           =   1935
   End
   Begin VB.CommandButton btnCancelar 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Cancel          =   -1  'True
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   3480
      TabIndex        =   1
      Top             =   1440
      Width           =   1095
   End
   Begin VB.CommandButton btnOk 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Aceptar"
      Default         =   -1  'True
      Height          =   375
      Left            =   2160
      TabIndex        =   0
      Top             =   1440
      Width           =   1095
   End
   Begin VB.Label lbldestinoop 
      BorderStyle     =   1  'Fixed Single
      Height          =   255
      Left            =   720
      TabIndex        =   4
      Top             =   4200
      Width           =   3015
   End
   Begin VB.Label Label2 
      Appearance      =   0  'Flat
      Caption         =   "Importe a depositar"
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   360
      TabIndex        =   3
      Top             =   360
      Width           =   1695
   End
End
Attribute VB_Name = "FormIngEfe"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim lFirstActivate As Boolean



Private Sub btncancelar_Click()
    Unload Me
End Sub

Private Sub btnOk_Click()
Dim Importe As Currency

If CCur(txtImporte.Text) = 0 Then
    MsgBox "Ingrese un valor", vbInformation, "Aviso"
Else
    If lbldestinoop.Caption = "extraccion" Then
        With frmBcoExtracciones
            
            .gridcheques.Rows = .gridcheques.Rows + 1
            .gridcheques.Row = frmBcoExtracciones.gridcheques.Rows - 1
            .gridcheques.Col = 1
            .gridcheques.Text = "Efectivo"
            .gridcheques.Col = 2
            .gridcheques.Text = Format(Date, "dd/mm/yyyy")
            .gridcheques.Col = 4
            .gridcheques.ColAlignment(4) = 7
            .gridcheques.Text = Format(txtImporte.Text, fmtIMPORTE2)
            .gridcheques.Col = 4
            .gridcheques.ColAlignment(4) = 7
            'Importe = CCur(txtImporte.Text)
            '.EtiEfectivo.Caption = Format(CCur(.EtiEfectivo.Caption) + Importe, fmtimporte2)
            '.EtiTot.Caption = Format(CCur(.EtiTot.Caption) + Importe, fmtimporte2)
            '.EtiTotDep.Caption = Format(CCur(.EtiTotDep.Caption) + Importe, fmtimporte2)
        End With
    
    
    
    ElseIf lbldestinoop.Caption = "DEPO" Then
        
        With frmdepositos
            .gridcheques.Rows = .gridcheques.Rows + 1
            .gridcheques.Row = frmdepositos.gridcheques.Rows - 1
            .gridcheques.Col = 1
            .gridcheques.Text = "Efectivo"
            .gridcheques.Col = 2
            .gridcheques.Text = Format(Date, "dd/mm/yyyy")
            .gridcheques.Col = 4
            .gridcheques.ColAlignment(4) = 7
            .gridcheques.Text = Format(txtImporte.Text, fmtIMPORTE2)
            .gridcheques.Col = 4
            .gridcheques.ColAlignment(4) = 7
            'Importe = CCur(txtImporte.Text)
            '.EtiEfectivo.Caption = Format(CCur(.EtiEfectivo.Caption) + Importe, fmtimporte2)
            '.EtiTot.Caption = Format(CCur(.EtiTot.Caption) + Importe, fmtimporte2)
            '.EtiTotDep.Caption = Format(CCur(.EtiTotDep.Caption) + Importe, fmtimporte2)
        End With
    
    End If

End If
Unload Me





End Sub

Private Sub Form_Activate()
    'txtImporte.Text = Format(0, fmtimporte2)
    
    
    
    
    
    
    
    txtImporte.SetFocus
    txtImporte.SelStart = 0
    txtImporte.SelLength = 10

    
    If Me.lbldestinoop.Caption = "extraccion" Then
    
        Label2.Caption = "Importe extraccion"
    
    Else
        Label2.Caption = "Importe a depositar"
    
    End If



End Sub

Private Sub Form_Load()
    
    Call CenterWin(Me)

    If lFirstActivate Then
        lFirstActivate = False
    
    End If


    Call PieDeFormulario(Me)
End Sub
