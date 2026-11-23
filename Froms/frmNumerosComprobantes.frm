VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmNumerosComprobantes 
   Appearance      =   0  'Flat
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Numeracion de Comprobantes"
   ClientHeight    =   5745
   ClientLeft      =   5310
   ClientTop       =   3045
   ClientWidth     =   8775
   ForeColor       =   &H80000008&
   Icon            =   "frmNumerosComprobantes.frx":0000
   LinkTopic       =   "Form1"
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   5745
   ScaleWidth      =   8775
   Begin VB.TextBox txtnrosuc 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   0  'None
      Height          =   315
      Left            =   4320
      TabIndex        =   8
      Top             =   240
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.TextBox txtcomienzonro 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   0  'None
      Height          =   315
      Left            =   3360
      TabIndex        =   7
      Top             =   240
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.CommandButton btnCancelar 
      Cancel          =   -1  'True
      Caption         =   "Cerrar"
      Height          =   600
      Left            =   7680
      Picture         =   "frmNumerosComprobantes.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   4440
      Width           =   870
   End
   Begin VB.CommandButton btnModificacion 
      Caption         =   "Modificar"
      Height          =   600
      Left            =   5760
      Picture         =   "frmNumerosComprobantes.frx":0454
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   4440
      Width           =   810
   End
   Begin VB.CommandButton btnGuardar 
      Caption         =   "Guardar"
      Enabled         =   0   'False
      Height          =   600
      Left            =   6720
      Picture         =   "frmNumerosComprobantes.frx":059E
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   4440
      Width           =   870
   End
   Begin VB.TextBox txtNro 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   0  'None
      Height          =   315
      Left            =   5400
      TabIndex        =   0
      Top             =   240
      Visible         =   0   'False
      Width           =   1215
   End
   Begin MSFlexGridLib.MSFlexGrid Grd 
      Height          =   3615
      Left            =   120
      TabIndex        =   1
      Top             =   720
      Width           =   8415
      _ExtentX        =   14843
      _ExtentY        =   6376
      _Version        =   393216
      Rows            =   10
      RowHeightMin    =   315
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label lblflato 
      Height          =   375
      Left            =   120
      TabIndex        =   6
      Top             =   4800
      Width           =   1095
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      Caption         =   "Número de comprobante actual"
      Height          =   195
      Left            =   120
      TabIndex        =   5
      Top             =   120
      Width           =   2235
   End
End
Attribute VB_Name = "frmNumerosComprobantes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Dim STSQL As String

Dim lFirstActivate As Boolean
Dim cancelar As Boolean

Dim nLinea As Long


Dim conn As New ADODB.Connection


Dim nlineagrid As Long












Private Sub btnCancelar_Click()
    If cancelar Then
        EnableEdit False
        'btnGuardar.Enabled = False
    Else
        Unload Me
    End If
End Sub

Private Sub btnGuardar_Click()
    
    Call EnableEdit(False, True)

End Sub

Private Sub btnModificacion_Click()
   Call EnableEdit(True)
    'btnGuardar.Enabled = True
End Sub

Private Sub Form_Activate()
    If lFirstActivate Then
        lFirstActivate = False
    End If
End Sub

Private Sub Form_Load()
    
    
CenterWin Me
lFirstActivate = True
Set conn = New ADODB.Connection

If Principal.lblflato.BorderStyle = 0 Then
    conn.ConnectionString = Connect
Else
    conn.ConnectionString = ConnectPRUEBA
End If
conn.Open


nLinea = 1

Call LoadGrid
Call GrdSelectLinea(Grd, nLinea)


    Call PieDeFormulario(Me)
End Sub

Private Sub LoadGrid()


Dim nLinea As Long

Dim rsComp As New ADODB.Recordset
Set rsComp = New ADODB.Recordset

If Me.lblflato.BorderStyle = 0 Then

STSQL = " SELECT    Nrofact.ID , Nrofact.Tipo, Nrofact.Sucursal, Nrofact.Compbte, Nrofact.NroFact, Nrofact.Flato , NroFactComienzo " & _
        " From Nrofact where Nrofact.Flato = 0  ORDER BY Nrofact.Compbte "

Else

STSQL = " SELECT    Nrofact.ID , Nrofact.Tipo, Nrofact.Sucursal, Nrofact.Compbte, Nrofact.NroFact, Nrofact.Flato , NroFactComienzo " & _
        " From Nrofact where Nrofact.Flato = 1  ORDER BY Nrofact.Compbte "

End If

rsComp.Open STSQL, conn, adOpenDynamic, adLockOptimistic


With Grd
    .Clear
    .Cols = 7
    .Rows = 10
    
    .ColWidth(0) = 500
    .ColWidth(1) = 3700
    .ColWidth(2) = 800
    .ColWidth(3) = 1100
    .ColWidth(4) = 0
    .ColWidth(5) = 0
    .ColWidth(6) = 1100
    
    .TextMatrix(0, 0) = "#"
    .TextMatrix(0, 1) = "Comprobante"
    .TextMatrix(0, 2) = "Punto"
    .TextMatrix(0, 3) = "N°"
    .TextMatrix(0, 6) = "comienzo"
    
    If (rsComp.BOF And rsComp.EOF) = False Then
        nLinea = 1
        rsComp.MoveFirst
        While Not rsComp.EOF
            If .Rows >= nLinea Then
                .Rows = .Rows + 10
                DoEvents
            End If
            
            .TextMatrix(nLinea, 1) = rsComp!Compbte
            .TextMatrix(nLinea, 2) = Format(rsComp!Sucursal, "0000")
            .TextMatrix(nLinea, 3) = Format(rsComp!Nrofact, "00000000")
            .TextMatrix(nLinea, 4) = rsComp!Tipo
            .TextMatrix(nLinea, 5) = rsComp!Id
            .TextMatrix(nLinea, 6) = IIf(IsNull(rsComp!NroFactComienzo), 0, rsComp!NroFactComienzo)
            
            .TextMatrix(nLinea, 6) = Format(.TextMatrix(nLinea, 6), "00000000")
            
            nLinea = nLinea + 1
            rsComp.MoveNext
        Wend
        .Rows = nLinea
    End If
End With

rsComp.Close

End Sub

Private Sub Form_Unload(Cancel As Integer)
    On Error Resume Next
    conn.Close
    

End Sub

Private Sub Grd_Click()
    
    
    If nLinea > 0 Then
        GrdSelectLinea Grd, nLinea, False
    End If
    nLinea = Grd.Row
    GrdSelectLinea Grd, nLinea

    
    'nlineagrid = Grd.Row
    'Call EditarLinea(True)

End Sub

Private Sub EnableEdit(lEdit As Boolean, Optional lSave As Boolean = False)
        
    cancelar = lEdit
    btnGuardar.Enabled = lEdit
    
    
    Grd.Row = nLinea
    
    Grd.Col = 2
    With Me.txtNroSuc
        .Top = Grd.Top + Grd.CellTop
        .Left = Grd.CellLeft + Grd.Left
        .Width = Grd.CellWidth
        .Height = Grd.CellHeight
    End With
    
    
    Grd.Col = 3
    With Me.txtNro
        .Top = Grd.Top + Grd.CellTop
        .Left = Grd.CellLeft + Grd.Left
        .Width = Grd.CellWidth
        .Height = Grd.CellHeight
    End With
    
    
    Grd.Col = 6
    With Me.txtcomienzonro
        .Top = Grd.Top + Grd.CellTop
        .Left = Grd.CellLeft + Grd.Left
        .Width = Grd.CellWidth
        .Height = Grd.CellHeight
    End With
    
    
    If lEdit Then
        
        With Me.txtNroSuc
            Me.Grd.Col = 2
            
            .Text = Val(Grd.Text)
            .SelStart = 0
            .SelLength = Len(.Text)
        End With
        
        
        With Me.txtNro
            Me.Grd.Col = 3
            .Text = Val(Grd.Text)
            .SelStart = 0
            .SelLength = Len(.Text)
        End With
        
        
        With Me.txtcomienzonro
            Me.Grd.Col = 6
            
            .Text = Val(Grd.Text)
            .SelStart = 0
            .SelLength = Len(.Text)
        End With
        
        
    
    
    
    
    Else
        
        If lSave Then
            
            If IsNumeric(Me.txtcomienzonro.Text) = False Then
                txtcomienzonro.Text = 0
            End If
            
            If IsNumeric(Me.txtNroSuc.Text) = False Then
                txtNroSuc.Text = 0
            End If
            
            If IsNumeric(Me.txtNro.Text) = False Then
                txtNro.Text = 0
            End If
            
            
            
            
            STSQL = " UPDATE Nrofact SET Nrofact.NroFact = " & CLng(txtNro.Text) & " , Nrofact.NroFactComienzo =  " & CLng(Me.txtcomienzonro.Text) & " , Nrofact.Sucursal = " & CLng(Me.txtNroSuc.Text) & "" & _
                    " WHERE  Nrofact.ID = " & CLng(Grd.TextMatrix(nLinea, 5))

            
            
            
            conn.Execute STSQL
            
            
            Grd.Col = 2
            Grd.Text = Format(txtNroSuc.Text, "0000")
            
            Grd.Col = 3
            Grd.Text = Format(txtNro.Text, "00000000")
            
            Grd.Col = 6
            Grd.Text = Format(Me.txtcomienzonro.Text, "00000000")
            
            
            
        End If
    End If
        
        
        
        
    txtNroSuc.Visible = lEdit
    
    
    txtNro.Visible = lEdit
    txtcomienzonro.Visible = lEdit
        
        
        
        
        
End Sub

Private Sub lblflato_Click()

nLinea = 1


If lblflato.BorderStyle = 0 Then
    lblflato.BorderStyle = 1
    Me.BackColor = &H80&
    Call LoadGrid
    Call GrdSelectLinea(Grd, nLinea)
Else
    lblflato.BorderStyle = 0
    Me.BackColor = &H8000000F
    Call LoadGrid
    Call GrdSelectLinea(Grd, nLinea)
End If


End Sub








Private Sub SetPositionAndValue(Obj As Object, nLinea As Long, nCol As Long)
Dim OldRow As Long
Dim OldCol As Long

    With Me.Grd
        OldCol = .Col
        OldRow = .Row
        
        .Row = nLinea
        .Col = nCol
        
        Obj.Top = .CellTop + .Top
        Obj.Left = .CellLeft + .Left
        Obj.Width = .CellWidth
        Obj.Text = .Text
        
        .Row = OldRow
        .Col = OldCol
    End With
End Sub





Private Sub EditarLinea(lEdit As Boolean)
Dim toplinea As Integer

    toplinea = 8
    
    
    'If nLineaGrid > toplinea Then
     '    MsgBox "Solo se pueden ingresar" & toplinea & "Itemns por factura", vbOKOnly + vbInformation, KATENCION
     '   nLineaGrid = toplinea
    'End If
    
    
    With Me.Grd
        
        If lEdit Then
            SetPositionAndValue Me.txtNroSuc, nlineagrid, 2
            SetPositionAndValue Me.txtNro, nlineagrid, 3
            SetPositionAndValue Me.txtcomienzonro, nlineagrid, 6
            
        Else
            .TextMatrix(nlineagrid, 2) = Me.txtNroSuc.Text
            .TextMatrix(nlineagrid, 3) = Me.txtNro.Text
            .TextMatrix(nlineagrid, 6) = Me.txtcomienzonro.Text
        End If
    End With
    
    Me.txtNroSuc.Visible = lEdit
    Me.txtNro.Visible = lEdit
    Me.txtcomienzonro.Visible = lEdit
    
    'If lEdit And lInEdit Then
    '    txtfecha.SetFocus
    'End If

End Sub






Private Sub txtcomienzonro_KeyPress(KeyAscii As Integer)

If InStr("0123456789" & Chr(8), Chr(KeyAscii)) = 0 Then KeyAscii = 0


End Sub

Private Sub txtcomienzonro_LostFocus()

If IsNumeric(Me.txtcomienzonro.Text) = False Then
    MsgBox "Error de dato"
    txtcomienzonro.SetFocus
    
End If







End Sub

Private Sub txtNro_KeyPress(KeyAscii As Integer)


If InStr("0123456789" & Chr(8), Chr(KeyAscii)) = 0 Then KeyAscii = 0



End Sub

Private Sub txtNro_LostFocus()


If IsNumeric(txtNro.Text) = False Then
    MsgBox "Error de dato"
    txtNro.SetFocus
End If



End Sub

Private Sub txtNroSuc_KeyPress(KeyAscii As Integer)

If InStr("0123456789" & Chr(8), Chr(KeyAscii)) = 0 Then KeyAscii = 0


End Sub

Private Sub txtNroSuc_LostFocus()

If IsNumeric(txtNroSuc.Text) = False Then
    MsgBox "Error de dato"
    txtNroSuc.SetFocus
    
End If



End Sub



Private Sub lblflato_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
lblflato.Caption = "*"
End Sub




Private Sub Form_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
lblflato.Caption = ""
End Sub

