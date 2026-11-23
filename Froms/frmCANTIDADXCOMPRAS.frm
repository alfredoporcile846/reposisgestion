VERSION 5.00
Begin VB.Form frmCANTIDADXINGRESOCOMP 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cantidad"
   ClientHeight    =   3540
   ClientLeft      =   5610
   ClientTop       =   3990
   ClientWidth     =   6675
   Icon            =   "frmCANTIDADXCOMPRAS.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3540
   ScaleWidth      =   6675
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
      Height          =   2655
      Left            =   0
      TabIndex        =   6
      Top             =   0
      Width           =   6375
      Begin VB.TextBox txtbonif 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Height          =   285
         Left            =   1320
         TabIndex        =   2
         Text            =   "0"
         Top             =   1800
         Width           =   1215
      End
      Begin VB.TextBox txtdescripcion 
         BackColor       =   &H00C0FFFF&
         Height          =   285
         Left            =   1320
         TabIndex        =   0
         Top             =   720
         Width           =   4695
      End
      Begin VB.TextBox txtunitario 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Height          =   285
         Left            =   1320
         TabIndex        =   3
         Text            =   "0"
         Top             =   2160
         Width           =   1215
      End
      Begin VB.TextBox txtcantidad 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Height          =   285
         Left            =   1320
         TabIndex        =   1
         Text            =   "0"
         Top             =   1440
         Width           =   855
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Bonif:"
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
         Left            =   720
         TabIndex        =   16
         Top             =   1800
         Width           =   510
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "P. Unit.:"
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
         Left            =   480
         TabIndex        =   14
         Top             =   2160
         Width           =   720
      End
      Begin VB.Label Lblcodigo 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   1320
         TabIndex        =   13
         Top             =   360
         Width           =   2295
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
         Left            =   240
         TabIndex        =   12
         Top             =   720
         Width           =   1005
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
         Left            =   0
         TabIndex        =   11
         Top             =   360
         Width           =   1245
      End
      Begin VB.Label Lblunidad 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   1320
         TabIndex        =   10
         Top             =   1080
         Width           =   1575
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
         Left            =   240
         TabIndex        =   9
         Top             =   1080
         Width           =   1005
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
         Left            =   240
         TabIndex        =   8
         Top             =   1440
         Width           =   1005
      End
      Begin VB.Label lblID 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0"
         Height          =   285
         Left            =   3840
         TabIndex        =   7
         Top             =   360
         Visible         =   0   'False
         Width           =   975
      End
   End
   Begin VB.CommandButton btnsalir 
      Cancel          =   -1  'True
      Caption         =   "&Salir"
      Height          =   495
      Left            =   5160
      TabIndex        =   5
      Top             =   2760
      Width           =   1215
   End
   Begin VB.CommandButton Btnconfirmar 
      Caption         =   "&Confirmar"
      Height          =   495
      Left            =   3840
      TabIndex        =   4
      Top             =   2760
      Width           =   1215
   End
   Begin VB.Label lbldestino 
      BorderStyle     =   1  'Fixed Single
      Height          =   255
      Left            =   2640
      TabIndex        =   15
      Top             =   4320
      Width           =   2535
   End
End
Attribute VB_Name = "frmCANTIDADXINGRESOCOMP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Const fmtNro = "######0.00"
Dim libre As Boolean
Dim Xform As Form


Dim lFirstActivate As Boolean






Private Sub btnconfirmar_Click()


If IsNumeric(Me.txtunitario.Text) = False Then
    Exit Sub
End If

If IsNumeric(Me.txtcantidad.Text) = False Then
    Exit Sub
End If


If Me.lblDestino.Caption = "COMPCARGAMANUAL" Or lblDestino.Caption = "COMPAS" Then
    Call CARGAFORM(frmCompras)
End If





Unload Me





End Sub

Private Sub BtnSalir_Click()
Unload Me
End Sub



Private Sub Form_Activate()
    
    If lFirstActivate Then
        
        lFirstActivate = False
        
        If Me.lblDestino.Caption = "COMPCARGAMANUAL" Then
            Call CargaManual(frmCompras)
        End If

        
        
    End If
End Sub



Private Sub Form_Load()


Call CenterWin(Me)
lFirstActivate = True




    Call PieDeFormulario(Me)
End Sub

Private Sub txtbonif_GotFocus()


With txtbonif
    .SelStart = 0
    .SelLength = Len(.Text)
End With



End Sub

Private Sub txtbonif_KeyPress(KeyAscii As Integer)




If InStr("0123456789.+-," & Chr(8), Chr(KeyAscii)) = 0 Then KeyAscii = 0





End Sub

Private Sub txtbonif_LostFocus()

With txtbonif
    If IsNumeric(.Text) = False Then
        MsgBox "Error de dato"
        .SetFocus
    End If
End With


End Sub

Private Sub txtCantidad_GotFocus()
    
    'txtcantidad.SelStart = 0
    'txtcantidad.SelLength = Len(txtcantidad.Text)
    
    
With txtcantidad
    .SelStart = 0
    .SelLength = Len(.Text)
End With

    
    
    
End Sub

Private Sub txtcantidad_KeyPress(KeyAscii As Integer)

If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then

ElseIf KeyAscii = 13 Then
    KeyAscii = 0
    Me.txtunitario.SetFocus
Else
    KeyAscii = 0
End If

End Sub



Private Function CargaManual(FM As Form)



        ' .TextMatrix(0, 0) = ""
        '.TextMatrix(0, 1) = "Código"
        '.TextMatrix(0, 2) = "Cant"
        '.TextMatrix(0, 3) = "Detalle"
        '.TextMatrix(0, 4) = "Unitario"
        '.TextMatrix(0, 5) = "Bonif"
        '.TextMatrix(0, 6) = "Sub Total"
        '.TextMatrix(0, 7) = "IdLinea"


If Aux1 > 0 Then
    With FM
        If .Grd.TextMatrix(Aux1, 1) = "" Then
            libre = True
            Lblcodigo.Caption = 0
            lblid.Caption = 0
            Lblunidad.Caption = "UN"
            txtcantidad.Text = "1"
            txtunitario.Text = "0.00"
            txtbonif.Text = "0.00"
            
            
        Else
            libre = False
            lblid.Caption = .Grd.TextMatrix(Aux1, 0)
            Lblcodigo.Caption = .Grd.TextMatrix(Aux1, 1)
            
            'If Me.Lblcodigo.Caption = "0" Then
                Me.Lblunidad.Caption = "UN"
            'End If
            txtDescripcion.Text = .Grd.TextMatrix(Aux1, 3)
            txtcantidad.Text = .Grd.TextMatrix(Aux1, 2)
            txtunitario.Text = .Grd.TextMatrix(Aux1, 4)
            txtbonif.Text = .Grd.TextMatrix(Aux1, 5)
            
            
        
        End If
    End With
End If

End Function











Private Function CARGAFORM(FM As Form)

Dim i As Integer
Dim a As Double

Dim bo As Double


a = 0
i = 0
    
    If Me.lblDestino.Caption = "COMPCARGAMANUAL" Or lblDestino.Caption = "COMPAS" Then
        i = frmCompras.Nrofilalibre
    End If
    
    
    
        '.TextMatrix(0, 0) = ""
        '.TextMatrix(0, 1) = "Código"
        '.TextMatrix(0, 2) = "Cant"
        '.TextMatrix(0, 3) = "Detalle"
        '.TextMatrix(0, 4) = "Unitario"
        '.TextMatrix(0, 5) = "Bonif"
        '.TextMatrix(0, 6) = "Sub Total"
        '.TextMatrix(0, 7) = "IdLinea"

    
    
    
    


    With FM
        If libre = True Or Aux1 = 0 Then
            Aux1 = i
        End If
        If Len(Trim$(.Grd.TextMatrix(Aux1, 1))) = 0 Then
            libre = True
        End If
        .Grd.TextMatrix(Aux1, 0) = Me.lblid.Caption
        .Grd.TextMatrix(Aux1, 1) = Me.Lblcodigo.Caption
        .Grd.TextMatrix(Aux1, 2) = Me.txtcantidad.Text
        .Grd.TextMatrix(Aux1, 3) = Me.txtDescripcion.Text
        .Grd.TextMatrix(Aux1, 4) = Me.txtunitario.Text
        
        
        .Grd.TextMatrix(Aux1, 5) = Format(txtbonif.Text, fmtIMPORTE2)
        
        
        bo = CDbl(txtunitario.Text) - (CDbl(Me.txtunitario.Text) * (CDbl(Me.txtbonif.Text) / 100))
        
        
        
        .Grd.TextMatrix(Aux1, 6) = bo * CDbl(Me.txtcantidad)
        .Grd.TextMatrix(Aux1, 6) = Format(.Grd.TextMatrix(Aux1, 6), fmtNro)
    End With
    
    
    If Me.lblDestino.Caption = "COMPCARGAMANUAL" Or lblDestino.Caption = "COMPAS" Then
        Call frmCompras.SumarTotales
    End If
    
    
    Aux1 = 0

End Function
















Private Sub txtcantidad_LostFocus()

With txtcantidad
    If IsNumeric(.Text) = False Then
        MsgBox "Error de dato"
        .SetFocus
    End If
End With


End Sub

Private Sub txtdescripcion_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
    KeyAscii = 0
    Me.txtcantidad.SetFocus
End If

End Sub

Private Sub txtunitario_GotFocus()
    
With txtunitario
    .SelStart = 0
    .SelLength = Len(.Text)
End With


End Sub

Private Sub txtunitario_KeyPress(KeyAscii As Integer)

If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then

ElseIf KeyAscii = 13 Then
    KeyAscii = 0
    Me.Btnconfirmar.SetFocus

Else
    KeyAscii = 0
End If


End Sub






Public Function mostrardatosproducto(n As Long)

Dim sql As String

Dim conn As New ADODB.Connection
Set conn = New ADODB.Connection

conn.ConnectionString = Connect
conn.Open

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset


sql = " SELECT Productos.ID, Productos.Codigoart, Productos.Descripcion, Tipodeproductos.Descripcion, Productos.UnidadVta, Productos.PrecioVta " & _
      " FROM Productos INNER JOIN Tipodeproductos ON Productos.tipo = Tipodeproductos.Codigo " & _
      " WHERE  Productos.ID = " & n & "  AND  Productos.Activo = 1 "

rs.Open sql, conn, adLockOptimistic
If (rs.BOF And rs.EOF) = False Then
    
    Lblcodigo.Caption = rs.Fields("Codigoart").Value
    lblid.Caption = rs.Fields("ID").Value
    Lblunidad.Caption = rs.Fields("UnidadVta").Value
    txtDescripcion.Text = rs.Fields("Descripcion").Value
    txtcantidad.Text = "1"
    txtunitario.Text = "0.00"
    
    txtbonif.Text = "0.00"
    
    
End If

rs.Close
conn.Close



End Function


Public Function mostrardatosInsumos(n As Long)

Dim sql As String

Dim conn As New ADODB.Connection
Set conn = New ADODB.Connection

conn.ConnectionString = Connect
conn.Open

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

sql = " SELECT INSUMOS.ID, INSUMOS.CODIGO, INSUMOS.DESC, INSUMOS.UNIDADES, INSUMOS.PRECIO " & _
      " From INSUMOS WHERE   INSUMOS.ID  = " & n

rs.Open sql, conn, adLockOptimistic

If (rs.BOF And rs.EOF) = False Then
    Me.Lblcodigo.Caption = rs.Fields!Codigo
    Me.lblid.Caption = rs.Fields!Id
    Me.Lblunidad.Caption = rs.Fields!unidades
    Me.txtDescripcion.Text = rs.Fields!Desc
    txtcantidad.Text = "1"
    Me.txtunitario.Text = rs.Fields!PRECIO
    
    txtbonif.Text = "0.00"
    

End If

rs.Close
conn.Close


End Function



Public Function mostrardatosMateriaPrima(n As Long)

Dim sql As String

Dim conn As New ADODB.Connection
Set conn = New ADODB.Connection

conn.ConnectionString = Connect
conn.Open

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

sql = " SELECT MATERIASPRIMAS.ID, MATERIASPRIMAS.CODIGO, MATERIASPRIMAS.DESC, MATERIASPRIMAS.PRECIO, MATERIASPRIMAS.UNIDADES " & _
      " From MATERIASPRIMAS WHERE  MATERIASPRIMAS.ID = " & n

rs.Open sql, conn, adLockOptimistic

If (rs.BOF And rs.EOF) = False Then
    Me.Lblcodigo.Caption = rs.Fields!Codigo
    Me.lblid.Caption = rs.Fields!Id
    Me.Lblunidad.Caption = rs.Fields!unidades
    Me.txtDescripcion.Text = rs.Fields!Desc
    txtcantidad.Text = "1"
    
    txtbonif.Text = "0.00"
    
    If IsNull(rs.Fields!PRECIO) Then
        Me.txtunitario.Text = 0
    Else
        Me.txtunitario.Text = rs.Fields!PRECIO
    End If
    
    
    
    
End If

rs.Close
conn.Close

End Function









Private Sub txtunitario_LostFocus()


With txtunitario
    
    If IsNumeric(.Text) = False Then
        MsgBox "Error de dato"
        .SetFocus
    End If
End With


End Sub
