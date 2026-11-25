VERSION 5.00
Begin VB.Form frmDETALLEDEITEMFACTCAPERCO 
   Caption         =   "Cantidad"
   ClientHeight    =   4200
   ClientLeft      =   6225
   ClientTop       =   3345
   ClientWidth     =   7680
   Icon            =   "frmDETALLEDEITEMFACTCAPERCO.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   4200
   ScaleWidth      =   7680
   Begin VB.TextBox txtunidfact 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00C0FFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   5460
      TabIndex        =   23
      Text            =   "0"
      Top             =   5040
      Width           =   1095
   End
   Begin VB.TextBox txtimpuestocaperco 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00C0FFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   2700
      TabIndex        =   21
      Text            =   "0"
      Top             =   5760
      Width           =   1095
   End
   Begin VB.CommandButton btnsalir 
      Cancel          =   -1  'True
      Caption         =   "&Salir"
      Height          =   495
      Left            =   6360
      TabIndex        =   2
      Top             =   3600
      Width           =   1215
   End
   Begin VB.CommandButton Btnconfirmar 
      Caption         =   "&Confirmar"
      Height          =   495
      Left            =   5040
      TabIndex        =   1
      Top             =   3600
      Width           =   1215
   End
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
      Height          =   3495
      Left            =   120
      TabIndex        =   3
      Top             =   0
      Width           =   7455
      Begin VB.CheckBox CheckDescXPack 
         Caption         =   "Aplica descuento de venta producto en pack"
         Height          =   255
         Left            =   1560
         TabIndex        =   33
         Top             =   1200
         Width           =   4815
      End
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
         Left            =   1560
         TabIndex        =   7
         Text            =   "0.00"
         Top             =   2280
         Width           =   2055
      End
      Begin VB.TextBox txtdes 
         BackColor       =   &H00C0FFFF&
         Height          =   315
         Left            =   1560
         TabIndex        =   6
         Top             =   720
         Width           =   5175
      End
      Begin VB.TextBox txtcantidad 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1560
         TabIndex        =   0
         Text            =   "0"
         Top             =   1920
         Width           =   1095
      End
      Begin VB.TextBox txtdescuento 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   390
         Left            =   4440
         TabIndex        =   5
         Text            =   "0.00"
         Top             =   2280
         Width           =   1335
      End
      Begin VB.ComboBox cmbiva 
         BackColor       =   &H00C0FFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         ItemData        =   "frmDETALLEDEITEMFACTCAPERCO.frx":0442
         Left            =   1560
         List            =   "frmDETALLEDEITEMFACTCAPERCO.frx":0444
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   1560
         Width           =   1095
      End
      Begin VB.Label Label15 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Sub rubro:"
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
         Left            =   8400
         TabIndex        =   30
         Top             =   1200
         Width           =   900
      End
      Begin VB.Label Label14 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   9360
         TabIndex        =   29
         Top             =   1200
         Width           =   975
      End
      Begin VB.Label Label12 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Peso:"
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
         Left            =   8640
         TabIndex        =   28
         Top             =   2520
         Width           =   495
      End
      Begin VB.Label lblpesoprod 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0"
         Height          =   285
         Left            =   8760
         TabIndex        =   27
         Top             =   3240
         Width           =   735
      End
      Begin VB.Label Lblcodigo 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   1560
         TabIndex        =   18
         Top             =   360
         Width           =   1575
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
         Left            =   480
         TabIndex        =   17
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
         Left            =   480
         TabIndex        =   16
         Top             =   360
         Width           =   1005
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "P. Unit."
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
         Left            =   465
         TabIndex        =   15
         Top             =   2400
         Width           =   1005
      End
      Begin VB.Label lblID 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0"
         Height          =   285
         Left            =   4200
         TabIndex        =   14
         Top             =   240
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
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
         Left            =   465
         TabIndex        =   13
         Top             =   1965
         Width           =   1005
      End
      Begin VB.Label lbltipo 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   9360
         TabIndex        =   12
         Top             =   720
         Width           =   975
      End
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Rubro:"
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
         Left            =   8745
         TabIndex        =   11
         Top             =   720
         Width           =   585
      End
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         Caption         =   "Bonif.:"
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
         Left            =   3120
         TabIndex        =   10
         Top             =   2400
         Width           =   1305
      End
      Begin VB.Label Label11 
         Alignment       =   1  'Right Justify
         Caption         =   "IVA:"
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
         Left            =   465
         TabIndex        =   9
         Top             =   1605
         Width           =   1005
      End
      Begin VB.Label Label13 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "%"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   5760
         TabIndex        =   8
         Top             =   2280
         Width           =   225
      End
      Begin VB.Label Label10 
         BorderStyle     =   1  'Fixed Single
         Height          =   2055
         Left            =   120
         TabIndex        =   19
         Top             =   1080
         Width           =   7095
      End
   End
   Begin VB.Label lblflato 
      BorderStyle     =   1  'Fixed Single
      Height          =   375
      Left            =   7560
      TabIndex        =   32
      Top             =   4800
      Width           =   2535
   End
   Begin VB.Label lblDestino 
      BorderStyle     =   1  'Fixed Single
      Height          =   255
      Left            =   720
      TabIndex        =   31
      Top             =   4560
      Width           =   2535
   End
   Begin VB.Label Label5 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      Caption         =   "UN/Medida"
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
      Left            =   3960
      TabIndex        =   26
      Top             =   5880
      Width           =   990
   End
   Begin VB.Label Lblunidad 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   285
      Left            =   5265
      TabIndex        =   25
      Top             =   5880
      Width           =   1575
   End
   Begin VB.Label Label6 
      Alignment       =   1  'Right Justify
      Caption         =   "Unid. de Fact.:"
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
      Left            =   4080
      TabIndex        =   24
      Top             =   5040
      Width           =   1305
   End
   Begin VB.Label Label7 
      Alignment       =   1  'Right Justify
      Caption         =   "(*)?:"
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
      Left            =   1320
      TabIndex        =   22
      Top             =   5760
      Width           =   1305
   End
   Begin VB.Label lblimpuestoprod 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "0"
      Height          =   285
      Left            =   2760
      TabIndex        =   20
      Top             =   5400
      Visible         =   0   'False
      Width           =   975
   End
End
Attribute VB_Name = "frmDETALLEDEITEMFACTCAPERCO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Const fmtNro = "####,##0.00"
Dim libre As Boolean

     
Dim Xform As Form


Dim lFirstActivate As Boolean


Dim VRubro As Long
Dim VSUBRubro As Long
Dim DesSubRubro As Boolean




     
        




        
Private Sub btnconfirmar_Click()


'If IsNumeric(txtunidfact.Text) = False Then
    'txtunidfact.Text = 0
'End If


If IsNumeric(txtimpuestocaperco.Text) = False Then
    'txtimpuestocaperco.Text = 0
    MsgBox "Error de dato no valido", vbCritical, "ATENCION"
    Exit Sub

End If



If IsNumeric(txtcantidad.Text) = False Then
    MsgBox "Error de dato no valido", vbCritical, "ATENCION"
    Exit Sub
End If


If IsNumeric(txtdescuento.Text) = False Then
    MsgBox "Error de dato no valido", vbCritical, "ATENCION"
    Exit Sub
End If


If IsNumeric(txtprecio.Text) = False Then
    MsgBox "Error de dato no valido", vbCritical, "ATENCION"
    Exit Sub
End If



If OPIMPRIMIR = "FACTURABUSQ" Then
    Call CARGAFORM(FormFac)
ElseIf OPIMPRIMIR = "REMITOSBUSQ" Then
    Call CARGAFORM(FormREMITOS)
ElseIf OPIMPRIMIR = "NOTADECREDITOBUSQ" Then
    Call CARGAFORM(FormNOTASDECREDITOS)
ElseIf OPIMPRIMIR = "NOTADEDEBITOBUSQ" Then
    Call CARGAFORM(FormNOTASDEDEBITO)
ElseIf OPIMPRIMIR = "REMITOSPROVISORIOSBUSQ" Then
    Call CARGAFORM(FormREMITOSPROVISORIOS)

End If




Unload Me

End Sub

Private Sub btnSalir_Click()
Unload Me
End Sub

Private Sub CheckDescXPack_Click()



With CheckDescXPack

If .Value = 0 Then
    txtdescuento.Text = "0.00"
Else

    Dim sql As String
    Dim conn As New ADODB.Connection
    Set conn = New ADODB.Connection
    conn.ConnectionString = Connect
    conn.Open
    Dim rs As New ADODB.Recordset
    Set rs = New ADODB.Recordset
    sql = " SELECT Auxiliar.Id, Auxiliar.Tabla, Auxiliar.NroCod, Auxiliar.Visible, Auxiliar.Dato " & _
         " From Auxiliar " & _
         " WHERE (((Auxiliar.Tabla)='DECXPACK')) "
    rs.Open sql, conn, adLockOptimistic
    If (rs.BOF And rs.EOF) = False Then
        txtdescuento.Text = rs.Fields!Dato
    End If
    rs.Close
    conn.Close

End If

End With


Btnconfirmar.SetFocus


End Sub

Private Sub cmbIVA_KeyPress(KeyAscii As Integer)


    If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then
    
    ElseIf KeyAscii = 13 Then
        KeyAscii = 0
        Me.txtcantidad.SetFocus
        'txtunidfact.SetFocus
        
    Else
        KeyAscii = 0
    End If



End Sub


Private Sub Form_Activate()
    If lFirstActivate Then
        lFirstActivate = False
        
    


    
    If Me.lblDestino.Caption = "FACTURABUSQ" Then
        Call CargaManual(FormFac)
    ElseIf OPIMPRIMIR = "REMITOSBUSQ" Then
        Call CargaManual(FormREMITOS)
    ElseIf OPIMPRIMIR = "NOTADECREDITOBUSQ" Then
        Call CargaManual(FormNOTASDECREDITOS)
    ElseIf OPIMPRIMIR = "NOTADEDEBITOBUSQ" Then
        Call CargaManual(FormNOTASDEDEBITO)
    ElseIf OPIMPRIMIR = "REMITOSPROVISORIOSBUSQ" Then
        Call CargaManual(FormREMITOSPROVISORIOS)

    End If


        
        
    End If
End Sub




Private Sub Form_Load()


Call CenterWin(Me)
lFirstActivate = True



    
    
    
    
    
    
    
    
    
    Call PieDeFormulario(Me)
End Sub









Public Function mostrardatos(n As String, idcte As Long)

Dim sql As String
Dim conn As New ADODB.Connection
Set conn = New ADODB.Connection


Call ComboIva


conn.ConnectionString = Connect
conn.Open

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset




DesSubRubro = False
VRubro = 0
VSUBRubro = 0


sql = " SELECT Productos.ID, Productos.Codigoart, Productos.Descripcion   as PDesc , Tipodeproductos.Descripcion  as TPDesc, Productos.UnidadVta, Productos.PrecioVta, Productos.Activo, subtiposdeproductos.Descripcion as STPDesc  " & _
      " ,Productos.subtipo, Productos.Tipo, Productos.SinStock " & _
      " FROM Productos INNER JOIN Tipodeproductos ON Productos.Tipo = Tipodeproductos.Codigo " & _
      " INNER JOIN subtiposdeproductos ON Productos.subtipo = subtiposdeproductos.Codigo " & _
      " WHERE Productos.Codigoart = '" & n & "'  AND  Productos.Activo = 1  "



rs.Open sql, conn, adLockOptimistic
If (rs.BOF And rs.EOF) = False Then
    
    If rs.Fields!SinStock = True Then
        
        If MsgBox("Marcado Sin Stock " & Chr(13) & "¿Confirma ?", vbYesNo + vbInformation, "Atencion") = vbYes Then
            Call cargatxt(rs)
        Else
            OPIMPRIMIR = "NOencontrado"
            Exit Function
        End If
    
    
    Else
    
        Call cargatxt(rs)
    
    
    End If
    
    
Else

    OPIMPRIMIR = "NOencontrado"
    
    
    MsgBox "Codigo no encontrado", vbInformation, "Atencion"
    Exit Function

End If
rs.Close
    



If lblflato.BorderStyle = 0 Then
    Me.cmbiva.Text = "21"
Else
    sql = " SELECT Tipodeproductos.Codigo, Tipodeproductos.IVANOSE  From Tipodeproductos WHERE  Tipodeproductos.Codigo = " & VRubro
    rs.Open sql, conn, adLockOptimistic
    If (rs.BOF And rs.EOF) = False Then
        If rs.Fields!IVANOSE = 0 Then
            cmbiva.Text = "0"
        Else
            cmbiva.Text = "21"
        End If
    End If
    rs.Close
End If
    
    


If idcte > 0 Then
    
    
    
    sql = " SELECT ClientesDescuentosSubRubros.Id, ClientesDescuentosSubRubros.Idcliente, ClientesDescuentosSubRubros.IdSubRubro, ClientesDescuentosSubRubros.Descuento " & _
          " From ClientesDescuentosSubRubros " & _
          " WHERE (((ClientesDescuentosSubRubros.Idcliente)=" & idcte & " ) AND ((ClientesDescuentosSubRubros.IdSubRubro)= " & VSUBRubro & "))"
    rs.Open sql, conn, adLockOptimistic
    
    If (rs.BOF And rs.EOF) = False Then
        If rs.Fields!Descuento > 0 Then
            DesSubRubro = True
            txtdescuento.Text = Format(rs.Fields!Descuento, fmtIMPORTE2)
        End If
    End If
    rs.Close
     
    If DesSubRubro = False Then
        
        sql = " SELECT Clientes_DescuentoPorRubro.Id, Clientes_DescuentoPorRubro.Idcliente, Clientes_DescuentoPorRubro.IdRubro, Clientes_DescuentoPorRubro.Descuento " & _
              " From Clientes_DescuentoPorRubro " & _
              " WHERE (((Clientes_DescuentoPorRubro.Idcliente)= " & idcte & " ) AND ((Clientes_DescuentoPorRubro.IdRubro)= " & VSUBRubro & "))"
        
        rs.Open sql, conn, adLockOptimistic
        If (rs.BOF And rs.EOF) = False Then
            If rs.Fields!Descuento > 0 Then
                txtdescuento.Text = Format(rs.Fields!Descuento, fmtIMPORTE2)
            End If
        End If
        rs.Close
    End If
    
    'sql = " SELECT FARTCLI.Codcliente, FARTCLI.Codproducto, FARTCLI.PRECIO, FARTCLI.Id " & _
    '      " From FARTCLI " & _
    '      " WHERE  FARTCLI.Codcliente= " & idclientefc & "   AND  FARTCLI.Codproducto = " & lblID.Caption
    'rs.Open sql, conn, adLockOptimistic
    'If (rs.BOF And rs.EOF) = False Then
    '    Me.txtprecio.Text = Format(rs.Fields("PRECIO").Value, fmtNro)
    'End If
    'rs.Close

End If

Me.txtcantidad.TabIndex = 0

conn.Close


End Function



Private Sub txtCantidad_GotFocus()
    txtcantidad.SelStart = 0
    txtcantidad.SelLength = Len(txtcantidad.Text)
End Sub

Private Sub txtcantidad_KeyPress(KeyAscii As Integer)

    If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then
    
    ElseIf KeyAscii = 13 Then
        KeyAscii = 0
        'Me.txtimpuestocaperco.SetFocus
        'Me.btnconfirmar.SetFocus
        Me.txtprecio.SetFocus
    Else
        KeyAscii = 0
    End If


End Sub

Private Sub txtdes_GotFocus()

    txtdes.SelStart = 0
    txtdes.SelLength = Len(txtdes.Text)


End Sub

Private Sub txtdes_KeyPress(KeyAscii As Integer)
Dim f As String
f = UCase(Chr(KeyAscii))
KeyAscii = Asc(f)
If KeyAscii = 13 Then
    KeyAscii = 0
    Me.cmbiva.SetFocus
End If





End Sub

Private Sub txtdescuento_GotFocus()

    txtdescuento.SelStart = 0
    txtdescuento.SelLength = Len(txtdescuento.Text)


End Sub

Private Sub txtdescuento_KeyPress(KeyAscii As Integer)

    If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then
    
    ElseIf KeyAscii = 13 Then
        KeyAscii = 0
        'Me.txtprecio.SetFocus
        Me.Btnconfirmar.SetFocus
    Else
        KeyAscii = 0
    End If


End Sub

Private Sub txtimpuestocaperco_GotFocus()

    txtimpuestocaperco.SelStart = 0
    txtimpuestocaperco.SelLength = Len(txtimpuestocaperco.Text)



End Sub

Private Sub txtimpuestocaperco_KeyPress(KeyAscii As Integer)


    If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then
    
    ElseIf KeyAscii = 13 Then
        KeyAscii = 0
        Me.txtdescuento.SetFocus
    Else
        KeyAscii = 0
    End If



End Sub

Private Sub txtprecio_GotFocus()


    txtprecio.SelStart = 0
    txtprecio.SelLength = Len(txtprecio.Text)


End Sub

Private Sub txtprecio_KeyPress(KeyAscii As Integer)
    If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then
    
    ElseIf KeyAscii = 13 Then
        KeyAscii = 0
        Me.Btnconfirmar.SetFocus
    Else
        KeyAscii = 0
    End If


End Sub



Private Function ComboIva()

Me.cmbiva.Clear
Me.cmbiva.AddItem "21"
Me.cmbiva.AddItem "10.5"



If lblflato.BorderStyle = 1 Or Me.lblDestino.Caption = "NOTADEDEBITOBUSQ" Then
    Me.cmbiva.AddItem "0"
End If




End Function









Private Function CARGAFORM(FM As Form)
    
Dim i As Integer
Dim a As Double

a = 0
i = 0



    
    
    If OPIMPRIMIR = "FACTURABUSQ" Then
        i = FormFac.Nrofilalibre
    ElseIf OPIMPRIMIR = "REMITOSBUSQ" Then
        i = FormREMITOS.Nrofilalibre
    ElseIf OPIMPRIMIR = "NOTADECREDITOBUSQ" Then
        i = FormNOTASDECREDITOS.Nrofilalibre
    ElseIf OPIMPRIMIR = "NOTADEDEBITOBUSQ" Then
        i = FormNOTASDEDEBITO.Nrofilalibre
    ElseIf OPIMPRIMIR = "REMITOSPROVISORIOSBUSQ" Then
        i = FormREMITOSPROVISORIOS.Nrofilalibre
    
    End If
    
    If i = 29 And Aux1 = 0 Then
        MsgBox "No se puede ingresar mas de 29 items", vbInformation, "Atencion"
        Exit Function
    End If
    
    
    
    With FM
        
        If libre = True Or Aux1 = 0 Then
            Aux1 = i
        End If
        If Len(Trim$(.gridDetalle.TextMatrix(Aux1, 2))) = 0 Then
            libre = True
        End If
        .gridDetalle.TextMatrix(Aux1, 0) = Me.lblID.Caption
        '.gridDetalle.TextMatrix(Aux1, 1) = Aux1
        .gridDetalle.TextMatrix(Aux1, 2) = Me.Lblcodigo.Caption
        .gridDetalle.TextMatrix(Aux1, 3) = Me.txtdes.Text
        .gridDetalle.TextMatrix(Aux1, 4) = Me.txtunidfact.Text    ' IIf(Me.txtunidfact.Text <> "0", Me.txtunidfact.Text, "")
        .gridDetalle.TextMatrix(Aux1, 5) = Me.txtcantidad.Text
        .gridDetalle.TextMatrix(Aux1, 6) = IIf(Me.txtimpuestocaperco.Text <> "0", Me.txtimpuestocaperco.Text, "")
        a = 1 + (CDbl(Me.cmbiva.Text) / 100)
        
        If OPIMPRIMIR = "FACTURABUSQ" Or OPIMPRIMIR = "NOTADECREDITOBUSQ" Then
            
            If lblflato.BorderStyle = 0 Then
                If a = 1 Then
                    MsgBox "Error valor de IVA no valido", vbInformation, "Atencion"
                    Exit Function
                End If
                
                If .TextLetra.Text <> "A" Then              '  .ComboIva.Text <> "1 - Inscripto" Then
                    
                    If libre Then
                        .gridDetalle.TextMatrix(Aux1, 7) = CDbl(txtprecio.Text) * a
                    Else
                        .gridDetalle.TextMatrix(Aux1, 7) = CDbl(txtprecio.Text)
                    End If
                Else
                    .gridDetalle.TextMatrix(Aux1, 7) = txtprecio.Text
                End If
                '.gridDetalle.TextMatrix(Aux1, 5) = Format(.gridDetalle.TextMatrix(Aux1, 5), fmtNro)
            
            Else
                'cuenta 2
                
                If a > 1 Then
                    '.gridDetalle.TextMatrix(Aux1, 7) = CDbl(Me.Txtprecio.Text) * a
                
                    
                    If libre Then
                        .gridDetalle.TextMatrix(Aux1, 7) = CDbl(txtprecio.Text) * a
                    Else
                        .gridDetalle.TextMatrix(Aux1, 7) = CDbl(txtprecio.Text)
                    End If
                    
                
                
                Else
                    .gridDetalle.TextMatrix(Aux1, 7) = Me.txtprecio.Text
                End If
                '.gridDetalle.TextMatrix(Aux1, 5) = Format(.gridDetalle.TextMatrix(Aux1, 5), fmtNro)
            End If
        
        
        ElseIf OPIMPRIMIR = "REMITOSBUSQ" Or OPIMPRIMIR = "REMITOSPROVISORIOSBUSQ" Then
            If lblflato.BorderStyle = 0 Then
                If a = 1 Then
                    MsgBox "Error valor de IVA no valido", vbInformation, "Atencion"
                    Exit Function
                End If
                .gridDetalle.TextMatrix(Aux1, 7) = CDbl(txtprecio.Text) * a
            Else
                'cuenta 2
                If a > 1 Then
                    .gridDetalle.TextMatrix(Aux1, 7) = CDbl(Me.txtprecio.Text) * a
                Else
                    .gridDetalle.TextMatrix(Aux1, 7) = Me.txtprecio.Text
                End If
                '.gridDetalle.TextMatrix(Aux1, 5) = Format(.gridDetalle.TextMatrix(Aux1, 5), fmtNro)
            End If
        
        ElseIf OPIMPRIMIR = "NOTADEDEBITOBUSQ" Then
            
            If lblflato.BorderStyle = 0 Then
                'If A = 1 Then
                '    MsgBox "Error valor de IVA no valido", vbInformation, "Atencion"
                '    Exit Function
                'End If
                
                If .TextLetra.Text <> "A" Then           '  .ComboIva.Text <> "1 - Inscripto" Then
                    
                    '.gridDetalle.TextMatrix(Aux1, 7) = CDbl(Txtprecio.Text) * a
                
                
                
                    If libre Then
                        .gridDetalle.TextMatrix(Aux1, 7) = CDbl(txtprecio.Text) * a
                    Else
                        .gridDetalle.TextMatrix(Aux1, 7) = CDbl(txtprecio.Text)
                    End If
                
                
                
                
                
                
                
                
                Else
                    .gridDetalle.TextMatrix(Aux1, 7) = txtprecio.Text
                End If
                '.gridDetalle.TextMatrix(Aux1, 5) = Format(.gridDetalle.TextMatrix(Aux1, 5), fmtNro)
            Else
                'cuenta 2
                If a > 1 Then
                    '.gridDetalle.TextMatrix(Aux1, 7) = CDbl(Me.Txtprecio.Text) * a
                
                    
                    If libre Then
                        .gridDetalle.TextMatrix(Aux1, 7) = CDbl(txtprecio.Text) * a
                    Else
                        .gridDetalle.TextMatrix(Aux1, 7) = CDbl(txtprecio.Text)
                    End If
                    
                    
                
                
                
                Else
                    .gridDetalle.TextMatrix(Aux1, 7) = Me.txtprecio.Text
                End If
                '.gridDetalle.TextMatrix(Aux1, 5) = Format(.gridDetalle.TextMatrix(Aux1, 5), fmtNro)
            End If
            
        End If
        
        If libre = False Then
            '.gridDetalle.TextMatrix(Aux1, 5) = Me.txtprecio.Text ' NOSE
        End If
        
        .gridDetalle.TextMatrix(Aux1, 8) = Me.txtdescuento.Text
        .gridDetalle.TextMatrix(Aux1, 8) = Format(.gridDetalle.TextMatrix(Aux1, 8), fmtNro)
        .gridDetalle.TextMatrix(Aux1, 9) = Me.cmbiva.Text
        a = .gridDetalle.TextMatrix(Aux1, 7) - ((CDbl(.gridDetalle.TextMatrix(Aux1, 7)) * CDbl(Me.txtdescuento.Text) / 100))
        .gridDetalle.TextMatrix(Aux1, 10) = CDbl(.gridDetalle.TextMatrix(Aux1, 5)) * a
        .gridDetalle.TextMatrix(Aux1, 10) = Format(.gridDetalle.TextMatrix(Aux1, 10), fmtNro)
        
        '.gridDetalle.TextMatrix(Aux1, 9) =   bultos
        
        '.gridDetalle.TextMatrix(Aux1, 10) = IIf(Len(Trim$(Me.txtlote.Text)) = 0, "", Me.txtlote.Text)
        '.gridDetalle.TextMatrix(Aux1, 11) = IIf(Len(Trim$(Me.txtpartida.Text)) = 0, "", Me.txtpartida.Text)
        .gridDetalle.TextMatrix(Aux1, 14) = IIf(Len(Trim$(Me.Lblunidad.Caption)) = 0, "", Me.Lblunidad.Caption)
        
        .gridDetalle.TextMatrix(Aux1, 16) = Me.lblimpuestoprod.Caption
        .gridDetalle.TextMatrix(Aux1, 17) = Me.lblpesoprod.Caption
        
        
    End With
    
    If OPIMPRIMIR = "FACTURABUSQ" Then
        FormFac.SumarTotales
    ElseIf OPIMPRIMIR = "REMITOSBUSQ" Then
        'FormFac.SumarTotales
    ElseIf OPIMPRIMIR = "NOTADECREDITOBUSQ" Then
        FormNOTASDECREDITOS.SumarTotales
    
    ElseIf OPIMPRIMIR = "NOTADEDEBITOBUSQ" Then
        FormNOTASDEDEBITO.SumarTotales

    End If

    
    Aux1 = 0

End Function




Private Function CargaManual(FM As Form)




If Aux1 > 0 Then
    
    Call ComboIva

    With FM
        If .gridDetalle.TextMatrix(Aux1, 2) = "" Then
            libre = True
            Me.Lblcodigo.Caption = 0
            Me.lblID.Caption = 0
            Me.Lblunidad.Caption = "UN"
            Me.txtdes.Text = ""
            txtcantidad.Text = "1"
            Me.txtimpuestocaperco.Text = "0.00"
            Me.txtunidfact.Text = 0
            Me.txtprecio.Text = "0.00"
            Me.lbltipo.Caption = "OTROS"
            If lblflato.BorderStyle = 0 Then
                Me.cmbiva.Text = "21"
            Else
                Me.cmbiva.Text = "0"
            End If
            Me.txtdescuento.Text = "0.00"
            Me.lblpesoprod.Caption = 0
            Me.lblimpuestoprod.Caption = 0
            txtdes.TabIndex = 0
        
        Else
            libre = False
            
            Me.lblID.Caption = .gridDetalle.TextMatrix(Aux1, 0)
            Me.Lblcodigo.Caption = .gridDetalle.TextMatrix(Aux1, 2)
            Me.txtdes.Text = .gridDetalle.TextMatrix(Aux1, 3)
            Me.txtunidfact.Text = IIf(.gridDetalle.TextMatrix(Aux1, 4) = "", 0, .gridDetalle.TextMatrix(Aux1, 4))
            txtcantidad.Text = .gridDetalle.TextMatrix(Aux1, 5)
            Me.txtimpuestocaperco.Text = IIf(.gridDetalle.TextMatrix(Aux1, 6) = "", 0, .gridDetalle.TextMatrix(Aux1, 6))
            Me.txtprecio.Text = .gridDetalle.TextMatrix(Aux1, 7)
            Me.txtdescuento.Text = .gridDetalle.TextMatrix(Aux1, 8)
            
            Me.cmbiva.Text = .gridDetalle.TextMatrix(Aux1, 9)
            
            'Me.txtlote.Text = .gridDetalle.TextMatrix(Aux1, 12)
            'Me.txtpartida.Text = .gridDetalle.TextMatrix(Aux1, 13)
            Me.Lblunidad.Caption = .gridDetalle.TextMatrix(Aux1, 14)
            'Me.lbltipo.Caption = .gridDetalle.TextMatrix(Aux1, 0)
            Me.lblimpuestoprod.Caption = .gridDetalle.TextMatrix(Aux1, 16)
            Me.lblpesoprod.Caption = .gridDetalle.TextMatrix(Aux1, 17)
        
        End If
    End With
End If

End Function








Private Sub txtunidfact_GotFocus()

    txtunidfact.SelStart = 0
    txtunidfact.SelLength = Len(txtunidfact.Text)



End Sub

Private Sub txtunidfact_KeyPress(KeyAscii As Integer)


    If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then
    
    ElseIf KeyAscii = 13 Then
        KeyAscii = 0
        Me.txtcantidad.SetFocus
    Else
        'KeyAscii = 0
    End If


End Sub

























Public Function mostrardatosXXID(n As Long, idcte As Long)

Dim sql As String
Dim conn As New ADODB.Connection
Set conn = New ADODB.Connection


Call ComboIva


conn.ConnectionString = Connect
conn.Open

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset


VRubro = 0
VSUBRubro = 0
DesSubRubro = False


sql = " SELECT Productos.ID, Productos.Codigoart, Productos.Descripcion  as PDesc  " & _
      " ,Tipodeproductos.Descripcion as TPDesc , Productos.UnidadVta, Productos.PrecioVta, Productos.Activo " & _
      " ,subtiposdeproductos.Descripcion as STPDesc , Productos.subtipo, Productos.Tipo , Productos.SinStock  " & _
      " FROM (Productos INNER JOIN Tipodeproductos ON Productos.Tipo = Tipodeproductos.Codigo) INNER JOIN subtiposdeproductos ON Productos.subtipo = subtiposdeproductos.Codigo " & _
      " WHERE   Productos.ID = " & n & " AND  Productos.Activo = 1 "



rs.Open sql, conn, adLockOptimistic
If (rs.BOF And rs.EOF) = False Then
    If rs.Fields!SinStock = 1 Then
        If MsgBox("Marcado Sin Stock " & Chr(13) & "¿Confirma ?", vbYesNo + vbInformation, "Atencion") = vbYes Then
            Call cargatxt(rs)
        Else
            OPIMPRIMIR = "NOencontrado"
            Exit Function
        End If
    Else
        Call cargatxt(rs)
    End If
End If
rs.Close
    


If lblflato.BorderStyle = 0 Then
    cmbiva.Text = "21"
Else
    sql = " SELECT Tipodeproductos.Codigo, Tipodeproductos.IVANOSE  From Tipodeproductos WHERE  Tipodeproductos.Codigo = " & VRubro
    rs.Open sql, conn, adLockOptimistic
    If (rs.BOF And rs.EOF) = False Then
        If rs.Fields!IVANOSE = 0 Then
            cmbiva.Text = "0"
        Else
            cmbiva.Text = "21"
        End If
    End If
    rs.Close
End If
    
    


If idcte > 0 Then
    
    
    
    sql = " SELECT ClientesDescuentosSubRubros.Id, ClientesDescuentosSubRubros.Idcliente, ClientesDescuentosSubRubros.IdSubRubro, ClientesDescuentosSubRubros.Descuento " & _
          " From ClientesDescuentosSubRubros " & _
          " WHERE (((ClientesDescuentosSubRubros.Idcliente)=" & idcte & " ) AND ((ClientesDescuentosSubRubros.IdSubRubro)= " & VSUBRubro & "))"
    rs.Open sql, conn, adLockOptimistic
    
    If (rs.BOF And rs.EOF) = False Then
        If rs.Fields!Descuento <> 0 Then
            DesSubRubro = True
            txtdescuento.Text = Format(IIf(rs.Fields!Descuento < 0, 0, rs.Fields!Descuento), fmtIMPORTE2)
        
        
        
        End If
    End If
    rs.Close
     
    If DesSubRubro = False Then
        
        sql = " SELECT Clientes_DescuentoPorRubro.Id, Clientes_DescuentoPorRubro.Idcliente, Clientes_DescuentoPorRubro.IdRubro, Clientes_DescuentoPorRubro.Descuento " & _
              " From Clientes_DescuentoPorRubro " & _
              " WHERE (((Clientes_DescuentoPorRubro.Idcliente)= " & idcte & " ) AND ((Clientes_DescuentoPorRubro.IdRubro)= " & VRubro & "))"
        
        rs.Open sql, conn, adLockOptimistic
        If (rs.BOF And rs.EOF) = False Then
            If rs.Fields!Descuento > 0 Then
                txtdescuento.Text = Format(rs.Fields!Descuento, fmtIMPORTE2)
            End If
        End If
        rs.Close
    End If
    
    'sql = " SELECT FARTCLI.Codcliente, FARTCLI.Codproducto, FARTCLI.PRECIO, FARTCLI.Id " & _
    '      " From FARTCLI " & _
    '      " WHERE  FARTCLI.Codcliente= " & idclientefc & "   AND  FARTCLI.Codproducto = " & lblID.Caption
    'rs.Open sql, conn, adLockOptimistic
    'If (rs.BOF And rs.EOF) = False Then
    '    Me.txtprecio.Text = Format(rs.Fields("PRECIO").Value, fmtNro)
    'End If
    'rs.Close

End If

Me.txtcantidad.TabIndex = 0

conn.Close


End Function






Private Function cargatxt(rs As ADODB.Recordset)

    txtdescuento.Text = "0.00"
    Lblcodigo.Caption = rs.Fields!Codigoart
    lblID.Caption = rs.Fields!Id
    Lblunidad.Caption = rs.Fields!UnidadVta
    txtdes.Text = rs.Fields!PDesc
    txtcantidad.Text = "1"
    txtprecio.Text = Format(rs.Fields!PrecioVta, fmtNro)
    lbltipo.Caption = rs.Fields!TPDesc
    
    'Me.lblpesoprod.Caption = rs.Fields!PESOENGRAMOS
    'Me.lblimpuestoprod.Caption = rs.Fields!ImpVTA
    'Me.txttasaiibb.Text = "0.00"
    
    txtprecio.Text = Format(rs.Fields!PrecioVta, fmtIMPORTE2)
    VRubro = rs.Fields!Tipo
    VSUBRubro = rs.Fields!subtipo

End Function
