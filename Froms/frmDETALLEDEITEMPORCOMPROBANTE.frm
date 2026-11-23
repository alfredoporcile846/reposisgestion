VERSION 5.00
Begin VB.Form frmDETALLEDEITEMPORCOMPROBANTE 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cantidad"
   ClientHeight    =   3360
   ClientLeft      =   11235
   ClientTop       =   3945
   ClientWidth     =   6600
   Icon            =   "frmDETALLEDEITEMPORCOMPROBANTE.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3360
   ScaleWidth      =   6600
   Begin VB.CommandButton Btnconfirmar 
      Caption         =   "&Confirmar"
      Height          =   495
      Left            =   4920
      TabIndex        =   11
      Top             =   2040
      Width           =   1215
   End
   Begin VB.CommandButton btnsalir 
      Cancel          =   -1  'True
      Caption         =   "&Salir"
      Height          =   495
      Left            =   4920
      TabIndex        =   10
      Top             =   2640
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
      Height          =   3375
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   6495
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
         ItemData        =   "frmDETALLEDEITEMPORCOMPROBANTE.frx":0442
         Left            =   1320
         List            =   "frmDETALLEDEITEMPORCOMPROBANTE.frx":0444
         Style           =   2  'Dropdown List
         TabIndex        =   23
         Top             =   1560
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
         Height          =   315
         Left            =   1320
         TabIndex        =   21
         Text            =   "0.00"
         Top             =   2280
         Width           =   1095
      End
      Begin VB.TextBox txtlote 
         BackColor       =   &H00C0FFFF&
         Height          =   315
         Left            =   3120
         TabIndex        =   17
         Top             =   1080
         Width           =   1215
      End
      Begin VB.TextBox txtpartida 
         BackColor       =   &H00C0FFFF&
         Height          =   315
         Left            =   5160
         TabIndex        =   15
         Top             =   1080
         Width           =   1215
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
         Left            =   1320
         TabIndex        =   0
         Text            =   "0"
         Top             =   1920
         Width           =   1095
      End
      Begin VB.TextBox txtdes 
         BackColor       =   &H00C0FFFF&
         Height          =   315
         Left            =   1320
         TabIndex        =   12
         Top             =   720
         Width           =   5055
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
         Left            =   1320
         TabIndex        =   2
         Text            =   "0.00"
         Top             =   2640
         Width           =   2055
      End
      Begin VB.Label Label13 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "%"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   2400
         TabIndex        =   26
         Top             =   2640
         Width           =   255
      End
      Begin VB.Label Label12 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "%"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   2520
         TabIndex        =   25
         Top             =   2280
         Width           =   255
      End
      Begin VB.Label Label11 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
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
         Left            =   390
         TabIndex        =   24
         Top             =   1560
         Width           =   855
      End
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Descuento:"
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
         Left            =   255
         TabIndex        =   22
         Top             =   2280
         Width           =   990
      End
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Tipo:"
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
         Left            =   2880
         TabIndex        =   19
         Top             =   360
         Visible         =   0   'False
         Width           =   450
      End
      Begin VB.Label lbltipo 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   3360
         TabIndex        =   18
         Top             =   360
         Visible         =   0   'False
         Width           =   3015
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Lote:"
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
         Left            =   2520
         TabIndex        =   16
         Top             =   1080
         Width           =   555
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Partida:"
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
         Left            =   4320
         TabIndex        =   14
         Top             =   1080
         Width           =   795
      End
      Begin VB.Label Label4 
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
         TabIndex        =   13
         Top             =   1920
         Width           =   1005
      End
      Begin VB.Label lblID 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0"
         Height          =   285
         Left            =   120
         TabIndex        =   9
         Top             =   0
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         Caption         =   "Precio de venta:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Left            =   360
         TabIndex        =   8
         Top             =   2640
         Width           =   900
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
         TabIndex        =   7
         Top             =   1080
         Width           =   1005
      End
      Begin VB.Label Lblunidad 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   1320
         TabIndex        =   6
         Top             =   1080
         Width           =   1215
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
         Left            =   240
         TabIndex        =   5
         Top             =   360
         Width           =   1005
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
         TabIndex        =   4
         Top             =   720
         Width           =   1005
      End
      Begin VB.Label Lblcodigo 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   1320
         TabIndex        =   3
         Top             =   360
         Width           =   1455
      End
      Begin VB.Label Label10 
         BorderStyle     =   1  'Fixed Single
         Height          =   1815
         Left            =   120
         TabIndex        =   20
         Top             =   1440
         Width           =   6255
      End
   End
End
Attribute VB_Name = "frmDETALLEDEITEMPORCOMPROBANTE"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Const fmtNro = "######0.00"

Dim libre As Boolean

     
Dim Xform As Form


     
        




        
Private Sub Btnconfirmar_Click()

'.TextMatrix(0, 0) = ""
'.TextMatrix(0, 1) = "Fila"
'.TextMatrix(0, 2) = "Código"
'.TextMatrix(0, 3) = "Descripción"
'.TextMatrix(0, 4) = "Cant"
'.TextMatrix(0, 5) = "P. Unit"
'.TextMatrix(0, 6) = "Bonif"

'.TextMatrix(0, 7) = "IVA"
'.TextMatrix(0, 8) = "Importe"
'.TextMatrix(0, 9) = "Bultos"
'.TextMatrix(0, 10) = "Lote"
'.TextMatrix(0, 11) = "Partida"
'.TextMatrix(0, 12) = "UnidadVTA"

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

Private Sub btnsalir_Click()
Unload Me
End Sub

Private Sub cmbIVA_KeyPress(KeyAscii As Integer)


    If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then
    
    ElseIf KeyAscii = 13 Then
        KeyAscii = 0
        Me.txtcantidad.SetFocus
    Else
        KeyAscii = 0
    End If



End Sub



Private Sub Form_Load()

CenterWin Me




Call ComboIva

If OPIMPRIMIR = "FACTURABUSQ" Then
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

    
    
    Call PieDeFormulario(Me)
End Sub






Public Function mostrardatos(n As Long)

Dim sql As String
Dim conn As New ADODB.Connection
Set conn = New ADODB.Connection



Call ComboIva


conn.ConnectionString = Connect
conn.Open

Dim Rs As New ADODB.Recordset
Set Rs = New ADODB.Recordset


'sql = " SELECT Productos.ID, Productos.Codigoart, Productos.Descripcion, Tipodeproductos.Descripcion, Productos.UnidadVta, Productos.PrecioVta " & _
      " FROM Productos INNER JOIN Tipodeproductos ON Productos.tipo = Tipodeproductos.Codigo " & _
      " WHERE  Productos.ID = " & n & "  AND  Productos.Activo =True "


sql = " SELECT Productos.ID, Productos.Codigoart, Productos.Descripcion, Tipodeproductos.Descripcion, Productos.UnidadVta, Productos.PrecioVta, Productos.Activo, Productos.ELIMINADO " & _
      " FROM Productos INNER JOIN Tipodeproductos ON Productos.Tipo = Tipodeproductos.Codigo " & _
      " WHERE  Productos.Codigoart = " & n & " AND  Productos.Activo=True "

Rs.Open sql, conn, adLockOptimistic
If (Rs.BOF And Rs.EOF) = False Then
    Me.Lblcodigo.Caption = Rs.Fields("Codigoart").Value
    Me.lblID.Caption = Rs.Fields("ID").Value
    Me.Lblunidad.Caption = Rs.Fields("UnidadVta").Value
    Me.txtdes.Text = Rs.Fields("Descripcion").Value
    txtcantidad.Text = "1"
    Me.Txtprecio.Text = Format(Rs.Fields("PrecioVta").Value, fmtNro)
    Me.lbltipo.Caption = Rs.Fields("Descripcion").Value
    
    'Me.txttasaiibb.Text = "0.00"
    
    If Principal.lblFlato.BorderStyle = 0 Then
        Me.cmbiva.Text = "21"
    Else
        Me.cmbiva.Text = "0"
    End If
    Me.txtdescuento.Text = "0.00"
    
End If
Rs.Close

If idclientefc > 0 Then
    
    'sql = " SELECT FARTCLI.Codcliente, FARTCLI.Codproducto, FARTCLI.PRECIO, FARTCLI.Id " & _
    '      " From FARTCLI " & _
    '      " WHERE  FARTCLI.Codcliente= " & idclientefc & "   AND  FARTCLI.Codproducto = " & lblID.Caption
    'rs.Open sql, conn, adLockOptimistic
    'If (rs.BOF And rs.EOF) = False Then
    '    Me.txtprecio.Text = Format(rs.Fields("PRECIO").Value, fmtNro)
    'End If
    'rs.Close

End If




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
        Me.txtdescuento.SetFocus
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
        Me.Txtprecio.SetFocus
    Else
        KeyAscii = 0
    End If


End Sub

Private Sub txtprecio_GotFocus()


    Txtprecio.SelStart = 0
    Txtprecio.SelLength = Len(Txtprecio.Text)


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

If Principal.lblFlato.BorderStyle = 1 Or OPIMPRIMIR = "NOTADEDEBITOBUSQ" Then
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
        .gridDetalle.TextMatrix(Aux1, 4) = Me.txtcantidad.Text
        a = 1 + (CDbl(Me.cmbiva.Text) / 100)
        
        If OPIMPRIMIR = "FACTURABUSQ" Or OPIMPRIMIR = "NOTADECREDITOBUSQ" Then
            If Principal.lblFlato.BorderStyle = 0 Then
                If a = 1 Then
                    MsgBox "Error valor de IVA no valido", vbInformation, "Atencion"
                    Exit Function
                End If
                If .ComboIva.Text <> "1 - Inscripto" Then
                    .gridDetalle.TextMatrix(Aux1, 5) = CDbl(Txtprecio.Text) * a
                Else
                    .gridDetalle.TextMatrix(Aux1, 5) = Txtprecio.Text
                End If
                '.gridDetalle.TextMatrix(Aux1, 5) = Format(.gridDetalle.TextMatrix(Aux1, 5), fmtNro)
            Else
                'cuenta 2
                If a > 1 Then
                    .gridDetalle.TextMatrix(Aux1, 5) = CDbl(Me.Txtprecio.Text) * a
                Else
                    .gridDetalle.TextMatrix(Aux1, 5) = Me.Txtprecio.Text
                End If
                '.gridDetalle.TextMatrix(Aux1, 5) = Format(.gridDetalle.TextMatrix(Aux1, 5), fmtNro)
            End If
        ElseIf OPIMPRIMIR = "REMITOSBUSQ" Or OPIMPRIMIR = "REMITOSPROVISORIOSBUSQ" Then
            If Principal.lblFlato.BorderStyle = 0 Then
                If a = 1 Then
                    MsgBox "Error valor de IVA no valido", vbInformation, "Atencion"
                    Exit Function
                End If
                .gridDetalle.TextMatrix(Aux1, 5) = CDbl(Txtprecio.Text) * a
            Else
                'cuenta 2
                If a > 1 Then
                    .gridDetalle.TextMatrix(Aux1, 5) = CDbl(Me.Txtprecio.Text) * a
                Else
                    .gridDetalle.TextMatrix(Aux1, 5) = Me.Txtprecio.Text
                End If
                '.gridDetalle.TextMatrix(Aux1, 5) = Format(.gridDetalle.TextMatrix(Aux1, 5), fmtNro)
            End If
        
        ElseIf OPIMPRIMIR = "NOTADEDEBITOBUSQ" Then
            
            If Principal.lblFlato.BorderStyle = 0 Then
                'If A = 1 Then
                '    MsgBox "Error valor de IVA no valido", vbInformation, "Atencion"
                '    Exit Function
                'End If
                
                If .ComboIva.Text <> "1 - Inscripto" Then
                    .gridDetalle.TextMatrix(Aux1, 5) = CDbl(Txtprecio.Text) * a
                Else
                    .gridDetalle.TextMatrix(Aux1, 5) = Txtprecio.Text
                End If
                '.gridDetalle.TextMatrix(Aux1, 5) = Format(.gridDetalle.TextMatrix(Aux1, 5), fmtNro)
            Else
                'cuenta 2
                If a > 1 Then
                    .gridDetalle.TextMatrix(Aux1, 5) = CDbl(Me.Txtprecio.Text) * a
                Else
                    .gridDetalle.TextMatrix(Aux1, 5) = Me.Txtprecio.Text
                End If
                '.gridDetalle.TextMatrix(Aux1, 5) = Format(.gridDetalle.TextMatrix(Aux1, 5), fmtNro)
            End If
            
        End If
        
        If libre = False Then
            '.gridDetalle.TextMatrix(Aux1, 5) = Me.txtprecio.Text ' NOSE
        End If
        .gridDetalle.TextMatrix(Aux1, 6) = Me.txtdescuento.Text
        .gridDetalle.TextMatrix(Aux1, 6) = Format(.gridDetalle.TextMatrix(Aux1, 6), fmtNro)
        .gridDetalle.TextMatrix(Aux1, 7) = Me.cmbiva.Text
        a = .gridDetalle.TextMatrix(Aux1, 5) - ((CDbl(.gridDetalle.TextMatrix(Aux1, 5)) * CDbl(Me.txtdescuento.Text) / 100))
        .gridDetalle.TextMatrix(Aux1, 8) = CDbl(.gridDetalle.TextMatrix(Aux1, 4)) * a
        .gridDetalle.TextMatrix(Aux1, 8) = Format(.gridDetalle.TextMatrix(Aux1, 8), fmtNro)
        
        '.gridDetalle.TextMatrix(Aux1, 9) =   bultos
        
        .gridDetalle.TextMatrix(Aux1, 10) = IIf(Len(Trim$(Me.txtlote.Text)) = 0, "", Me.txtlote.Text)
        .gridDetalle.TextMatrix(Aux1, 11) = IIf(Len(Trim$(Me.txtpartida.Text)) = 0, "", Me.txtpartida.Text)
        .gridDetalle.TextMatrix(Aux1, 12) = IIf(Len(Trim$(Me.Lblunidad.Caption)) = 0, "", Me.Lblunidad.Caption)
    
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
    With FM
        If .gridDetalle.TextMatrix(Aux1, 2) = "" Then
            libre = True
            Me.Lblcodigo.Caption = 0
            Me.lblID.Caption = 0
            Me.Lblunidad.Caption = "UN"
            Me.txtdes.Text = ""
            txtcantidad.Text = "1"
            Me.Txtprecio.Text = "0.00"
            Me.lbltipo.Caption = "OTROS"
            If Principal.lblFlato.BorderStyle = 0 Then
                Me.cmbiva.Text = "21"
            Else
                Me.cmbiva.Text = "0"
            End If
            Me.txtdescuento.Text = "0.00"
            txtdes.TabIndex = 0
        Else
            libre = False
            Me.lblID.Caption = .gridDetalle.TextMatrix(Aux1, 0)
            Me.Lblcodigo.Caption = .gridDetalle.TextMatrix(Aux1, 2)
            Me.Lblunidad.Caption = .gridDetalle.TextMatrix(Aux1, 12)
            Me.txtdes.Text = .gridDetalle.TextMatrix(Aux1, 3)
            txtcantidad.Text = .gridDetalle.TextMatrix(Aux1, 4)
            Me.Txtprecio.Text = .gridDetalle.TextMatrix(Aux1, 5)
            'Me.lbltipo.Caption = .gridDetalle.TextMatrix(Aux1, 0)
            Me.cmbiva.Text = .gridDetalle.TextMatrix(Aux1, 7)
            Me.txtdescuento.Text = .gridDetalle.TextMatrix(Aux1, 6)
            Me.txtlote.Text = .gridDetalle.TextMatrix(Aux1, 10)
            Me.txtpartida.Text = .gridDetalle.TextMatrix(Aux1, 11)
        End If
    End With
End If

End Function







