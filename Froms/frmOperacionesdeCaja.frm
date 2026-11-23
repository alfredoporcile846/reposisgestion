VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmOperacionesdeCaja 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Operaciones de Caja"
   ClientHeight    =   3240
   ClientLeft      =   3270
   ClientTop       =   4110
   ClientWidth     =   8385
   ControlBox      =   0   'False
   Icon            =   "frmOperacionesdeCaja.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3240
   ScaleWidth      =   8385
   Begin VB.Frame Frame1 
      Height          =   1095
      Left            =   0
      TabIndex        =   19
      Top             =   1440
      Width           =   8295
      Begin VB.TextBox txtImportec 
         BackColor       =   &H00C0FFFF&
         Height          =   315
         Left            =   6120
         TabIndex        =   21
         Top             =   480
         Width           =   1695
      End
      Begin VB.TextBox txtdetallec 
         BackColor       =   &H00C0FFFF&
         Height          =   315
         Left            =   120
         TabIndex        =   20
         Top             =   480
         Width           =   5895
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Importe:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   6120
         TabIndex        =   23
         Top             =   240
         Width           =   855
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Detalle:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   120
         TabIndex        =   22
         Top             =   240
         Width           =   825
      End
   End
   Begin VB.TextBox txtImporte 
      BackColor       =   &H80000018&
      Height          =   285
      Left            =   600
      TabIndex        =   18
      Top             =   4800
      Visible         =   0   'False
      Width           =   255
   End
   Begin VB.TextBox txtDesc 
      BackColor       =   &H80000018&
      Height          =   285
      Left            =   240
      TabIndex        =   17
      Top             =   4800
      Visible         =   0   'False
      Width           =   255
   End
   Begin VB.Frame fmeCliente 
      Height          =   1395
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   8295
      Begin VB.CommandButton cmdOK 
         BackColor       =   &H00C0C0C0&
         Caption         =   "&Ok"
         Height          =   375
         Left            =   6960
         Style           =   1  'Graphical
         TabIndex        =   11
         Top             =   220
         Width           =   1155
      End
      Begin VB.TextBox txtTicket 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   3000
         TabIndex        =   10
         Top             =   240
         Width           =   1455
      End
      Begin VB.TextBox txtFecha 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   5400
         TabIndex        =   9
         Top             =   240
         Width           =   1395
      End
      Begin VB.Frame fmeCantidad 
         BorderStyle     =   0  'None
         Height          =   420
         Left            =   240
         TabIndex        =   6
         Top             =   840
         Width           =   4785
         Begin VB.OptionButton optIng 
            Caption         =   "Ingreso"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   390
            Left            =   480
            TabIndex        =   8
            Top             =   0
            Value           =   -1  'True
            Width           =   1335
         End
         Begin VB.OptionButton optEgre 
            Caption         =   "Egreso"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   270
            Left            =   2400
            TabIndex        =   7
            Top             =   45
            Width           =   1935
         End
      End
      Begin VB.Label Lblnrotique 
         AutoSize        =   -1  'True
         Caption         =   "Nº de Operacion de Caja :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   120
         TabIndex        =   13
         Top             =   240
         Width           =   2730
      End
      Begin VB.Label Lblfecha 
         AutoSize        =   -1  'True
         Caption         =   "Fecha :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   4560
         TabIndex        =   12
         Top             =   240
         Width           =   780
      End
   End
   Begin VB.CommandButton cmdGrabar 
      BackColor       =   &H00C0C0C0&
      Caption         =   "&Grabar"
      Enabled         =   0   'False
      Height          =   495
      Left            =   4320
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   2640
      Width           =   1350
   End
   Begin VB.CommandButton cmdAnular 
      BackColor       =   &H00C0C0C0&
      Caption         =   "&Borrar Marcados"
      Enabled         =   0   'False
      Height          =   495
      Left            =   2955
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   5280
      Visible         =   0   'False
      Width           =   1350
   End
   Begin VB.CommandButton cmdCancelar 
      BackColor       =   &H00C0C0C0&
      Caption         =   "&Cancelar"
      Enabled         =   0   'False
      Height          =   495
      Left            =   5640
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   2640
      Width           =   1350
   End
   Begin VB.CommandButton cmdImprimir 
      BackColor       =   &H00C0C0C0&
      Caption         =   "&Imprimir"
      Enabled         =   0   'False
      Height          =   495
      Left            =   1590
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   5280
      Visible         =   0   'False
      Width           =   1350
   End
   Begin VB.CommandButton cmdSalir 
      BackColor       =   &H00C0C0C0&
      Caption         =   "&Salir"
      Height          =   495
      Left            =   6960
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   2640
      Width           =   1350
   End
   Begin MSFlexGridLib.MSFlexGrid MSFlexGrid1 
      Height          =   1095
      Left            =   8520
      TabIndex        =   14
      Top             =   6000
      Width           =   2535
      _ExtentX        =   4471
      _ExtentY        =   1931
      _Version        =   393216
      Rows            =   1
      FixedCols       =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label Label2 
      Caption         =   "Total:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   10680
      TabIndex        =   16
      Top             =   3960
      Width           =   915
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00C0C0C0&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   11640
      TabIndex        =   15
      Top             =   3960
      Width           =   1815
   End
End
Attribute VB_Name = "frmOperacionesdeCaja"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit




Dim conn As New ADODB.Connection





Dim nlineagrid As Long
Dim lInEdit As Boolean
Dim f As String






Dim a As Double


Private Sub cmdCancelar_Click()
Call ConfGrilla
Call NumInv
Call LimpioPantalla
nlineagrid = 1


EnableEdit False

End Sub

Private Sub cmdGrabar_Click()

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset
Dim sql As String

If Me.optIng.Value = True Then
    sql = " SELECT *  FROM Ctacte "
    rs.Open sql, conn, adOpenDynamic, adLockOptimistic
    With rs
        .AddNew
            !Codigo = 0
            !FechaVto = Me.txtFecha.Text
            !NroRemit = "0"
            !NroCompbte = Me.txtTicket.Text
            !CONDIVA = ""
            !Fecha = Me.txtFecha.Text
            !CondVta = "Contado"
            !CondPago = ""
            !efectivo = CDbl(txtImportec.Text)
            !total = CDbl(txtImportec.Text)
            !neto = 0
            !Desc = 0
            !Observ = Me.txtdetallec.Text
            !iva21 = 0
            .Fields("IVA10,5") = 0
            .Fields("valorDesc") = 0
            .Fields("Neto2desc").Value = 0
            !IMPRECI = 0
            !Tipo = 26
            !FLATO = 0
        .Update
        .Close
    End With
Else
    sql = "select * from altas_de_datos  "
    rs.Open sql, conn, adOpenDynamic, adLockOptimistic
    With rs
        .AddNew
            .Fields("Fecha") = Me.txtFecha.Text
            .Fields("NUMERO") = Me.txtTicket.Text
            'codigo
            'RAZONSOCIAL
            'CONDIVA
            'LETRA
            'cuit
            .Fields("COMPBTE") = txtTicket.Text
            .Fields("NROFACT") = Me.txtTicket.Text
            'TIPOPROVE
            'CONCEPTO
            'PERIODO
            'CANTIDAD
            'CONDPAGO
            'SUCURSAL
            'PROVINCIA
            .Fields("neto") = CDbl(txtImportec.Text)
            'NETO2
            'NETO3
            'CODIGOIVA
            'CODIGOIVA2
            'CODIGOIVA3
            .Fields("Iva 21") = 0
            .Fields("Iva 105") = 0
            .Fields("Iva27") = 0
            .Fields("NOGRAVADO") = 0
            .Fields("EXENTO") = 0
            .Fields("RETENIVA") = 0
            .Fields("RETENIBR") = 0
            .Fields("RETGANAN") = 0
            .Fields("total") = CDbl(txtImportec.Text)
            .Fields("Tipo") = 26
            .Fields("IMPRECI") = 0
            'GOC
            .Fields("Desc") = 0
            .Fields("EFECTIVO") = CDbl(txtImportec.Text)
            .Fields("CHEQUES") = 0
            'ELIMINADO
            'CODINT
            'Rg2784
            'codic1
            'codic2
            'codic3
            'ImpBco1
            'ImpBco2
            'CargaInicial
            .Fields("FLATO") = 0
            'ChequesPropios
            'ChequesTerceros
            .Fields("Observaciones") = Me.txtdetallec.Text
        .Update
        .Close
    End With
End If


MsgBox "Operacion de Caja, realizada correctamente", vbInformation, "Atencion"

Call NumSuma
Call ConfGrilla
Call NumInv
Call LimpioPantalla
nlineagrid = 1
EnableEdit False



End Sub

Private Sub cmdOK_Click()


EnableEdit True


End Sub

Private Sub Form_Load()

'Set Db = OpenDatabase(GetPathMDB())

'Set rsInv = Db.OpenRecordset("SELECT * FROM Ctacte", dbOpenDynaset)
'Set rsaux = Db.OpenRecordset("SELECT * FROM Auxiliar", dbOpenDynaset)
'Set RsAD = Db.OpenRecordset("Altas de Datos", dbOpenDynaset)
    

'CentrarWin Me



If Principal.lblflato.BorderStyle = 0 Then
    Me.BackColor = &H8000000F
    conn.ConnectionString = Connect
Else
    Me.BackColor = &H80&
    conn.ConnectionString = ConnectPRUEBA
End If
conn.Open



Call CenterWin(Me)



Call ConfGrilla
Call NumInv
Call LimpioPantalla

nlineagrid = 1
EnableEdit False







    Call PieDeFormulario(Me)
End Sub



Private Sub cmdsalir_Click()
'rsInv.Close
'rsAux.Close



Unload Me
End Sub










Private Function ConfGrilla()
Dim s As Integer
    With MSFlexGrid1
        .Clear
        .Cols = 3
        .Rows = 30
        .TextMatrix(0, 0) = ""
        .TextMatrix(0, 1) = "Descripción"
        .TextMatrix(0, 2) = "Importe"
        
        .ColWidth(0) = 0
        .ColWidth(1) = 6000
        .ColWidth(2) = 1300
        
        For s = 0 To 2
            .Row = 0
            .Col = s
            .CellFontBold = True
            .CellBackColor = vbCyan
        Next s
    End With
End Function









Private Function NumInv()

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim sql As String
sql = " SELECT Auxiliar.Tabla , Auxiliar.NroCod  From  Auxiliar WHERE  Auxiliar.Tabla = 'OPCAJA'  "
rs.Open sql, conn, adOpenDynamic, adLockOptimistic
If (rs.BOF And rs.EOF) = False Then
    txtTicket.Text = rs!NroCod + 1
End If
rs.Close


End Function




Private Function NumSuma()

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset
Dim sql As String


sql = " SELECT Auxiliar.Tabla , Auxiliar.NroCod  From  Auxiliar WHERE  Auxiliar.Tabla = 'OPCAJA'  "
rs.Open sql, conn, adOpenDynamic, adLockOptimistic
If (rs.BOF And rs.EOF) = False Then
    rs!NroCod = CDbl(txtTicket.Text)
    rs.Update
End If



End Function

Private Sub SetPositionAndValue(Obj As Object, nLinea As Long, nCol As Long)
Dim OldRow As Long
Dim OldCol As Long

    With MSFlexGrid1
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
'   MsgBox "Solo se pueden ingresar" & toplinea & "Itemns por factura", vbOKOnly + vbInformation, KATENCION
'   nLineaGrid = toplinea
'End If
With MSFlexGrid1
    If lEdit Then
        SetPositionAndValue txtDesc, nlineagrid, 1
        SetPositionAndValue txtImporte, nlineagrid, 2
    Else
        .TextMatrix(nlineagrid, 1) = txtDesc.Text
        .TextMatrix(nlineagrid, 2) = txtImporte.Text
    End If
End With
txtDesc.Visible = lEdit
txtImporte.Visible = lEdit
If lEdit Then
    txtDesc.SetFocus
End If
End Sub

Private Sub EnableEdit(lEdit As Boolean)
    lInEdit = lEdit
    Frame1.Enabled = lEdit
    fmeCliente.Enabled = Not lEdit
    cmdCancelar.Enabled = lEdit
    cmdAnular.Enabled = lEdit
    cmdGrabar.Enabled = lEdit
    EditarLinea lEdit
    If lEdit = True Then
        Me.txtdetallec.SetFocus
        'Me.txtDesc.SetFocus
        'cmbcliente.SetFocus
    End If
End Sub


Private Sub Form_Unload(Cancel As Integer)

    On Error Resume Next
    conn.Close


End Sub

Private Sub txtDesc_KeyDown(KeyCode As Integer, Shift As Integer)
CheckHotKeys KeyCode

End Sub

Private Sub txtDesc_KeyPress(KeyAscii As Integer)
    f = UCase(Chr(KeyAscii))
    KeyAscii = Asc(f)
    If KeyAscii = vbKeyReturn Then
    'If KeyAscii = 13 Then
        KeyAscii = 0
        'Me.Text1.SetFocus
        txtImporte.SetFocus
    End If
End Sub

Private Sub txtDesc_KeyUp(KeyCode As Integer, Shift As Integer)
   'CheckHotKeys KeyCode

End Sub

Private Sub txtdetallec_KeyPress(KeyAscii As Integer)

    f = UCase(Chr(KeyAscii))
    KeyAscii = Asc(f)
    If KeyAscii = vbKeyReturn Then
    'If KeyAscii = 13 Then
        KeyAscii = 0
        'Me.Text1.SetFocus
        'txtImporte.SetFocus
        Me.txtImportec.SetFocus
    End If


End Sub

Private Sub txtFecha_KeyPress(KeyAscii As Integer)

KeyAscii = fmtFecha(txtFecha, KeyAscii)


End Sub

Private Sub txtImporte_GotFocus()
    'txtImporte.text = 0
    txtImporte.SelStart = 0
    txtImporte.SelLength = Len(txtImporte.Text)



End Sub





Private Sub ClearGrid()
Dim x As Long
Dim Y As Long

    With MSFlexGrid1
        For x = 1 To .Cols - 1
            For Y = 1 To .Rows - 1
                .TextMatrix(Y, x) = ""
            Next
        Next
    End With
    
End Sub







Private Sub LimpioPantalla()
Me.txtdetallec.Text = ""
Me.txtImportec.Text = 0
txtDesc.Text = ""
txtImporte.Text = ""
Me.txtFecha.Text = Date
Label1.Caption = 0
Call ClearGrid
End Sub



Private Sub txtimporte_KeyPress(KeyAscii As Integer)


'EditarLinea True
'txtCodigo.SetFocus



If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    EditarLinea False
    nlineagrid = nlineagrid + 1
    EditarLinea True
    Me.txtDesc.SetFocus
End If


End Sub


Private Sub CheckHotKeys(KeyCode)
    Select Case KeyCode
        Case 38 ' Up
            If nlineagrid > 1 Then
                EditarLinea False
                nlineagrid = nlineagrid - 1
               EditarLinea True
            End If
        
        Case 40 ' Down
            If nlineagrid <= 100 Then
                '(gridDetalle.Rows - 2) Then
                EditarLinea False
                nlineagrid = nlineagrid + 1
                EditarLinea True
            Else
                MsgBox "Se ha llegado al final del comprobante", vbOKOnly + vbInformation, "Atenciom"
            End If
            
  
    End Select
End Sub




'Private Function totalok()
'    Dim p As Integer
    
'    For p = 1 To Me.gridDetalle.Rows - 1
        
'        If Trim$(Me.gridDetalle.TextMatrix(p, 8)) <> "" And Trim$(Me.gridDetalle.TextMatrix(p, 1)) <> "" Then
'            If IsNumeric(Me.gridDetalle.TextMatrix(p, 8)) = True Then
'                Me.txtpeso.text = CDbl(Me.txtpeso.text) + CDbl(Me.gridDetalle.TextMatrix(p, 8))
'            End If
'        End If
'    Next
    
    'Me.txtpeso.text = ForMe.txtpeso.text, sfmtNUMBER)

'End Function


Private Sub txtImportec_GotFocus()
    txtImportec.Text = 0
    txtImportec.SelStart = 0
    txtImportec.SelLength = Len(txtImportec.Text)
End Sub

Private Sub txtImportec_KeyPress(KeyAscii As Integer)
If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then
ElseIf KeyAscii = 13 Then
    KeyAscii = 0
    cmdGrabar.SetFocus
Else
    KeyAscii = 0
End If
End Sub

Private Sub txtTicket_KeyPress(KeyAscii As Integer)

KeyAscii = 0

End Sub
