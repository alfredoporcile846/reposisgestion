VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form FormIngNroCheque 
   Appearance      =   0  'Flat
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Ingresar Cheque a la Tabla"
   ClientHeight    =   6960
   ClientLeft      =   7170
   ClientTop       =   2370
   ClientWidth     =   8775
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
   Icon            =   "Ingnroch.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   6960
   ScaleWidth      =   8775
   Begin VB.TextBox txtnrointernoch 
      Height          =   285
      Left            =   3240
      TabIndex        =   7
      Top             =   600
      Width           =   1935
   End
   Begin VB.CommandButton btnAdd 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Cancel          =   -1  'True
      Caption         =   "&Agregar"
      Height          =   375
      Left            =   6240
      TabIndex        =   6
      Top             =   6480
      Width           =   1215
   End
   Begin MSFlexGridLib.MSFlexGrid grdcheques 
      Height          =   975
      Left            =   10200
      TabIndex        =   4
      Top             =   600
      Width           =   2775
      _ExtentX        =   4895
      _ExtentY        =   1720
      _Version        =   393216
   End
   Begin VB.CommandButton btnCancelar 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "&Cerrar"
      Height          =   375
      Left            =   7440
      TabIndex        =   2
      Top             =   6480
      Width           =   1215
   End
   Begin VB.TextBox TextIngNroCheque 
      Height          =   285
      Left            =   120
      TabIndex        =   0
      Top             =   600
      Width           =   1935
   End
   Begin MSComctlLib.ListView Grd 
      Height          =   5415
      Left            =   120
      TabIndex        =   5
      Top             =   960
      Width           =   8535
      _ExtentX        =   15055
      _ExtentY        =   9551
      View            =   3
      LabelEdit       =   1
      MultiSelect     =   -1  'True
      LabelWrap       =   0   'False
      HideSelection   =   0   'False
      Checkboxes      =   -1  'True
      FullRowSelect   =   -1  'True
      GridLines       =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      BorderStyle     =   1
      Appearance      =   1
      NumItems        =   7
      BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Object.Width           =   706
      EndProperty
      BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   1
         Object.Width           =   0
      EndProperty
      BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   2
         Object.Tag             =   "cTexto"
         Text            =   "Fecha"
         Object.Width           =   2117
      EndProperty
      BeginProperty ColumnHeader(4) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   3
         Object.Tag             =   "cTexto"
         Text            =   "Banco"
         Object.Width           =   3175
      EndProperty
      BeginProperty ColumnHeader(5) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Alignment       =   1
         SubItemIndex    =   4
         Text            =   "Numero"
         Object.Width           =   2469
      EndProperty
      BeginProperty ColumnHeader(6) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Alignment       =   1
         SubItemIndex    =   5
         Text            =   "Nro Interno"
         Object.Width           =   1764
      EndProperty
      BeginProperty ColumnHeader(7) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Alignment       =   1
         SubItemIndex    =   6
         Text            =   "Importe"
         Object.Width           =   2469
      EndProperty
   End
   Begin VB.Label lbldestinofrom 
      BorderStyle     =   1  'Fixed Single
      Height          =   255
      Left            =   1080
      TabIndex        =   9
      Top             =   7440
      Width           =   3615
   End
   Begin VB.Label Label2 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      Caption         =   "Nro. Interno:"
      ForeColor       =   &H80000008&
      Height          =   195
      Left            =   3240
      TabIndex        =   8
      Top             =   360
      Width           =   1095
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      Caption         =   "Cheques en cartera a la fecha"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   300
      Left            =   120
      TabIndex        =   3
      Top             =   0
      Width           =   3675
   End
   Begin VB.Label Label1 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      Caption         =   "Ingrese un Número de Cheque:"
      ForeColor       =   &H80000008&
      Height          =   195
      Left            =   120
      TabIndex        =   1
      Top             =   360
      Width           =   2655
   End
End
Attribute VB_Name = "FormIngNroCheque"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim bolInitSQl As Boolean
Dim conn As New ADODB.Connection
Dim lFirstActivate As Boolean




Private Sub Acepto()

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset
Dim sql As String
    
'Verifica que el cheque a ingresar exista
sql = "select * from chequexreci where NroCheque='" & grdcheques.TextMatrix(grdcheques.Row, 3) & "'"
rs.Open sql, conn, adLockOptimistic
If (rs.BOF And rs.EOF) = False Then
    frmdepositos.gridcheques.Rows = frmdepositos.gridcheques.Rows + 1
    frmdepositos.gridcheques.Row = frmdepositos!gridcheques.Rows - 1
    frmdepositos.gridcheques.Col = 0
    frmdepositos.gridcheques.Text = rs!Id
    frmdepositos.gridcheques.Col = 1
    frmdepositos.gridcheques.Text = rs!NroCheque
    frmdepositos.gridcheques.Col = 2
    frmdepositos.gridcheques.Text = IIf(IsNull(rs!fecha), "", rs!fecha)
    frmdepositos.gridcheques.Col = 3
    frmdepositos.gridcheques.Text = rs!Banco
    frmdepositos.gridcheques.Col = 4
    frmdepositos.gridcheques.ColAlignment(4) = 1
    frmdepositos.gridcheques.Text = Format(rs!Importe, fmtIMPORTE2)
    TextIngNroCheque.Text = ""
    rs.Close
    Unload Me
Else
    MsgBox "Número de Cheque no encontrado", 4144, "Ingreso de Cheques"
    TextIngNroCheque.SetFocus
    SendKeys "{HOME}" & "+" & "{END}"
    rs.Close
End If


End Sub

Private Sub btnAdd_Click()

If Me.Grd.ListItems.Count >= 1 Then
    If Me.lbldestinofrom.Caption = "ND" Then
        
        Call AceptolistND
        Call FormNOTASDEDEBITO.numerargrid
        Call FormNOTASDEDEBITO.SumarTotales
        
        
    Else
        Call Aceptolist2
        Call frmdepositos.TotalesBanco
        'MsgBox Me.Grd.ListItems(1).SubItems(1)
        'Unload Me
        'Me.Visible = False
    End If

End If


End Sub

Private Sub btnCancelar_Click()
'Unload Me


Me.Visible = False



End Sub

Private Sub Form_Activate()

    ' textIngNroCheque.Text = ""
    ' textIngNroCheque.SetFocus

    'If TextIngNroCheque.Text <> "" Then
    '    SendKeys "{HOME}" & "+" & "{END}"
    'End If
    
    
    
    'Call LoadCheques
    'Call LoadChequeslist

    
    If lFirstActivate Then
        lFirstActivate = False
        Call SeteoGrilla
        Call LoadCheques
        Call LoadChequeslist

    
            
            
    End If

    
    


End Sub

Private Sub Form_Load()
    bolInitSQl = False

    '**********************
    'Definir base de datos.
    '**********************
    
    
    Call CenterWin(Me)
    
    If Principal.lblflato.BorderStyle = 0 Then
        Me.BackColor = &H8000000F
        conn.ConnectionString = Connect
    Else
        Me.BackColor = &H80&
        conn.ConnectionString = Connect
    End If
    conn.Open
    
    
    lFirstActivate = True

    
 
   
    Call PieDeFormulario(Me)
End Sub

Private Sub Form_Unload(Cancel As Integer)


    On Error Resume Next
    conn.Close


End Sub

Private Sub grdCheques_DblClick()
If grdcheques.Rows > 1 Then
    Call Acepto
End If
End Sub

Private Sub LoadCheques()

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset
Dim sql As String

    ' Si no hubo modificacion en la entrada de datos de la consulta
    If bolInitSQl = True Then
        Exit Sub
    End If

    'bolInitSQl = True
    
    'Creo la lista de cheques a mostrar
    
    'ssql = ssql & " TRIM(UCASE(DESC)) LIKE   '%" & UCase(Trim(Me.txtBusdescripcion.Text)) & "%'"

    sql = "SELECT * FROM ChequexReci WHERE FechaPagDif <= '" & Format(Date, "yyyymmdd") & "'"
    sql = sql & " AND  utilizado <> 'S' "
    If TextIngNroCheque.Text <> "" Then
        sql = sql & " AND NroCheque LIKE '" & TextIngNroCheque.Text & "'"
    End If
    sql = sql & " AND flato = " & CLng(Principal.lblflato.BorderStyle) & " ORDER By NroCheque"
    
    
    rs.Open sql, conn, adLockOptimistic
    If (rs.BOF And rs.EOF) = False Then
        rs.MoveFirst
        grdcheques.Rows = 1
        Do While Not rs.EOF
            grdcheques.Rows = grdcheques.Rows + 1
            grdcheques.Row = grdcheques.Rows - 1
            grdcheques.Col = 1
            grdcheques.Text = Format(rs!FechaPagDif, "DD/MM/YY")
            grdcheques.Col = 2
            grdcheques.Text = rs!Banco
            grdcheques.Col = 3
            grdcheques.Text = rs!NroCheque
            
            'grdcheques.Col = 4
            'grdcheques.Text = Rs!NroInterno             'Format(Rs!Importe, fmtIMPORTE2)
            
            grdcheques.Col = 4
            grdcheques.Text = Format(rs!Importe, fmtIMPORTE2)
            
            
            rs.MoveNext
        Loop
    End If
    rs.Close


End Sub
Private Sub SeteoGrilla()
    grdcheques.Rows = 1
    grdcheques.Cols = 5
    grdcheques.Row = 0
    grdcheques.Col = 0: grdcheques.Text = ""
    grdcheques.Col = 1: grdcheques.Text = ""
    grdcheques.Col = 3: grdcheques.Text = ""
    grdcheques.Col = 4: grdcheques.Text = ""
    
    grdcheques.Row = 0
    grdcheques.Col = 0
    grdcheques.Text = ""
    grdcheques.ColWidth(0) = 100
    grdcheques.Col = 1
    grdcheques.Text = "Fecha "
    grdcheques.ColWidth(1) = 1000
    grdcheques.Col = 2
    grdcheques.Text = "Banco "
    grdcheques.ColWidth(2) = 2300
    grdcheques.Col = 3
    grdcheques.Text = "Número"
    grdcheques.ColWidth(3) = 1700
    grdcheques.Col = 4
    grdcheques.Text = "Importe "
    grdcheques.ColWidth(4) = 1500
    grdcheques.ColAlignment(4) = 7
End Sub



Private Sub TextIngNroCheque_Change()
    bolInitSQl = False
    'Call LoadCheques
    Call LoadChequeslist

End Sub



Private Sub LoadChequeslist()

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset
Dim sql As String

    ' Si no hubo modificacion en la entrada de datos de la consulta
    If bolInitSQl = True Then
        Exit Sub
    End If

    bolInitSQl = True
    
    'Creo la lista de cheques a mostrar
    
    'ssql = ssql & " TRIM(UCASE(DESC)) LIKE   '%" & UCase(Trim(Me.txtBusdescripcion.Text)) & "%'"
    
    
    Grd.ListItems.Clear

    If Me.lbldestinofrom.Caption = "ND" Then
        sql = "SELECT * FROM ChequexReci   WHERE  utilizado <> 'S' "
        If TextIngNroCheque.Text <> "" Then
            sql = sql & " AND NroCheque LIKE '" & TextIngNroCheque.Text & "'"
        End If
        sql = sql & " AND flato = " & CLng(Principal.lblflato.BorderStyle) & " ORDER By NroCheque"
    Else
        sql = "SELECT * FROM ChequexReci WHERE FechaPagDif <= '" & Format(Date, "yyyymmdd") & "' "
        sql = sql & " AND utilizado <> 'S' "
        If TextIngNroCheque.Text <> "" Then
            sql = sql & " AND NroCheque LIKE '" & TextIngNroCheque.Text & "' "
        End If
        sql = sql & " AND flato = " & CLng(Principal.lblflato.BorderStyle) & " ORDER By NroCheque"
    End If
    
    
    rs.Open sql, conn, adLockOptimistic
    If (rs.BOF And rs.EOF) = False Then
        rs.MoveFirst
        Do While Not rs.EOF
            With Grd.ListItems.Add(, , "")
                .SubItems(1) = rs.Fields!Id
                .SubItems(2) = Format(rs!FechaPagDif, "DD/MM/YY")
                .SubItems(3) = rs.Fields!Banco
                .SubItems(4) = rs.Fields!NroCheque
                .SubItems(5) = IIf(IsNull(rs.Fields!NroInterno), 0, rs.Fields!NroInterno)        'Format(Rs!Importe, fmtIMPORTE2)
                .SubItems(6) = Format(rs!Importe, fmtIMPORTE2)
            End With
            rs.MoveNext
            Grd.ListItems.Item(1).Selected = False
        Loop
    End If
    rs.Close


End Sub




Private Sub Aceptolist2()

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset
Dim sql As String
Dim i As Integer
Dim estax As Boolean
Dim i2 As Integer

For i = 1 To Me.Grd.ListItems.Count
    'Verifica que el cheque a ingresar exista
    'sql = "select * from chequexreci where NroCheque='" & grdcheques.TextMatrix(grdcheques.Row, 3) & "'"
    If Me.Grd.ListItems(i).Checked = True Then
        estax = False
        For i2 = 1 To frmdepositos.gridcheques.Rows - 1
            If frmdepositos.gridcheques.TextMatrix(i2, 0) = Me.Grd.ListItems(i).SubItems(1) Then
                estax = True
            End If
        Next i2
        
        If estax = False Then
            sql = " SELECT  * From Chequexreci " & _
                  " WHERE (((Chequexreci.ID)=  " & Me.Grd.ListItems(i).SubItems(1) & " ) AND ((Chequexreci.Utilizado)='N')) "
            
            rs.Open sql, conn, adLockOptimistic
            If (rs.BOF And rs.EOF) = False Then
                frmdepositos.gridcheques.Rows = frmdepositos.gridcheques.Rows + 1
                frmdepositos.gridcheques.Row = frmdepositos!gridcheques.Rows - 1
                frmdepositos.gridcheques.Col = 0
                frmdepositos.gridcheques.Text = rs!Id
                frmdepositos.gridcheques.Col = 1
                frmdepositos.gridcheques.Text = rs!NroCheque
                frmdepositos.gridcheques.Col = 2
                frmdepositos.gridcheques.Text = IIf(IsNull(rs!fecha), "", rs!fecha)
                frmdepositos.gridcheques.Col = 3
                frmdepositos.gridcheques.Text = rs!Banco
                frmdepositos.gridcheques.Col = 4
                frmdepositos.gridcheques.Text = Format(rs!Importe, fmtIMPORTE2)
                frmdepositos.gridcheques.ColAlignment(4) = 7
                
                frmdepositos.gridcheques.Col = 5
                frmdepositos.gridcheques.Text = IIf(IsNull(rs!NroInterno), 0, rs!NroInterno)
                
            End If
            rs.Close
        End If
    End If
Next i
TextIngNroCheque.Text = ""
End Sub

Private Sub txtnrointernoch_Change()

    bolInitSQl = False
    'Call LoadCheques
    Call LoadChequeslistnrointerno


End Sub








Private Sub LoadChequeslistnrointerno()

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset
Dim sql As String

    ' Si no hubo modificacion en la entrada de datos de la consulta
    If bolInitSQl = True Then
        Exit Sub
    End If

    bolInitSQl = True
    
    'Creo la lista de cheques a mostrar
    
    'ssql = ssql & " TRIM(UCASE(DESC)) LIKE   '%" & UCase(Trim(Me.txtBusdescripcion.Text)) & "%'"
    
    
    Grd.ListItems.Clear

    
    
    
    If Me.lbldestinofrom.Caption = "ND" Then
    
    
        sql = "SELECT * FROM ChequexReci WHERE "
        sql = sql & " (utilizado <> 'S')"
        If txtnrointernoch.Text <> "" Then
            sql = sql & " AND NroInterno = " & CDbl(txtnrointernoch.Text) & "  "
        End If
        sql = sql & " AND flato = " & CLng(Principal.lblflato.BorderStyle) & " ORDER By NroCheque "
    
    
    Else
    
        sql = "SELECT * FROM ChequexReci WHERE FechaPagDif <= '" & Format(Date, "yyyymmdd") & "'"
        sql = sql & " AND (utilizado <> 'S')"
        If txtnrointernoch.Text <> "" Then
            sql = sql & " AND NroInterno = " & CDbl(txtnrointernoch.Text) & "  "
        End If
        sql = sql & " AND flato = " & CLng(Principal.lblflato.BorderStyle) & " ORDER By NroCheque "
    
    End If

    rs.Open sql, conn, adLockOptimistic
    If (rs.BOF And rs.EOF) = False Then
        rs.MoveFirst
        Do While Not rs.EOF
            With Grd.ListItems.Add(, , "")
                .SubItems(1) = rs.Fields!Id
                .SubItems(2) = Format(rs!FechaPagDif, "DD/MM/YY")
                .SubItems(3) = rs.Fields!Banco
                .SubItems(4) = rs.Fields!NroCheque
                
                
                .SubItems(5) = IIf(IsNull(rs.Fields!NroInterno), 0, rs.Fields!NroInterno)       'Format(Rs!Importe, fmtIMPORTE2)
                .SubItems(6) = Format(rs!Importe, fmtIMPORTE2)
            
            End With
            rs.MoveNext
            Grd.ListItems.Item(1).Selected = False
        Loop
    End If
    rs.Close


End Sub





Private Sub AceptolistND()

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset
Dim sql As String
Dim i As Integer
Dim estax As Boolean
Dim i2 As Integer

Dim filalibre As Integer


For i = 1 To Me.Grd.ListItems.Count
    With FormNOTASDEDEBITO.gridDetalle
        'Verifica que el cheque a ingresar exista
        'sql = "select * from chequexreci where NroCheque='" & grdcheques.TextMatrix(grdcheques.Row, 3) & "'"
        If Me.Grd.ListItems(i).Checked = True Then
            estax = False
            For i2 = 1 To .Rows - 1
                If .TextMatrix(i2, 0) = Me.Grd.ListItems(i).SubItems(1) Then
                    estax = True
                End If
            Next i2
        
            If estax = False Then
                sql = " SELECT  * From Chequexreci " & _
                      " WHERE (((Chequexreci.ID)=  " & Me.Grd.ListItems(i).SubItems(1) & " ) AND ((Chequexreci.Utilizado)='N')) "
                rs.Open sql, conn, adLockOptimistic
                If (rs.BOF And rs.EOF) = False Then
                    filalibre = FormNOTASDEDEBITO.Nrofilalibre
                    .TextMatrix(filalibre, 0) = rs.Fields!Id
                    .TextMatrix(filalibre, 2) = "00"
                    .TextMatrix(filalibre, 3) = "Ch. Bco " & rs.Fields!Banco & " " & rs.Fields!NroCheque
                    .TextMatrix(filalibre, 4) = 1
                    .TextMatrix(filalibre, 5) = 1
                    .TextMatrix(filalibre, 7) = rs.Fields!Importe
                    .TextMatrix(filalibre, 8) = "0"
                    .TextMatrix(filalibre, 9) = "0"
                    .TextMatrix(filalibre, 10) = rs.Fields!Importe
                End If
                rs.Close
            End If
        End If
    End With
Next i
TextIngNroCheque.Text = ""
End Sub




















