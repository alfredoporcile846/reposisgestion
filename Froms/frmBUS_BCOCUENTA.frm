VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmBUS_BCOCUENTA 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Banco - cuenta"
   ClientHeight    =   7095
   ClientLeft      =   7965
   ClientTop       =   2715
   ClientWidth     =   5460
   Icon            =   "frmBUS_BCOCUENTA.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7095
   ScaleWidth      =   5460
   Begin VB.CommandButton Btnsalir 
      Cancel          =   -1  'True
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   705
      Left            =   4560
      Picture         =   "frmBUS_BCOCUENTA.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   5640
      Width           =   900
   End
   Begin MSComctlLib.ListView ListView1 
      Height          =   4095
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   5415
      _ExtentX        =   9551
      _ExtentY        =   7223
      View            =   3
      LabelEdit       =   1
      MultiSelect     =   -1  'True
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      AllowReorder    =   -1  'True
      FullRowSelect   =   -1  'True
      GridLines       =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      Appearance      =   1
      MousePointer    =   4
      NumItems        =   3
      BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Object.Width           =   0
      EndProperty
      BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   1
         Text            =   "Codigo"
         Object.Width           =   0
      EndProperty
      BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   2
         Text            =   "Descripcion"
         Object.Width           =   7937
      EndProperty
   End
   Begin MSComctlLib.ListView ListView2 
      Height          =   1455
      Left            =   0
      TabIndex        =   2
      Top             =   4200
      Width           =   5415
      _ExtentX        =   9551
      _ExtentY        =   2566
      View            =   3
      LabelEdit       =   1
      MultiSelect     =   -1  'True
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      AllowReorder    =   -1  'True
      FullRowSelect   =   -1  'True
      GridLines       =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      Appearance      =   1
      MousePointer    =   4
      NumItems        =   4
      BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Object.Width           =   0
      EndProperty
      BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   1
         Text            =   "Codigo"
         Object.Width           =   0
      EndProperty
      BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   2
         Text            =   "Nro. de cuenta"
         Object.Width           =   5292
      EndProperty
      BeginProperty ColumnHeader(4) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   3
         Text            =   "Tipo"
         Object.Width           =   2822
      EndProperty
   End
   Begin VB.Label lbldestino 
      BorderStyle     =   1  'Fixed Single
      Height          =   375
      Left            =   240
      TabIndex        =   3
      Top             =   6000
      Visible         =   0   'False
      Width           =   2655
   End
End
Attribute VB_Name = "frmBUS_BCOCUENTA"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Option Explicit






Private Sub BtnSalir_Click()

Unload Me
End Sub

Private Sub Form_Load()

CenterWin Me

'Set Conn = New ADODB.Connection

'Conn.ConnectionString = Connect
'Conn.Open
'Call Cargarlist



Call Cargarlist




    Call PieDeFormulario(Me)
End Sub

Private Sub Form_Unload(Cancel As Integer)
    
    On Error Resume Next
    'Conn.Close

End Sub






Private Sub Cargarlist()
    
    Dim sql As String
    Dim indice As Integer
    
    Dim conn As New ADODB.Connection
    Set conn = New ADODB.Connection
    
    
    Dim rs As New ADODB.Recordset
    Set rs = New ADODB.Recordset

    
    conn.ConnectionString = Connect
    conn.Open

    
    
    
    
    sql = " SELECT Bancos.Codigo, Bancos.Descripcion, Bancos.CodCta, Bancos.Cuenta " & _
          " From Bancos ORDER BY Bancos.Descripcion "
    
    
    rs.Open sql, conn, adOpenStatic, adLockOptimistic
    
    If (rs.BOF And rs.EOF) = False Then
        rs.MoveFirst
        indice = 1
        ListView1.ListItems.Clear
        Do While Not rs.EOF
            ListView1.ListItems.Add , , 0
            
            ListView1.ListItems(indice).SubItems(1) = rs.Fields!Codigo
            ListView1.ListItems(indice).SubItems(2) = rs.Fields!Descripcion
            
            rs.MoveNext
            indice = indice + 1
        Loop
        ListView1.Refresh
    Else
        ListView1.ListItems.Clear
    End If
    
    rs.Close
    
    conn.Close

    
    
End Sub







Private Sub ListView1_Click()



Call Cargarlistctabaco(CLng(Me.ListView1.SelectedItem.SubItems(1)))



End Sub

Private Sub ListView1_DblClick()


'If OPIMPRIMIR = "TCJUSTC" Then
'    With FormJUSTIFICANTECONSULTA
'        .lblIDtipoconsulta.Caption = Me.ListView1.SelectedItem.SubItems(1)
'        .txttipodeconsulta.Text = Me.ListView1.SelectedItem.SubItems(3)
'    End With
'    Unload Me
'End If




End Sub























Private Sub Cargarlistctabaco(Id As Long)
    
    Dim sql As String
    Dim indice As Integer
    
    Dim conn As New ADODB.Connection
    Set conn = New ADODB.Connection
    
    
    Dim rs As New ADODB.Recordset
    Set rs = New ADODB.Recordset

    
    conn.ConnectionString = Connect
    conn.Open

    sql = " SELECT CuentasBancarias.Codigo, CuentasBancarias.NumeroDeCuenta, CuentasBancarias.TipoCuenta, CuentasBancarias.CodigoBanco " & _
          " From CuentasBancarias WHERE  CuentasBancarias.CodigoBanco = " & Id
    
    
    rs.Open sql, conn, adOpenStatic, adLockOptimistic
    
    With ListView2
        If (rs.BOF And rs.EOF) = False Then
            rs.MoveFirst
            indice = 1
            .ListItems.Clear
            Do While Not rs.EOF
                .ListItems.Add , , 0
                .ListItems(indice).SubItems(1) = rs.Fields!Codigo
                .ListItems(indice).SubItems(2) = rs.Fields!NumeroDeCuenta
                .ListItems(indice).SubItems(3) = rs.Fields!TipoCuenta
                rs.MoveNext
                indice = indice + 1
            Loop
            .Refresh
        Else
            .ListItems.Clear
        End If
    
    End With
    
    rs.Close
    conn.Close

    
    
End Sub










Private Sub ListView2_DblClick()


Call Muestradatos




End Sub









Private Sub Muestradatos()
    
    
If Me.lbldestino.Caption = "ADDBCO_RC" Then
    
    With frmINGACREDITAbaco
        
        .lbldetallebancocuenta.Caption = Me.ListView1.SelectedItem.SubItems(2) & " - " & Me.ListView2.SelectedItem.SubItems(2)
        .idbanco.Caption = Me.ListView1.SelectedItem.SubItems(1)
        .idctabanco.Caption = Me.ListView2.SelectedItem.SubItems(1)
        
    End With
    Unload Me

ElseIf lbldestino.Caption = "ExtractoBCO" Then


    With frmextracto
        
        .lbldetallebancocuenta.Caption = Me.ListView1.SelectedItem.SubItems(2) & " - " & Me.ListView2.SelectedItem.SubItems(2)
        
        .idbanco.Caption = Me.ListView1.SelectedItem.SubItems(1)
        
        .idctabanco.Caption = Me.ListView2.SelectedItem.SubItems(1)
        
    End With
    Unload Me




ElseIf lbldestino.Caption = "Bus_BcoDeposito" Then


    With frmdepositos
        
        
        .lblcodbanco.Caption = Me.ListView1.SelectedItem.SubItems(1)
        
        .lblnombrebanco.Caption = Me.ListView1.SelectedItem.SubItems(2)
        
        .lblnombCuentabco.Caption = Me.ListView2.SelectedItem.SubItems(2)
        
        
        '.lbldetallebancocuenta.Caption = Me.ListView1.SelectedItem.SubItems(2) & " - " & Me.ListView2.SelectedItem.SubItems(2)
        
        .idbanco.Caption = Me.ListView1.SelectedItem.SubItems(1)
        
        .idctabanco.Caption = Me.ListView2.SelectedItem.SubItems(1)
        
    End With
    Unload Me





ElseIf lbldestino.Caption = "Bus_BcoExtracciones" Then


    With frmBcoExtracciones
        
        
        .lblcodbanco.Caption = Me.ListView1.SelectedItem.SubItems(1)
        
        .lblnombrebanco.Caption = Me.ListView1.SelectedItem.SubItems(2)
        
        .lblnombCuentabco.Caption = Me.ListView2.SelectedItem.SubItems(2)
        
        
        '.lbldetallebancocuenta.Caption = Me.ListView1.SelectedItem.SubItems(2) & " - " & Me.ListView2.SelectedItem.SubItems(2)
        
        .idbanco.Caption = Me.ListView1.SelectedItem.SubItems(1)
        
        .idctabanco.Caption = Me.ListView2.SelectedItem.SubItems(1)
        
    End With
    Unload Me


















ElseIf lbldestino.Caption = "Bus_BcoDepositoBUSQ" Then
     With frmdepositos
        
        .lbldetallebancocuentabusq.Caption = Me.ListView1.SelectedItem.SubItems(2) & " - " & Me.ListView2.SelectedItem.SubItems(2)
        .lblidBcobus.Caption = Me.ListView1.SelectedItem.SubItems(1)
        .lblidctabancobusq.Caption = Me.ListView2.SelectedItem.SubItems(1)
        
    End With
    Unload Me




ElseIf lbldestino.Caption = "ADDBCO_OP" Then
    
    With frmPAGOXDEBITOBANCO
        .lbldetallebancocuenta.Caption = Me.ListView1.SelectedItem.SubItems(2) & " - " & Me.ListView2.SelectedItem.SubItems(2)
        .idbanco.Caption = Me.ListView1.SelectedItem.SubItems(1)
        .idctabanco.Caption = Me.ListView2.SelectedItem.SubItems(1)
    End With
    Unload Me







ElseIf lbldestino.Caption = "ADDBCO_OPCHEQUE" Then
    
    With frmordpagocheques
        
        '.lbldetallebancocuenta.Caption = Me.ListView1.SelectedItem.SubItems(2) & " - " & Me.ListView2.SelectedItem.SubItems(2)
        
        .lblcodbanco.Caption = Me.ListView1.SelectedItem.SubItems(1)
        .lblnombrebanco.Caption = Me.ListView1.SelectedItem.SubItems(2)
        .lblcuentabco.Caption = Me.ListView2.SelectedItem.SubItems(2)
        .idbanco.Caption = Me.ListView1.SelectedItem.SubItems(1)
        .idctabanco.Caption = Me.ListView2.SelectedItem.SubItems(1)
    
    End With
    Unload Me












End If
    
    
    'frmordpagocheques
    
    
    
    
    
    
    
End Sub







