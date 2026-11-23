VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmBUS_Vendedores 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Vendedores"
   ClientHeight    =   5190
   ClientLeft      =   4815
   ClientTop       =   2820
   ClientWidth     =   5475
   Icon            =   "frmBUS_Vendedores.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5190
   ScaleWidth      =   5475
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
      Picture         =   "frmBUS_Vendedores.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   4320
      Width           =   900
   End
   Begin MSComctlLib.ListView ListView1 
      Height          =   4215
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   5535
      _ExtentX        =   9763
      _ExtentY        =   7435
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
      NumItems        =   5
      BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Text            =   "..."
         Object.Width           =   0
      EndProperty
      BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   1
         Text            =   "ID"
         Object.Width           =   0
      EndProperty
      BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   2
         Text            =   "Codigo"
         Object.Width           =   1587
      EndProperty
      BeginProperty ColumnHeader(4) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   3
         Text            =   "Nombre"
         Object.Width           =   3528
      EndProperty
      BeginProperty ColumnHeader(5) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   4
         Text            =   "Apellido"
         Object.Width           =   0
      EndProperty
   End
End
Attribute VB_Name = "frmBUS_Vendedores"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Dim conn As New ADODB.Connection



Private Sub BtnSalir_Click()

Unload Me
End Sub

Private Sub Form_Load()

CenterWin Me

Set conn = New ADODB.Connection

conn.ConnectionString = Connect
conn.Open
Call Cargarlist








    Call PieDeFormulario(Me)
End Sub

Private Sub Form_Unload(Cancel As Integer)
    
    On Error Resume Next
    conn.Close

End Sub






Private Sub Cargarlist()
    
    Dim sql As String
    Dim indice As Integer
    Dim rs As New ADODB.Recordset
    
    
    sql = " SELECT  Vendedor.ID , Vendedor.Codigo, Vendedor.Nombre, Vendedor.Apellido From Vendedor ORDER BY Vendedor.Codigo "
    rs.Open sql, conn, adOpenStatic, adLockOptimistic
    
    If (rs.BOF And rs.EOF) = False Then
        rs.MoveFirst
        indice = 1
        ListView1.ListItems.Clear
        Do While Not rs.EOF
            ListView1.ListItems.Add , , 0
            ListView1.ListItems(indice).SubItems(1) = rs.Fields!Id
            ListView1.ListItems(indice).SubItems(2) = rs.Fields!Codigo
            ListView1.ListItems(indice).SubItems(3) = IIf(IsNull(rs.Fields!Nombre), "", rs.Fields!Nombre)
            'ListView1.ListItems(indice).SubItems(4) = IIf(IsNull(rs.Fields!Apellido), "", rs.Fields!Apellido)
            rs.MoveNext
            indice = indice + 1
        Loop
        ListView1.Refresh
    Else
        ListView1.ListItems.Clear
    End If
    
    rs.Close
    
End Sub







Private Sub ListView1_DblClick()

If OPIMPRIMIR = "ADDVORLIST" Then
    frmVTAXPXVENDEDOR.lblcodvendedor.Caption = Me.ListView1.SelectedItem.SubItems(1)
    frmVTAXPXVENDEDOR.lblnombvendedor.Caption = Me.ListView1.SelectedItem.SubItems(3)
    Unload Me

ElseIf OPIMPRIMIR = "Add_Ven_Balance" Then
    With FormBALANCEDEUDORESCLIENTESXCODIGO
        .LBLIDVENDEDOR.Caption = Me.ListView1.SelectedItem.SubItems(1)
        .lblvendedor.Caption = Me.ListView1.SelectedItem.SubItems(2)
    End With
    Unload Me




End If




End Sub
