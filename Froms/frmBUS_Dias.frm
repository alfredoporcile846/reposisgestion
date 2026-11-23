VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmBUS_Dias 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Dias"
   ClientHeight    =   4305
   ClientLeft      =   4815
   ClientTop       =   2850
   ClientWidth     =   4755
   Icon            =   "frmBUS_Dias.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4305
   ScaleWidth      =   4755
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
      Left            =   5040
      Picture         =   "frmBUS_Dias.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   1200
      Width           =   900
   End
   Begin MSComctlLib.ListView ListView1 
      Height          =   4215
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   4695
      _ExtentX        =   8281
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
      NumItems        =   3
      BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Text            =   "ID"
         Object.Width           =   0
      EndProperty
      BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   1
         Text            =   "CODIGO"
         Object.Width           =   1764
      EndProperty
      BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   2
         Text            =   "Descripcion"
         Object.Width           =   4410
      EndProperty
   End
End
Attribute VB_Name = "frmBUS_Dias"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Option Explicit


Dim conn As New ADODB.Connection



Private Sub btnSalir_Click()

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
    Dim Indice As Integer
    Dim RS As New ADODB.Recordset
    
    
    'sql = " SELECT Vendedor.Codigo, Vendedor.Nombre, Vendedor.Apellido From Vendedor ORDER BY Vendedor.Codigo "
    
    
    
    sql = " SELECT Dias.Id, Dias.Descripcion From Dias ORDER BY Dias.Id "
    RS.Open sql, conn, adOpenStatic, adLockOptimistic
    
    If (RS.BOF And RS.EOF) = False Then
        RS.MoveFirst
        Indice = 1
        ListView1.ListItems.Clear
        Do While Not RS.EOF
            ListView1.ListItems.Add , , 0
            ListView1.ListItems(Indice).SubItems(1) = RS.Fields!id
            ListView1.ListItems(Indice).SubItems(2) = RS.Fields!Descripcion
            
            'ListView1.ListItems(Indice).SubItems(3) = IIf(IsNull(RS.Fields!Apellido), "", RS.Fields!Apellido)
            
            RS.MoveNext
            Indice = Indice + 1
        Loop
        ListView1.Refresh
    Else
        ListView1.ListItems.Clear
    End If
    
    RS.Close
    
End Sub







Private Sub ListView1_DblClick()

If OPIMPRIMIR = "ADDVORLIST" Then
    frmVTAXPXVENDEDOR.lblcodvendedor.Caption = Me.ListView1.SelectedItem.SubItems(1)
    frmVTAXPXVENDEDOR.lblnombvendedor.Caption = Me.ListView1.SelectedItem.SubItems(2)
    Unload Me


ElseIf OPIMPRIMIR = "DIA_ABM_CLIENTE" Then
    With frmABMCLIENTES
        .iddia.Caption = Me.ListView1.SelectedItem.SubItems(1)
        .lblnombdia.Caption = Me.ListView1.SelectedItem.SubItems(2)
    End With

    Unload Me


ElseIf OPIMPRIMIR = "Add_DIA_Balance" Then
    With FormBALANCEDEUDORESCLIENTESXCODIGO
        .iddia.Caption = Me.ListView1.SelectedItem.SubItems(1)
        .lblnombdia.Caption = Me.ListView1.SelectedItem.SubItems(2)
    End With

    Unload Me




End If




End Sub




