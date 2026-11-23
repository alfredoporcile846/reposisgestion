VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmAMBBancos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Actualización de Bancos"
   ClientHeight    =   5685
   ClientLeft      =   3450
   ClientTop       =   2775
   ClientWidth     =   6645
   Icon            =   "frmAMBBancos.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5685
   ScaleWidth      =   6645
   Begin VB.Frame Frame2 
      Height          =   5055
      Left            =   0
      TabIndex        =   8
      Top             =   480
      Width           =   5295
      Begin MSComctlLib.ListView ListView1 
         Height          =   4695
         Left            =   120
         TabIndex        =   9
         Top             =   120
         Width           =   5055
         _ExtentX        =   8916
         _ExtentY        =   8281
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
            Text            =   "DESCRIPCION"
            Object.Width           =   5997
         EndProperty
      End
   End
   Begin VB.TextBox txtdescprovincia 
      Height          =   315
      Left            =   120
      TabIndex        =   7
      Top             =   120
      Width           =   5055
   End
   Begin VB.Frame Frame1 
      Height          =   3165
      Left            =   5520
      TabIndex        =   0
      Top             =   480
      Width           =   975
      Begin VB.CommandButton btnAlta 
         Caption         =   "Alta"
         Height          =   600
         Left            =   60
         Picture         =   "frmAMBBancos.frx":0442
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   120
         Width           =   870
      End
      Begin VB.CommandButton btnBaja 
         Caption         =   "Eliminar"
         Height          =   600
         Left            =   60
         Picture         =   "frmAMBBancos.frx":09CC
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   1320
         Width           =   870
      End
      Begin VB.CommandButton btnModificacion 
         Caption         =   "Modificar"
         Height          =   600
         Left            =   60
         Picture         =   "frmAMBBancos.frx":0B16
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   720
         Width           =   870
      End
      Begin VB.CommandButton btnGuardar 
         Caption         =   "Guardar"
         Height          =   600
         Left            =   60
         Picture         =   "frmAMBBancos.frx":0C60
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   1920
         Width           =   870
      End
      Begin VB.CommandButton btnCancelar 
         Cancel          =   -1  'True
         Caption         =   "Cerrar"
         Height          =   600
         Left            =   60
         Picture         =   "frmAMBBancos.frx":0DAA
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   2520
         Width           =   870
      End
      Begin VB.Label lblFlato 
         BackStyle       =   0  'Transparent
         Height          =   255
         Left            =   7200
         TabIndex        =   6
         Top             =   480
         Width           =   975
      End
   End
End
Attribute VB_Name = "frmAMBBancos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit


Dim conn As New ADODB.Connection

Const Allprovincias = " SELECT Codigo, Descripcion FROM  Bancos   ORDER BY Descripcion "

Dim rs As New ADODB.Recordset


Dim lNew As Boolean
Dim lFirstActivate As Boolean
Dim vcodigo As Integer
Dim rutaimg As String

Dim modif As Boolean


Dim lInEdit As Boolean


Dim idt As Long





Private Sub btnAlta_Click()


    If ADONew(rs) Then
        ResetVars
        Call EnableEdit(True)
    End If


End Sub

Private Sub btnBaja_Click()



rs.Find "Codigo= " & idt
'rsvendedores.Find " Codigo = " & Int(lblcodigovendedor.Caption)
If ADODel(rs) Then
    'Call EnableEdit(True)
End If

Call Cargarlist
Call EnableEdit(False)

rs.Close
Set rs = New ADODB.Recordset
rs.Open Allprovincias, conn, adOpenDynamic, adLockOptimistic



End Sub

Private Sub btnCancelar_Click()
    If lInEdit Then
        ADOCancel rs
        EnableEdit False
    Else
        conn.Close
        Unload Me
    End If
End Sub


Private Sub btnGuardar_Click()

Dim sMsg As String
sMsg = ""
    

If Me.txtdescprovincia.Text = "" Then
    sMsg = sMsg & Chr(13) & "- Nombre del Banco "
End If

If sMsg <> "" Then
    sMsg = "Faltan  datos " & sMsg
    MsgBox sMsg, vbInformation, "Atencion"
    Exit Sub
Else
    If modif = True Then
        If ADOEdit(rs) Then
            'Call EnableEdit(True)
        End If
        Call Cargarlist
        Call EnableEdit(False)
        rs.Close
        Set rs = New ADODB.Recordset
        rs.Open Allprovincias, conn, adOpenDynamic, adLockOptimistic
    Else
        Call GuardarRegistro
        If ADOSave(rs) Then
            EnableEdit False
        End If
        Call Cargarlist
    End If
End If

    


End Sub

Private Sub btnModificacion_Click()
    



rs.Find "Codigo= " & idt
Call EnableEdit(True)

Me.txtdescprovincia.Text = Me.ListView1.SelectedItem.SubItems(2)
    









End Sub

Private Sub Form_Load()


CenterWin Me

Set conn = New ADODB.Connection

conn.ConnectionString = Connect
conn.Open


Set rs = New ADODB.Recordset

rs.Open Allprovincias, conn, adOpenDynamic, adLockOptimistic



Call Cargarlist
EnableEdit False







    Call PieDeFormulario(Me)
End Sub



Private Sub Cargarlist()
    Dim indice As Integer
    Dim RSlista As New ADODB.Recordset
    
    RSlista.Open " SELECT  Codigo, Descripcion FROM Bancos " & _
                 " ORDER BY Codigo ", conn, adOpenDynamic, adLockOptimistic
                 
                 
    If (RSlista.BOF And RSlista.EOF) = False Then
        RSlista.MoveFirst
        indice = 1
        ListView1.ListItems.Clear
        Do While Not RSlista.EOF
            ListView1.ListItems.Add , , "" 'RSlista.Fields("id").Value
            ListView1.ListItems(indice).SubItems(1) = RSlista.Fields("Codigo").Value
            ListView1.ListItems(indice).SubItems(2) = RSlista.Fields("Descripcion").Value
            RSlista.MoveNext
            indice = indice + 1
        Loop
        ListView1.Refresh
        RSlista.Close
    Else
        ListView1.ListItems.Clear
    End If
       
                 
End Sub










Function EnableEdit(lEdit As Boolean)
    lInEdit = lEdit
    
    
    
    txtdescprovincia.Visible = lEdit
    
    Frame2.Enabled = Not lEdit
    
    
    
    
    btnAlta.Enabled = Not lEdit
    btnBaja.Enabled = Not lEdit
    btnModificacion.Enabled = Not lEdit
    btnGuardar.Enabled = lEdit
    btnCancelar.Caption = IIf(lEdit, "Cancelar", "Cerrar")


End Function


Private Sub ResetVars()
    Me.txtdescprovincia.Text = ""
End Sub


Private Sub GuardarRegistro()
    
rs.Fields("Descripcion").Value = UCase(Me.txtdescprovincia.Text)



End Sub


Private Sub ListView1_Click()

idt = Me.ListView1.SelectedItem.SubItems(1)


End Sub

Private Sub ListView1_DblClick()

If OPIMPRIMIR = "ADDBANCOCHEQUE" Then
    frmordpagocheques.lblcodbanco.Caption = Me.ListView1.SelectedItem.SubItems(1)
    frmordpagocheques.lblnombrebanco.Caption = Me.ListView1.SelectedItem.SubItems(2)

ElseIf OPIMPRIMIR = "ADDBANCODEPOSITO" Then
    frmdepositos.lblcodbanco.Caption = Me.ListView1.SelectedItem.SubItems(1)
    frmdepositos.lblnombrebanco.Caption = Me.ListView1.SelectedItem.SubItems(2)


ElseIf OPIMPRIMIR = "" Then
    frmAMBCUENTASDEBANCO.lblcodigobanco.Caption = Me.ListView1.SelectedItem.SubItems(1)
    frmAMBCUENTASDEBANCO.lblnombrebanco.Caption = Me.ListView1.SelectedItem.SubItems(2)

ElseIf OPIMPRIMIR = "Bco_Reci" Then
    With FormRECIBOS
        .txtbanco.Text = Me.ListView1.SelectedItem.SubItems(2)
    End With
End If
    
Unload Me


End Sub

Private Sub txtdescprovincia_KeyPress(KeyAscii As Integer)

Dim f As String
f = UCase(Chr(KeyAscii))
KeyAscii = Asc(f)



End Sub
