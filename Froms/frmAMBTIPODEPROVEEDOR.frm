VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmAMBTIPODEPROVEEDOR 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Tipo de Proveedor"
   ClientHeight    =   5880
   ClientLeft      =   6510
   ClientTop       =   3075
   ClientWidth     =   6465
   Icon            =   "frmAMBTIPODEPROVEEDOR.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5880
   ScaleWidth      =   6465
   Begin VB.Frame Frame2 
      Height          =   4935
      Left            =   0
      TabIndex        =   9
      Top             =   360
      Width           =   5295
      Begin MSComctlLib.ListView ListView1 
         Height          =   4695
         Left            =   120
         TabIndex        =   0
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
   Begin VB.TextBox txtdescripcion 
      Height          =   315
      Left            =   120
      TabIndex        =   8
      Top             =   0
      Width           =   5055
   End
   Begin VB.Frame Frame1 
      Height          =   3165
      Left            =   5400
      TabIndex        =   1
      Top             =   360
      Width           =   975
      Begin VB.CommandButton btnAlta 
         Caption         =   "Alta"
         Height          =   600
         Left            =   60
         Picture         =   "frmAMBTIPODEPROVEEDOR.frx":0442
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   120
         Width           =   870
      End
      Begin VB.CommandButton btnBaja 
         Caption         =   "Eliminar"
         Height          =   600
         Left            =   60
         Picture         =   "frmAMBTIPODEPROVEEDOR.frx":09CC
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   1320
         Width           =   870
      End
      Begin VB.CommandButton btnModificacion 
         Caption         =   "Modificar"
         Height          =   600
         Left            =   60
         Picture         =   "frmAMBTIPODEPROVEEDOR.frx":0B16
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   720
         Width           =   870
      End
      Begin VB.CommandButton btnGuardar 
         Caption         =   "Guardar"
         Height          =   600
         Left            =   60
         Picture         =   "frmAMBTIPODEPROVEEDOR.frx":0C60
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   1920
         Width           =   870
      End
      Begin VB.CommandButton btnCancelar 
         Cancel          =   -1  'True
         Caption         =   "Cerrar"
         Height          =   600
         Left            =   60
         Picture         =   "frmAMBTIPODEPROVEEDOR.frx":0DAA
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   2520
         Width           =   870
      End
      Begin VB.Label lblFlato 
         BackStyle       =   0  'Transparent
         Height          =   255
         Left            =   7200
         TabIndex        =   7
         Top             =   480
         Width           =   975
      End
   End
   Begin VB.Label lblestadodestino 
      BorderStyle     =   1  'Fixed Single
      Height          =   255
      Left            =   120
      TabIndex        =   10
      Top             =   6000
      Width           =   3255
   End
End
Attribute VB_Name = "frmAMBTIPODEPROVEEDOR"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Dim Conn As New ADODB.Connection




Const xSQL = " SELECT TipoProveedor.Id, TipoProveedor.Descripcion From TipoProveedor ORDER BY TipoProveedor.Descripcion"



Dim Rs As New ADODB.Recordset


Dim lNew As Boolean
Dim lFirstActivate As Boolean
Dim vcodigo As Integer
Dim rutaimg As String

Dim modif As Boolean


Dim lInEdit As Boolean

Dim idt As Long





Private Sub btnAlta_Click()


    If ADONew(Rs) Then
        ResetVars
        Call EnableEdit(True)
    End If


End Sub

Private Sub btnBaja_Click()

Rs.Find "Id= " & idt
'rsvendedores.Find " Codigo = " & Int(lblcodigovendedor.Caption)
If ADODel(Rs) Then
    'Call EnableEdit(True)
End If

Call Cargarlist
Call EnableEdit(False)

Rs.Close
Set Rs = New ADODB.Recordset
Rs.Open xSQL, Conn, adOpenDynamic, adLockOptimistic







End Sub

Private Sub btncancelar_Click()
    If lInEdit Then
        ADOCancel Rs
        EnableEdit False
    Else
        Conn.Close
        Unload Me
    End If
End Sub


Private Sub btnGuardar_Click()

Dim sMsg As String
    
    sMsg = ""
    If Me.txtdescripcion.Text = "" Then
        sMsg = sMsg & Chr(13) & " - Descripcion "
    End If
    
    
    
    
    If sMsg <> "" Then
        sMsg = "Faltan  datos " & sMsg
        MsgBox sMsg, vbInformation, "Atencion"
        Exit Sub
    
    Else
        Call GuardarRegistro
        If ADOSave(Rs) Then
            EnableEdit False
        End If
        Call Cargarlist
    End If

    



End Sub

Private Sub btnModificacion_Click()
    
    'If ADOEdit(Rs) Then
    '    EnableEdit True
    'End If




End Sub

Private Sub Form_Activate()

If Me.lblestadodestino.Caption = "ABMPROV" Then
    frmProveedores.lbltipoproveedor.BackColor = &HC0FFC0
End If


End Sub

Private Sub Form_Load()




Call CenterWin(Me)

Set Conn = New ADODB.Connection
Conn.ConnectionString = Connect
Conn.Open
Set Rs = New ADODB.Recordset
Rs.Open xSQL, Conn, adOpenDynamic, adLockOptimistic
Call Cargarlist
EnableEdit False






    Call PieDeFormulario(Me)
End Sub



Private Sub Cargarlist()
    Dim Indice As Integer
    Dim RSlista As New ADODB.Recordset
    
    
    RSlista.Open " SELECT TipoProveedor.Id, " & _
                 " TipoProveedor.Descripcion From TipoProveedor " & _
                 " ORDER BY TipoProveedor.Descripcion ", Conn, adOpenDynamic, adLockOptimistic

    
    
    
    
    
    
    If (RSlista.BOF And RSlista.EOF) = False Then
        RSlista.MoveFirst
        Indice = 1
        ListView1.ListItems.Clear
        Do While Not RSlista.EOF
            ListView1.ListItems.Add , , "" 'RSlista.Fields("id").Value
            ListView1.ListItems(Indice).SubItems(1) = RSlista.Fields!ID
            ListView1.ListItems(Indice).SubItems(2) = RSlista.Fields!Descripcion
            RSlista.MoveNext
            Indice = Indice + 1
        Loop
        ListView1.Refresh
        RSlista.Close
    Else
        ListView1.ListItems.Clear
    End If
       
                 
End Sub










Function EnableEdit(lEdit As Boolean)
    lInEdit = lEdit
    
    
    
    
    
    Me.txtdescripcion.Visible = lEdit
    
    Frame2.Enabled = Not lEdit
    
    
    
    
    btnAlta.Enabled = Not lEdit
    btnBaja.Enabled = Not lEdit
    btnModificacion.Enabled = Not lEdit
    btnGuardar.Enabled = lEdit
    btnCancelar.Caption = IIf(lEdit, "Cancelar", "Cerrar")


End Function


Private Sub ResetVars()
    Me.txtdescripcion.Text = ""
End Sub


Private Sub GuardarRegistro()
    
Rs.Fields("Descripcion").Value = Me.txtdescripcion.Text



End Sub


Private Sub Form_Unload(Cancel As Integer)
    lblestadodestino.Caption = ""
End Sub

Private Sub ListView1_Click()


idt = Me.ListView1.SelectedItem.SubItems(1)

End Sub

Private Sub ListView1_DblClick()
    
    
    If Me.lblestadodestino.Caption = "ABMPROV" Then
        With frmProveedores
            .lblidtipoproveedor.Caption = Me.ListView1.SelectedItem.SubItems(1)
            .lbltipoproveedor.Caption = Me.ListView1.SelectedItem.SubItems(2)
        End With
    
    End If


    
    
    'frmABMFICHADEPRODUCTOS.Lbltipodeproducto.Caption = Me.ListView1.SelectedItem.SubItems(2)
    'frmABMFICHADEPRODUCTOS.Lblcodtipo.Caption = Me.ListView1.SelectedItem.SubItems(1)
    Unload Me




End Sub

'Private Sub txtdescprovincia_KeyPress(KeyAscii As Integer)
'Dim f As String
'f = UCase(Chr(KeyAscii))
'KeyAscii = Asc(f)
'End Sub



Private Sub ListView1_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then
        KeyAscii = 0
        If Me.lblestadodestino.Caption = "ABMPROV" Then
            With frmProveedores
                .lblidtipoproveedor.Caption = Me.ListView1.SelectedItem.SubItems(1)
                .lbltipoproveedor.Caption = Me.ListView1.SelectedItem.SubItems(2)
            End With
            Unload Me
        End If
    End If



End Sub
