VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form Formcentrodecosto 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Centro de costo"
   ClientHeight    =   5325
   ClientLeft      =   5415
   ClientTop       =   4335
   ClientWidth     =   5070
   Icon            =   "Formcentrodecosto.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5325
   ScaleWidth      =   5070
   Begin VB.Frame Frame2 
      Height          =   4935
      Left            =   0
      TabIndex        =   8
      Top             =   240
      Width           =   3855
      Begin MSComctlLib.ListView ListView1 
         Height          =   4695
         Left            =   0
         TabIndex        =   9
         Top             =   120
         Width           =   3735
         _ExtentX        =   6588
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
            Text            =   "codigo"
            Object.Width           =   0
         EndProperty
         BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   2
            Text            =   "Descripcion"
            Object.Width           =   5997
         EndProperty
      End
   End
   Begin VB.TextBox txtdescripcion 
      Height          =   315
      Left            =   0
      TabIndex        =   7
      Top             =   0
      Width           =   3855
   End
   Begin VB.Frame Frame1 
      Height          =   3405
      Left            =   3960
      TabIndex        =   0
      Top             =   240
      Width           =   975
      Begin VB.CommandButton btnAlta 
         Caption         =   "Alta"
         Height          =   600
         Left            =   60
         Picture         =   "Formcentrodecosto.frx":0442
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   120
         Width           =   870
      End
      Begin VB.CommandButton btnBaja 
         Caption         =   "Eliminar"
         Height          =   600
         Left            =   60
         Picture         =   "Formcentrodecosto.frx":09CC
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   1320
         Width           =   870
      End
      Begin VB.CommandButton btnModificacion 
         Caption         =   "Modificar"
         Height          =   600
         Left            =   60
         Picture         =   "Formcentrodecosto.frx":0B16
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   720
         Width           =   870
      End
      Begin VB.CommandButton btnGuardar 
         Caption         =   "Guardar"
         Height          =   600
         Left            =   60
         Picture         =   "Formcentrodecosto.frx":0C60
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
         Picture         =   "Formcentrodecosto.frx":0DAA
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
   Begin VB.Label lblestadodestino 
      BorderStyle     =   1  'Fixed Single
      Height          =   255
      Left            =   600
      TabIndex        =   10
      Top             =   5520
      Width           =   3255
   End
End
Attribute VB_Name = "Formcentrodecosto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Option Explicit


Dim conn As New ADODB.Connection



Const xSQL = " SELECT centrodecosto.Id, centrodecosto.Descripcion From centrodecosto ORDER BY centrodecosto.Descripcion "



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




rs.Find "Id= " & idt
'rsvendedores.Find " Codigo = " & Int(lblcodigovendedor.Caption)
If ADODel(rs) Then
    'Call EnableEdit(True)
End If

Call Cargarlist
Call EnableEdit(False)

rs.Close
Set rs = New ADODB.Recordset
rs.Open xSQL, conn, adOpenDynamic, adLockOptimistic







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
    
    If Len(Trim$(Me.txtDescripcion.Text)) = 0 Then
        sMsg = sMsg & Chr(13) & " - Descripcion "
    End If
    
    
    If modif = True Then
    
        If ADOEdit(rs) Then
            'Call EnableEdit(True)
        End If

        Call Cargarlist
        Call EnableEdit(False)

        rs.Close
        Set rs = New ADODB.Recordset
        rs.Open xSQL, conn, adOpenDynamic, adLockOptimistic

    Else
        If sMsg <> "" Then
            sMsg = "Faltan  datos " & sMsg
            MsgBox sMsg, vbInformation, "Atencion"
            Exit Sub
    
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
    
    
    
    
    
    
    
rs.Find "Id= " & idt
'rsvendedores.Find " Codigo = " & Int(lblcodigovendedor.Caption)
'If ADODel(Rs) Then
    'Call EnableEdit(True)
'End If


    Call EnableEdit(True)

    Me.txtDescripcion.Text = Me.ListView1.SelectedItem.SubItems(2)
    

    
    
    
    
    
    'If ADOEdit(rs) Then
    '    EnableEdit True
    'End If





End Sub

Private Sub Form_Activate()

'If Me.lblestadodestino.Caption = "" Then
    
'End If


End Sub

Private Sub Form_Load()




Call CenterWin(Me)

Set conn = New ADODB.Connection
conn.ConnectionString = Connect
conn.Open
Set rs = New ADODB.Recordset
rs.Open xSQL, conn, adOpenDynamic, adLockOptimistic
Call Cargarlist
EnableEdit False






    Call PieDeFormulario(Me)
End Sub



Private Sub Cargarlist()
    Dim indice As Integer
    Dim RSlista As New ADODB.Recordset
    
    'RSlista.Open " SELECT PesoKG.Id, PesoKG.PESOENGRAMOS From PesoKG ORDER BY PesoKG.PESOENGRAMOS ", conn, adOpenDynamic, adLockOptimistic

    
    
    'Const xSQL = " SELECT centrodecosto.Id, centrodecosto.Descripcion From centrodecosto ORDER BY centrodecosto.Descripcion "

    
    
    RSlista.Open xSQL, conn, adOpenDynamic, adLockOptimistic
    
    
    
    If (RSlista.BOF And RSlista.EOF) = False Then
        RSlista.MoveFirst
        
        indice = 1
        ListView1.ListItems.Clear
        Do While Not RSlista.EOF
            ListView1.ListItems.Add , , "" 'RSlista.Fields("id").Value
            
            ListView1.ListItems(indice).SubItems(1) = RSlista.Fields!Id
            ListView1.ListItems(indice).SubItems(2) = RSlista.Fields!Descripcion
            
            
            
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
    
    Me.txtDescripcion.Visible = lEdit
    Frame2.Enabled = Not lEdit
    
    btnAlta.Enabled = Not lEdit
    btnBaja.Enabled = Not lEdit
    btnModificacion.Enabled = Not lEdit
    btnGuardar.Enabled = lEdit
    btnCancelar.Caption = IIf(lEdit, "Cancelar", "Cerrar")


End Function


Private Sub ResetVars()
    Me.txtDescripcion.Text = ""
End Sub


Private Sub GuardarRegistro()
    
rs.Fields("Descripcion").Value = txtDescripcion.Text



End Sub


Private Sub Form_Unload(Cancel As Integer)
    lblestadodestino.Caption = ""
End Sub

Private Sub ListView1_Click()


idt = Me.ListView1.SelectedItem.SubItems(1)



End Sub

Private Sub ListView1_DblClick()
    
    
    
    If lblestadodestino.Caption = "ING_COMPRAS" Then
        With frmCompras
            .lblidcentrocosto.Caption = Me.ListView1.SelectedItem.SubItems(1)
            .lbldesccentrodecosto.Caption = Me.ListView1.SelectedItem.SubItems(2)
        End With
        Unload Me
    End If
    
    



End Sub

'Private Sub txtdescprovincia_KeyPress(KeyAscii As Integer)
'Dim f As String
'f = UCase(Chr(KeyAscii))
'KeyAscii = Asc(f)
'End Sub



Private Sub ListView1_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then
        KeyAscii = 0
        
        'If Me.lblestadodestino.Caption = "ABMPROV" Then
        '    With frmProveedores
        '        .lblidtipoproveedor.Caption = Me.ListView1.SelectedItem.SubItems(1)
        '        .lbltipoproveedor.Caption = Me.ListView1.SelectedItem.SubItems(2)
        '    End With
        '    Unload Me
        'End If
    
    End If





End Sub


Private Sub txtdescripcion_KeyPress(KeyAscii As Integer)



'If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then

'ElseIf KeyAscii = 13 Then

'Else
'    KeyAscii = 0
'End If





End Sub

Private Sub txtdescripcion_LostFocus()


'If IsNumeric(Me.txtdescripcion.Text) = False Then
'    MsgBox "Error de dato"
'    Exit Sub
'End If



End Sub

