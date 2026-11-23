VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmAMBTIPODEPRODUCTO 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Actualización de Rubros"
   ClientHeight    =   5490
   ClientLeft      =   5265
   ClientTop       =   2775
   ClientWidth     =   7020
   Icon            =   "frmAMBTIPODEPRODUCTO.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5490
   ScaleWidth      =   7020
   Begin VB.CheckBox CheckIVASN 
      Caption         =   "IVA(S/N)"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   5640
      TabIndex        =   10
      Top             =   0
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Height          =   3525
      Left            =   5760
      TabIndex        =   3
      Top             =   600
      Width           =   975
      Begin VB.CommandButton btnCancelar 
         Cancel          =   -1  'True
         Caption         =   "Cerrar"
         Height          =   600
         Left            =   60
         Picture         =   "frmAMBTIPODEPRODUCTO.frx":0442
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   2520
         Width           =   870
      End
      Begin VB.CommandButton btnGuardar 
         Caption         =   "Guardar"
         Height          =   600
         Left            =   60
         Picture         =   "frmAMBTIPODEPRODUCTO.frx":058C
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   1920
         Width           =   870
      End
      Begin VB.CommandButton btnModificacion 
         Caption         =   "Modificar"
         Height          =   600
         Left            =   60
         Picture         =   "frmAMBTIPODEPRODUCTO.frx":06D6
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   720
         Width           =   870
      End
      Begin VB.CommandButton btnBaja 
         Caption         =   "Eliminar"
         Height          =   600
         Left            =   60
         Picture         =   "frmAMBTIPODEPRODUCTO.frx":0820
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   1320
         Width           =   870
      End
      Begin VB.CommandButton btnAlta 
         Caption         =   "Alta"
         Height          =   600
         Left            =   60
         Picture         =   "frmAMBTIPODEPRODUCTO.frx":096A
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   120
         Width           =   870
      End
      Begin VB.Label lblFlato 
         BackStyle       =   0  'Transparent
         Height          =   255
         Left            =   7200
         TabIndex        =   9
         Top             =   480
         Width           =   975
      End
   End
   Begin VB.TextBox txtdescprovincia 
      Height          =   315
      Left            =   240
      TabIndex        =   2
      Top             =   120
      Width           =   5055
   End
   Begin VB.Frame Frame2 
      Height          =   4935
      Left            =   120
      TabIndex        =   0
      Top             =   480
      Width           =   5295
      Begin MSComctlLib.ListView ListView1 
         Height          =   4695
         Left            =   120
         TabIndex        =   1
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
         NumItems        =   4
         BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            Text            =   "ID"
            Object.Width           =   0
         EndProperty
         BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   1
            Text            =   "CODIGO"
            Object.Width           =   1587
         EndProperty
         BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   2
            Text            =   "DESCRIPCION"
            Object.Width           =   5292
         EndProperty
         BeginProperty ColumnHeader(4) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   3
            Text            =   "IVA(S/N)"
            Object.Width           =   1058
         EndProperty
      End
   End
End
Attribute VB_Name = "frmAMBTIPODEPRODUCTO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit


Dim conn As New ADODB.Connection

Const Allprovincias = " SELECT  Codigo , Descripcion , IVANOSE FROM  Tipodeproductos   ORDER BY   Descripcion "

Dim rs As New ADODB.Recordset


Dim lNew As Boolean
Dim lFirstActivate As Boolean
Dim vcodigo As Integer
Dim rutaimg As String

Dim modif As Boolean


Dim lInEdit As Boolean

Dim idt As Long

Dim sMsg As String







Private Sub btnAlta_Click()


    If ADONew(rs) Then
        Call ResetVars
        Call EnableEdit(True)
    End If


End Sub

Private Sub btnBaja_Click()








If idt = 0 Then
    MsgBox " Marque el Rubro que desea Borrar "
    Exit Sub
End If



Call BorrarSN(idt)

If sMsg <> "" Then
    sMsg = "No es posible borrar este Tipo, se encuentra clasificado en los siguientes productos " & sMsg
    MsgBox sMsg, vbInformation, "Atencion"
    Exit Sub
End If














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
        sMsg = sMsg & Chr(13) & "- Descripcion "
    End If
    
    If sMsg <> "" Then
        sMsg = "Faltan  datos " & sMsg
        MsgBox sMsg, vbInformation, "Atencion"
        Exit Sub
    
    Else
        Call GuardarRegistro
        If ADOSave(rs) Then
           Call EnableEdit(False)
        End If
        Call Cargarlist
    End If

    



End Sub

Private Sub btnModificacion_Click()
    
    'If ADOEdit(rs) Then
    '    EnableEdit True
    'End If



rs.Find "Codigo= " & idt
Call EnableEdit(True)

txtdescprovincia.Text = Me.ListView1.SelectedItem.SubItems(2)

If Me.ListView1.SelectedItem.SubItems(3) = "S" Then
    CheckIVASN.Value = 1
Else
    CheckIVASN.Value = 0
End If


    
    




End Sub

Private Sub Form_Load()


Call CenterWin(Me)
Set conn = New ADODB.Connection

conn.ConnectionString = Connect
conn.Open


Set rs = New ADODB.Recordset
rs.Open Allprovincias, conn, adOpenDynamic, adLockOptimistic



Call Cargarlist
Call EnableEdit(False)







    Call PieDeFormulario(Me)
End Sub



Private Sub Cargarlist()
    
    Dim indice As Integer
    Dim RSlista As New ADODB.Recordset
    Dim sql As String
    
    
    sql = " SELECT Codigo, Descripcion, IVANOSE FROM Tipodeproductos  order by   Descripcion "
    RSlista.Open sql, conn, adOpenDynamic, adLockOptimistic
    
    
    
    If (RSlista.BOF And RSlista.EOF) = False Then
        RSlista.MoveFirst
        indice = 1
        ListView1.ListItems.Clear
        Do While Not RSlista.EOF
            
            ListView1.ListItems.Add , , "" 'RSlista.Fields("id").Value
            ListView1.ListItems(indice).SubItems(1) = RSlista.Fields("Codigo").Value
            ListView1.ListItems(indice).SubItems(2) = RSlista.Fields("Descripcion").Value
            
            If RSlista.Fields!IVANOSE = 0 Then
                ListView1.ListItems(indice).SubItems(3) = "N"
            Else
                ListView1.ListItems(indice).SubItems(3) = "S"
            End If
            
            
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
    
    CheckIVASN.Visible = lEdit
    
    Frame2.Enabled = Not lEdit
    
    
    
    
    btnAlta.Enabled = Not lEdit
    btnBaja.Enabled = Not lEdit
    btnModificacion.Enabled = Not lEdit
    btnGuardar.Enabled = lEdit
    btnCancelar.Caption = IIf(lEdit, "Cancelar", "Cerrar")


End Function


Private Sub ResetVars()
    Me.txtdescprovincia.Text = ""
    Me.CheckIVASN.Value = 0
    
    
    
End Sub


Private Sub GuardarRegistro()
    
rs.Fields("Descripcion").Value = txtdescprovincia.Text

If Me.CheckIVASN.Value = 1 Then
    rs.Fields("IVANOSE").Value = -1
Else
    rs.Fields("IVANOSE").Value = 0
End If


End Sub


Private Sub ListView1_Click()

idt = Me.ListView1.SelectedItem.SubItems(1)


End Sub

Private Sub ListView1_DblClick()


    'If frmAMBCuentasbancarias.Visible = True Then
    '     frmAMBCuentasbancarias.lblcodigobanco.Caption = Me.ListView1.SelectedItem.SubItems(1)
    '     frmAMBCuentasbancarias.lblnombrebanco.Caption = Me.ListView1.SelectedItem.SubItems(2)
        
    '    Unload Me
    'End If

If frmABMFICHADEPRODUCTOS.Visible = True Then
    frmABMFICHADEPRODUCTOS.Lbltipodeproducto.Caption = Me.ListView1.SelectedItem.SubItems(2)
    frmABMFICHADEPRODUCTOS.Lblcodtipo.Caption = Me.ListView1.SelectedItem.SubItems(1)
    Unload Me
End If




End Sub

Private Sub txtdescprovincia_KeyPress(KeyAscii As Integer)
    Dim f As String
    f = UCase(Chr(KeyAscii))
    KeyAscii = Asc(f)
End Sub







Private Function BorrarSN(Id As Long)


sMsg = ""

Dim sql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset


  sql = " SELECT Tipodeproductos.Descripcion, Productos.Codigoart, Productos.Descripcion, Productos.Tipo " & _
        " FROM Productos INNER JOIN Tipodeproductos ON Productos.Tipo = Tipodeproductos.Codigo " & _
        " Where  Productos.Tipo = " & Id & _
        " ORDER BY Productos.Descripcion "

    
    
    
    rs.Open sql, conn, adOpenStatic, adLockOptimistic
    If (rs.BOF And rs.EOF) = False Then
        rs.MoveFirst
        Do While Not rs.EOF
            sMsg = sMsg & Chr(13) & rs.Fields!Descripcion & " " & rs.Fields!codigoart
            rs.MoveNext
        Loop
    End If
    rs.Close
                 
End Function
















