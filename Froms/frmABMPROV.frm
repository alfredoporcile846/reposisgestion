VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmABMPROV 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Provincias"
   ClientHeight    =   4800
   ClientLeft      =   6345
   ClientTop       =   3330
   ClientWidth     =   5130
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4800
   ScaleWidth      =   5130
   Begin VB.Frame Frame1 
      Height          =   3765
      Left            =   9360
      TabIndex        =   2
      Top             =   840
      Width           =   975
      Begin VB.CommandButton btnCancelar 
         Cancel          =   -1  'True
         Caption         =   "Cerrar"
         Height          =   600
         Left            =   60
         Picture         =   "frmABMPROV.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   2520
         Width           =   870
      End
      Begin VB.CommandButton btnGuardar 
         Caption         =   "Guardar"
         Height          =   600
         Left            =   60
         Picture         =   "frmABMPROV.frx":014A
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   1920
         Width           =   870
      End
      Begin VB.CommandButton btnModificacion 
         Caption         =   "Modificar"
         Height          =   600
         Left            =   0
         Picture         =   "frmABMPROV.frx":0294
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   4440
         Width           =   870
      End
      Begin VB.CommandButton btnBaja 
         Caption         =   "Eliminar"
         Height          =   600
         Left            =   0
         Picture         =   "frmABMPROV.frx":03DE
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   5040
         Width           =   870
      End
      Begin VB.CommandButton btnAlta 
         Caption         =   "Alta"
         Height          =   600
         Left            =   60
         Picture         =   "frmABMPROV.frx":0528
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   120
         Width           =   870
      End
      Begin VB.Label lblFlato 
         BackStyle       =   0  'Transparent
         Height          =   255
         Left            =   7200
         TabIndex        =   8
         Top             =   480
         Width           =   975
      End
   End
   Begin VB.TextBox txtdescprovincia 
      Height          =   315
      Left            =   0
      TabIndex        =   1
      Top             =   120
      Width           =   5055
   End
   Begin MSComctlLib.ListView ListView1 
      Height          =   4215
      Left            =   0
      TabIndex        =   0
      Top             =   480
      Width           =   5055
      _ExtentX        =   8916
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
         Object.Width           =   0
      EndProperty
      BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   1
         Object.Width           =   0
      EndProperty
      BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   2
         Object.Width           =   5292
      EndProperty
   End
End
Attribute VB_Name = "frmABMPROV"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit




Dim conn As New ADODB.Connection


Const Allprovincias = " SELECT Provincias.Id, Provincias.Codigo, Provincias.Descripcion From Provincias ORDER BY Provincias.Descripcion "



Dim rsprovincias As New ADODB.Recordset


Dim lNew As Boolean
Dim lFirstActivate As Boolean
Dim vcodigo As Integer
Dim rutaimg As String




Dim lInEdit As Boolean





Private Sub btnAlta_Click()


    If ADONew(rsprovincias) Then
        ResetVars
        Call EnableEdit(True)
    End If


End Sub

Private Sub btnCancelar_Click()

If lInEdit Then
        
        
        
        'Call limpiarcontroles(Me)
        Call EnableEdit(False)
        
        'Call ConfGrillaCapataces
        'Call provincia

        
        
        
        
        'nvo = False
        'If rsos.RecordCount > 0 Then
        '    rsos.MoveLast
        'End If
        'Call VolcarPantalla
    Else
        conn.Close
        Unload Me
    End If






End Sub

Private Sub btnGuardar_Click()

Dim sMsg As String
    
    sMsg = ""
    If Me.txtdescprovincia.Text = "" Then
        sMsg = sMsg & Chr(13) & "- Provincia "
    End If
    
    
    
    
    If sMsg <> "" Then
        sMsg = "Faltan  datos " & sMsg
        MsgBox sMsg, vbInformation, "Atencion"
        Exit Sub
    
    Else
        Call GuardarRegistro
        If ADOSave(rsprovincias) Then
            EnableEdit False
        End If
        Call Cargarlist

        'Call GrabarDatos
        'Call NumSuma
        
        'MsgBox "Nueva obra correctamente ingresada", vbInformation, "OBRAS"
        
        'Call limpiarcontroles(Me)
        'Call EnableEdit(False)
        'Call ConfGrillaCapataces
        'Call provincia
    
        
    End If

    



End Sub

Private Sub btnModificacion_Click()
    
    'If ADOEdit(rsprovincias) Then
    '    EnableEdit True
    'End If




End Sub

Private Sub Form_Activate()

If OPBusqueda = "PROVINCIAAFICHA" Then
    frmABMCLIENTES.lblprovincia.BackColor = &HC0FFC0
ElseIf OPBusqueda = "PROVINCIAAFICHADEENTREGAA" Then
    frmABMCLIENTES.LBLPROVDEENTREGA.BackColor = &HC0FFC0
End If


End Sub

Private Sub Form_Load()





CenterWin Me
Set conn = New ADODB.Connection

conn.ConnectionString = Connect
conn.Open


Set rsprovincias = New ADODB.Recordset

rsprovincias.Open Allprovincias, conn, adOpenDynamic, adLockOptimistic



Call Cargarlist
EnableEdit False







    Call PieDeFormulario(Me)
End Sub



Private Sub Cargarlist()
    Dim indice As Integer
    Dim RSPROV As New ADODB.Recordset
    
    RSPROV.Open " SELECT Provincias.Id, Provincias.Codigo, Provincias.Descripcion " & _
                " From Provincias ORDER BY Provincias.Descripcion ", conn, adOpenDynamic, adLockOptimistic

      
    If (RSPROV.BOF And RSPROV.EOF) = False Then
        RSPROV.MoveFirst
        indice = 1
        ListView1.ListItems.Clear
        
        Do While Not RSPROV.EOF
            ListView1.ListItems.Add , , RSPROV.Fields("id").Value
            ListView1.ListItems(indice).SubItems(1) = RSPROV.Fields!codigo
            ListView1.ListItems(indice).SubItems(2) = RSPROV.Fields!descripcion
            RSPROV.MoveNext
            indice = indice + 1
        Loop
        
        'TxtDesc.Text = LvMarcas.SelectedItem.SubItems(3)
        'txtCodigo.Text = LvMarcas.SelectedItem.SubItems(1)
        'cmbAreasProf.Text = LvMarcas.SelectedItem.SubItems(2)
        
        ListView1.Refresh
        RSPROV.Close
    Else
        ListView1.ListItems.Clear
    End If

End Sub









Function EnableEdit(lEdit As Boolean)
    lInEdit = lEdit
    
    
    
    txtdescprovincia.Visible = lEdit
    
    
    ListView1.Enabled = Not lEdit
    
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
    rsprovincias.Fields("Codigo").Value = rsprovincias.Fields("id").Value
    rsprovincias.Fields("Descripcion").Value = UCase(Me.txtdescprovincia.Text)
End Sub


Private Sub ListView1_DblClick()
    
    If OPBusqueda = "PROVINCIAAFICHA" Then
        frmABMCLIENTES.lblIDprovincia.Caption = Me.ListView1.SelectedItem.SubItems(1)
        frmABMCLIENTES.lblprovincia.Caption = Me.ListView1.SelectedItem.SubItems(2)
        Unload Me
    End If


    If OPBusqueda = "PROVINCIAAFICHADEENTREGAA" Then
        frmABMCLIENTES.lblIDPROVDEENTREGA.Caption = Me.ListView1.SelectedItem.SubItems(1)
        frmABMCLIENTES.LBLPROVDEENTREGA.Caption = Me.ListView1.SelectedItem.SubItems(2)
        Unload Me
    End If


End Sub

Private Sub ListView1_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
    KeyAscii = 0
    
    If OPBusqueda = "PROVINCIAAFICHA" Then
        frmABMCLIENTES.lblIDprovincia.Caption = Me.ListView1.SelectedItem.SubItems(1)
        frmABMCLIENTES.lblprovincia.Caption = Me.ListView1.SelectedItem.SubItems(2)
        'frmABMCLIENTES.TextTE.SetFocus
        Unload Me
    End If
    
    If OPBusqueda = "PROVINCIAAFICHADEENTREGAA" Then
        frmABMCLIENTES.lblIDPROVDEENTREGA.Caption = Me.ListView1.SelectedItem.SubItems(1)
        frmABMCLIENTES.LBLPROVDEENTREGA.Caption = Me.ListView1.SelectedItem.SubItems(2)
        Unload Me
    End If
    
    
End If


End Sub
