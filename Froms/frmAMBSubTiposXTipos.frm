VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmAMBSubTiposXTipos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Actualización de Sub Tipo de productos"
   ClientHeight    =   8295
   ClientLeft      =   7425
   ClientTop       =   2205
   ClientWidth     =   6465
   Icon            =   "frmAMBSubTiposXTipos.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8295
   ScaleWidth      =   6465
   Begin VB.CommandButton Command1 
      Caption         =   "Tipos"
      Height          =   600
      Left            =   5400
      Picture         =   "frmAMBSubTiposXTipos.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   15
      Top             =   720
      Width           =   870
   End
   Begin VB.CommandButton BtnRecargar 
      Caption         =   "Recargar"
      Height          =   600
      Left            =   5400
      Picture         =   "frmAMBSubTiposXTipos.frx":09CC
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   120
      Width           =   870
   End
   Begin VB.Frame Frame3 
      Height          =   3135
      Left            =   0
      TabIndex        =   10
      Top             =   0
      Width           =   5295
      Begin MSComctlLib.ListView ListViewtipos 
         Height          =   2895
         Left            =   120
         TabIndex        =   11
         Top             =   120
         Width           =   5055
         _ExtentX        =   8916
         _ExtentY        =   5106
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
         NumItems        =   0
      End
   End
   Begin VB.Frame Frame1 
      Height          =   3405
      Left            =   5400
      TabIndex        =   3
      Top             =   3480
      Width           =   975
      Begin VB.CommandButton btnCancelar 
         Caption         =   "Cerrar"
         Height          =   600
         Left            =   60
         Picture         =   "frmAMBSubTiposXTipos.frx":0B16
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   2520
         Width           =   870
      End
      Begin VB.CommandButton btnGuardar 
         Caption         =   "Guardar"
         Height          =   600
         Left            =   60
         Picture         =   "frmAMBSubTiposXTipos.frx":0C60
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   1920
         Width           =   870
      End
      Begin VB.CommandButton btnModificacion 
         Caption         =   "Modificar"
         Height          =   600
         Left            =   60
         Picture         =   "frmAMBSubTiposXTipos.frx":0DAA
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   720
         Width           =   870
      End
      Begin VB.CommandButton btnBaja 
         Caption         =   "Eliminar"
         Height          =   600
         Left            =   60
         Picture         =   "frmAMBSubTiposXTipos.frx":0EF4
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   1320
         Width           =   870
      End
      Begin VB.CommandButton btnAlta 
         Caption         =   "Alta"
         Height          =   600
         Left            =   60
         Picture         =   "frmAMBSubTiposXTipos.frx":103E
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
      Left            =   120
      TabIndex        =   2
      Top             =   3240
      Width           =   5055
   End
   Begin VB.Frame Frame2 
      Height          =   4695
      Left            =   0
      TabIndex        =   0
      Top             =   3480
      Width           =   5295
      Begin MSComctlLib.ListView ListViewsubtipos 
         Height          =   4335
         Left            =   120
         TabIndex        =   1
         Top             =   120
         Width           =   5055
         _ExtentX        =   8916
         _ExtentY        =   7646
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
         NumItems        =   0
      End
   End
   Begin VB.Label lbldestino 
      BorderStyle     =   1  'Fixed Single
      Height          =   375
      Left            =   7440
      TabIndex        =   16
      Top             =   6240
      Visible         =   0   'False
      Width           =   3135
   End
   Begin VB.Label lblSubTipos 
      BorderStyle     =   1  'Fixed Single
      Caption         =   "0"
      Height          =   375
      Left            =   7320
      TabIndex        =   13
      Top             =   1440
      Width           =   1695
   End
   Begin VB.Label lblidtipos 
      BorderStyle     =   1  'Fixed Single
      Caption         =   "0"
      Height          =   375
      Left            =   7320
      TabIndex        =   12
      Top             =   960
      Width           =   1695
   End
End
Attribute VB_Name = "frmAMBSubTiposXTipos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim conn As New ADODB.Connection

Const Allprovincias = " SELECT subtiposdeproductos.Codigo, subtiposdeproductos.Descripcion FROM subtiposdeproductos "
Dim rs As New ADODB.Recordset

Dim lNew As Boolean
Dim lFirstActivate As Boolean

'Dim vcodigo As Integer
'Dim rutaimg As String

Dim modif As Boolean
Dim lInEdit As Boolean
Dim idt As Long
Dim sMsg As String









Private Sub btnAlta_Click()
    
    
    If Me.lblidtipos.Caption = 0 Then
        MsgBox " Marque el tipo al que pertenece el sub tipo que desea Ingresar "
        Exit Sub
    End If
        
    modif = False
        
    If ADONew(rs) Then
        Call ResetVars
        Call EnableEdit(True)
    End If


End Sub

Private Sub btnBaja_Click()


Dim sql As String


If Me.lblSubTipos.Caption = 0 Then
    MsgBox " Marque el Sub tipo que desea Modificar "
    Exit Sub
End If



Call BorrarSN(lblSubTipos.Caption)

If sMsg <> "" Then
    sMsg = "No es posible borrar este Subtipo, se encuentra clasificado en los siguientes productos " & sMsg
    MsgBox sMsg, vbInformation, "Atencion"
    Exit Sub
End If



rs.Find "Codigo= " & Me.lblSubTipos.Caption

'rsvendedores.Find " Codigo = " & Int(lblcodigovendedor.Caption)
If ADODel(rs) Then
    'Call EnableEdit(True)
End If


sql = " DELETE  * From SubtipoXtipo WHERE  SubtipoXtipo.Idsubtipo  = " & Me.lblSubTipos.Caption
conn.Execute sql


rs.Close
Set rs = New ADODB.Recordset
rs.Open Allprovincias, conn, adOpenDynamic, adLockOptimistic

Me.lblidtipos.Caption = 0
Me.lblSubTipos.Caption = 0
Call ResetVars
Call Cargarlisttipos
Call CargarlistSUBTIPOS
Call EnableEdit(False)




End Sub

Private Sub btnCancelar_Click()
    If lInEdit Then
        Call ADOCancel(rs)
        Call EnableEdit(False)
    Else
        conn.Close
        Unload Me
    End If
End Sub


Private Sub btnGuardar_Click()

Dim sMsg As String
sMsg = ""
    

If Me.txtdescprovincia.Text = "" Then
    sMsg = sMsg & Chr(13) & "- Nombre del Sub Tipo  "
End If

If sMsg <> "" Then
    sMsg = "Faltan  datos " & sMsg
    MsgBox sMsg, vbInformation, "Atencion"
    Exit Sub
Else
    'If modif = True Then
        
        'If ADOEdit(RS) Then
            'Call EnableEdit(True)
        'End If
        
        'Call CargarlistSUBTIPOSXSeleccion
        
        'Call CargarlistSUBTIPOS

        
        'Call EnableEdit(False)
        'RS.Close
        'Set RS = New ADODB.Recordset
        'RS.Open Allprovincias, conn, adOpenDynamic, adLockOptimistic
    'Else
        
        Call GuardarRegistro
        
        If ADOSave(rs) Then
            If modif = False Then
            
                Call Guarda_SubtipoXTipo
            End If
            Call EnableEdit(False)
        End If
        
        
        If modif = False Then
            Call CargarlistSUBTIPOSXSeleccion
        Else
            Call CargarlistSUBTIPOS
        End If
    
    'End If
End If

    


End Sub

Private Sub btnModificacion_Click()
    
    
    If Me.lblSubTipos.Caption = 0 Then
        MsgBox " Marque el Sub tipo que desea Modificar "
        Exit Sub
    End If
    


modif = True

rs.Find "Codigo= " & Me.lblSubTipos.Caption
Call EnableEdit(True)
txtdescprovincia.Text = Me.ListViewsubtipos.SelectedItem.SubItems(2)
    









End Sub

Private Sub BtnRecargar_Click()

    Me.lblidtipos.Caption = 0
    Me.lblSubTipos.Caption = 0
    Call ResetVars
    Call Cargarlisttipos
    Call CargarlistSUBTIPOS
    Call EnableEdit(False)


End Sub

Private Sub Command1_Click()

frmAMBTIPODEPRODUCTO.Show vbModal


End Sub

Private Sub Form_Activate()

If lFirstActivate Then
    lFirstActivate = False
    
    Set rs = New ADODB.Recordset
    
    Call ConfListTipos
    Call ConfListcompbtesubtipos

    
    Call Cargarlisttipos
    Call CargarlistSUBTIPOS
    
    rs.Open Allprovincias, conn, adOpenDynamic, adLockOptimistic
    
    Call EnableEdit(False)



End If

End Sub

Private Sub Form_Load()


Call CenterWin(Me)

Set conn = New ADODB.Connection

conn.ConnectionString = Connect
conn.Open


lFirstActivate = True












    Call PieDeFormulario(Me)
End Sub



Private Sub Cargarlisttipos()
    Dim indice As Integer
    Dim sql As String
    
    Dim RSlista As New ADODB.Recordset
    Set RSlista = New ADODB.Recordset
    
    sql = " SELECT Tipodeproductos.Codigo, Tipodeproductos.Descripcion From Tipodeproductos ORDER BY Tipodeproductos.Descripcion "
                 
    RSlista.Open sql, conn, adOpenDynamic, adLockOptimistic
                 
    If (RSlista.BOF And RSlista.EOF) = False Then
        RSlista.MoveFirst
        indice = 1
        ListViewtipos.ListItems.Clear
        Do While Not RSlista.EOF
            ListViewtipos.ListItems.Add , , "" 'RSlista.Fields("id").Value
            ListViewtipos.ListItems(indice).SubItems(1) = RSlista.Fields!Codigo
            ListViewtipos.ListItems(indice).SubItems(2) = RSlista.Fields!Descripcion
            
            RSlista.MoveNext
            indice = indice + 1
        Loop
        ListViewtipos.Refresh
        RSlista.Close
    Else
        ListViewtipos.ListItems.Clear
    End If
       
                 
End Sub










Function EnableEdit(lEdit As Boolean)
    lInEdit = lEdit
    
    
    
    txtdescprovincia.Visible = lEdit
    
    Frame2.Enabled = Not lEdit
    Frame3.Enabled = Not lEdit
    
    BtnRecargar.Enabled = Not lEdit
    
    
    btnAlta.Enabled = Not lEdit
    btnBaja.Enabled = Not lEdit
    btnModificacion.Enabled = Not lEdit
    btnGuardar.Enabled = lEdit
    btnCancelar.Caption = IIf(lEdit, "Cancelar", "Cerrar")


End Function


Private Sub ResetVars()
    
    'Me.lblidtipos.Caption = 0
    'Me.lblSubTipos.Caption = 0
    Me.txtdescprovincia.Text = ""


End Sub


Private Sub GuardarRegistro()
    
rs!Descripcion = txtdescprovincia.Text



End Sub




Private Sub ListViewsubtipos_Click()




lblSubTipos.Caption = Me.ListViewsubtipos.SelectedItem.SubItems(1)


End Sub

Private Sub ListViewsubtipos_DblClick()


    If Me.lblidtipos.Caption = 0 Then
        MsgBox " Marque el tipo al que pertenece el sub tipo que desea seleccionar "
        Exit Sub
    End If



If lblDestino.Caption = "ABMProductos" Then
    With frmABMFICHADEPRODUCTOS
        
        .Lblcodtipo.Caption = Me.lblidtipos.Caption
        .lblcodigosubtipo.Caption = Me.lblSubTipos.Caption
        .Lbltipodeproducto.Caption = Me.ListViewtipos.SelectedItem.SubItems(2)
        .lblsubtipoproductos.Caption = Me.ListViewsubtipos.SelectedItem.SubItems(2)
        
        
        Unload Me
    
    
    End With
End If


End Sub

Private Sub ListViewtipos_Click()

'idt = Me.ListView1.SelectedItem.SubItems(1)

lblidtipos.Caption = Me.ListViewtipos.SelectedItem.SubItems(1)

Call CargarlistSUBTIPOSXSeleccion



End Sub

Private Sub txtdescprovincia_KeyPress(KeyAscii As Integer)

Dim f As String
f = UCase(Chr(KeyAscii))
KeyAscii = Asc(f)



End Sub



Private Sub ConfListcompbtesubtipos()

    With Me.ListViewsubtipos
        
        '.ListItems.Clear
        
        
        ' El tipo de Listview que queremos es del tipo "reporte"
        .View = lvwReport
        ' Que muestre las líneas de separación entre datos
        .Gridlines = False
        ' Que no se puedan modificar los datos del listview
        .LabelEdit = lvwManual
        ' Añadimos las cabeceras
        .ColumnHeaders.Add , , "", 10
        .ColumnHeaders.Add , , "ID", 0
        .ColumnHeaders.Add , , "Descripcion", 4000
        
        '.ColumnHeaders.Add , , "Doc.", 1000 ', lvwColumnLeft
        '.ColumnHeaders.Add , , "Nro.", 1700 ', lvwColumnRight
        '.ColumnHeaders.Add , , "Importe", 1400, lvwColumnRight
        '.ColumnHeaders.Add , , "Deuda", 1400, lvwColumnRight
        '.ColumnHeaders.Add , , "Pagado", 1400, lvwColumnRight
        '.ColumnHeaders.Add , , "Suma Netos", 1400, lvwColumnRight
        '.ColumnHeaders.Add , , "Ex_NoGrav", 1400, lvwColumnRight
    End With

End Sub








Private Sub ConfListTipos()

    With Me.ListViewtipos
        
        '.ListItems.Clear
        
        
        ' El tipo de Listview que queremos es del tipo "reporte"
        .View = lvwReport
        ' Que muestre las líneas de separación entre datos
        .Gridlines = False
        ' Que no se puedan modificar los datos del listview
        .LabelEdit = lvwManual
        ' Añadimos las cabeceras
        .ColumnHeaders.Add , , "", 10
        .ColumnHeaders.Add , , "ID", 0
        .ColumnHeaders.Add , , "Descripcion", 4000
        
        '.ColumnHeaders.Add , , "Doc.", 1000 ', lvwColumnLeft
        '.ColumnHeaders.Add , , "Nro.", 1700 ', lvwColumnRight
        '.ColumnHeaders.Add , , "Importe", 1400, lvwColumnRight
        '.ColumnHeaders.Add , , "Deuda", 1400, lvwColumnRight
        '.ColumnHeaders.Add , , "Pagado", 1400, lvwColumnRight
        '.ColumnHeaders.Add , , "Suma Netos", 1400, lvwColumnRight
        '.ColumnHeaders.Add , , "Ex_NoGrav", 1400, lvwColumnRight
    End With

End Sub














Private Sub CargarlistSUBTIPOS()
    Dim indice As Integer
    Dim sql As String
    
    Dim rs As New ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    sql = " SELECT subtiposdeproductos.Codigo, subtiposdeproductos.Descripcion From subtiposdeproductos ORDER BY subtiposdeproductos.Descripcion "

    
    rs.Open sql, conn, adOpenDynamic, adLockOptimistic
                 
    If (rs.BOF And rs.EOF) = False Then
        rs.MoveFirst
        indice = 1
        
        ListViewsubtipos.ListItems.Clear
        
        Do While Not rs.EOF
            
            ListViewsubtipos.ListItems.Add , , "" 'RSlista.Fields("id").Value
            ListViewsubtipos.ListItems(indice).SubItems(1) = rs.Fields!Codigo
            ListViewsubtipos.ListItems(indice).SubItems(2) = rs.Fields!Descripcion
            
            rs.MoveNext
            indice = indice + 1
        Loop
        ListViewsubtipos.Refresh
        rs.Close
    Else
        ListViewsubtipos.ListItems.Clear
    End If
       
                 
End Sub

















Private Sub CargarlistSUBTIPOSXSeleccion()
    Dim indice As Integer
    Dim sql As String
    
    Dim rs As New ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    sql = " SELECT SubtipoXtipo.Idtipo, SubtipoXtipo.Idsubtipo, subtiposdeproductos.Descripcion " & _
          " FROM subtiposdeproductos INNER JOIN (Tipodeproductos INNER JOIN SubtipoXtipo ON Tipodeproductos.Codigo = SubtipoXtipo.Idtipo) ON subtiposdeproductos.Codigo = SubtipoXtipo.Idsubtipo " & _
          " Where  SubtipoXtipo.Idtipo = " & Me.lblidtipos.Caption & " " & _
          " ORDER BY subtiposdeproductos.Descripcion "
    
    
    rs.Open sql, conn, adOpenDynamic, adLockOptimistic
                 
    If (rs.BOF And rs.EOF) = False Then
        rs.MoveFirst
        indice = 1
        
        ListViewsubtipos.ListItems.Clear
        
        Do While Not rs.EOF
            
            ListViewsubtipos.ListItems.Add , , "" 'RSlista.Fields("id").Value
            ListViewsubtipos.ListItems(indice).SubItems(1) = rs.Fields!Idsubtipo
            ListViewsubtipos.ListItems(indice).SubItems(2) = rs.Fields!Descripcion
            
            rs.MoveNext
            indice = indice + 1
        Loop
        ListViewsubtipos.Refresh
        rs.Close
    Else
        ListViewsubtipos.ListItems.Clear
    End If
       
                 
End Sub










Private Sub Guarda_SubtipoXTipo()
    Dim sql As String
    Dim rs As New ADODB.Recordset
    Set rs = New ADODB.Recordset
    lblSubTipos.Caption = UltimoSubtipo
    sql = " SELECT SubtipoXtipo.ID, SubtipoXtipo.Idtipo, SubtipoXtipo.Idsubtipo FROM SubtipoXtipo "
    rs.Open sql, conn, adOpenDynamic, adLockOptimistic
        rs.AddNew
            rs!idtipo = lblidtipos.Caption
            rs!Idsubtipo = lblSubTipos.Caption
        rs.Update
    rs.Close
End Sub








Private Function BorrarSN(Id As Integer)


sMsg = ""

Dim sql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

sql = " SELECT Productos.subtipo, Tipodeproductos.Descripcion, Productos.Codigoart, Productos.Descripcion " & _
       " FROM Productos INNER JOIN Tipodeproductos ON Productos.Tipo = Tipodeproductos.Codigo " & _
       " Where  Productos.subtipo = " & Id & _
       " ORDER BY Productos.Descripcion "
    rs.Open sql, conn, adOpenStatic, adLockOptimistic
    If (rs.BOF And rs.EOF) = False Then
        rs.MoveFirst
        Do While Not rs.EOF
            sMsg = sMsg & Chr(13) & rs.Fields!Descripcion & " " & rs.Fields!Descripcion & " " & rs.Fields!Codigoart
            rs.MoveNext
        Loop
    End If
    rs.Close
                 
End Function




Private Function UltimoSubtipo() As Long

Dim rs As New ADODB.Recordset
Dim sql As String

sql = "SELECT MAX(Codigo) FROM SubtiposdeProductos"
rs.Open sql, conn, adOpenStatic, adLockReadOnly

If IsNull(rs.Fields(0).Value) Then
    UltimoSubtipo = 0
Else
    UltimoSubtipo = rs.Fields(0).Value
End If

rs.Close
Set rs = Nothing


End Function











