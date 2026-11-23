VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmBUS_ParaOrdenar 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Ordenar"
   ClientHeight    =   5430
   ClientLeft      =   11130
   ClientTop       =   4395
   ClientWidth     =   5385
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5430
   ScaleWidth      =   5385
   Begin VB.CommandButton Command1 
      Cancel          =   -1  'True
      Caption         =   "Command1"
      Height          =   1095
      Left            =   6240
      TabIndex        =   1
      Top             =   360
      Width           =   975
   End
   Begin MSComctlLib.ListView ListView1 
      Height          =   4455
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   5295
      _ExtentX        =   9340
      _ExtentY        =   7858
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
   Begin VB.Label lbldestino 
      Caption         =   "Label1"
      Height          =   495
      Left            =   8280
      TabIndex        =   2
      Top             =   2880
      Width           =   3375
   End
End
Attribute VB_Name = "frmBUS_ParaOrdenar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit


Dim lFirstActivate As Boolean








Private Sub Command1_Click()

Call Unload(Me)



End Sub

Private Sub Form_Load()


lFirstActivate = True
    



Call CenterWin(Me)
Call ConfListcompbte










    Call PieDeFormulario(Me)
End Sub

Private Sub Form_Unload(Cancel As Integer)

    On Error Resume Next


End Sub

Private Sub ConfListcompbte()

    With Me.ListView1
        
        '.ListItems.Clear
        
        
        ' El tipo de Listview que queremos es del tipo "reporte"
        .View = lvwReport
        ' Que muestre las líneas de separación entre datos
        .Gridlines = True
        ' Que no se puedan modificar los datos del listview
        .LabelEdit = lvwManual
        ' Añadimos las cabeceras
        .ColumnHeaders.Add , , "", 0
        .ColumnHeaders.Add , , "", 0
        .ColumnHeaders.Add , , "", 3500, lvwColumnLeft
        .ColumnHeaders.Add , , "", 0, lvwColumnLeft
        
        
    End With

End Sub










Private Sub Cargarlist()





ListView1.ListItems.Add , , ""
ListView1.ListItems(1).SubItems(2) = " Ctacte.Fecha ASC "
ListView1.ListItems.Add , , ""
ListView1.ListItems(2).SubItems(2) = " Ctacte.Fecha DESC "
ListView1.ListItems.Add , , ""
ListView1.ListItems(3).SubItems(2) = "  Ctacte.Nrosuc ASC "
ListView1.ListItems.Add , , ""
ListView1.ListItems(4).SubItems(2) = "  Ctacte.Nrosuc DESC "
ListView1.ListItems.Add , , ""
ListView1.ListItems(5).SubItems(2) = "  Ctacte.NroCompbte ASC "
ListView1.ListItems.Add , , ""
ListView1.ListItems(6).SubItems(2) = "  Ctacte.NroCompbte DESC "
ListView1.ListItems.Add , , ""
ListView1.ListItems(7).SubItems(2) = "  Ctacte.Codigo ASC "
ListView1.ListItems.Add , , ""
ListView1.ListItems(8).SubItems(2) = "  Ctacte.Codigo DESC "
ListView1.ListItems.Add , , ""
ListView1.ListItems(9).SubItems(2) = "  Ctacte.Nombre ASC "
ListView1.ListItems.Add , , ""
ListView1.ListItems(10).SubItems(2) = "  Ctacte.Nombre DESC "
ListView1.ListItems.Add , , ""
ListView1.ListItems(11).SubItems(2) = "  Vendedor.Nombre ASC "
ListView1.ListItems.Add , , ""
ListView1.ListItems(12).SubItems(2) = "  Vendedor.Nombre DESC "
ListView1.ListItems.Add , , ""
ListView1.ListItems(13).SubItems(2) = "  Ctacte.total ASC "
ListView1.ListItems.Add , , ""
ListView1.ListItems(14).SubItems(2) = "  Ctacte.total DESC "
ListView1.ListItems.Add , , ""
ListView1.ListItems(15).SubItems(2) = "  FactXReci.pagado ASC "
ListView1.ListItems.Add , , ""
ListView1.ListItems(16).SubItems(2) = "  FactXReci.pagado DESC "










End Sub



Private Sub ListView1_DblClick()


If lbldestino.Caption = "ListProductos" Then

    With frmListadoProdXprovee
        .lblOrdenar.Caption = IIf(Len(Trim$(.lblOrdenar.Caption)) > 0, .lblOrdenar.Caption & " , " & Me.ListView1.SelectedItem.SubItems(3), Me.ListView1.SelectedItem.SubItems(3))
    End With
    

ElseIf lbldestino.Caption = "Fichaproductos" Then
    
    With frmABMFICHADEPRODUCTOS
        .lblOrdenar.Caption = IIf(Len(Trim$(.lblOrdenar.Caption)) > 0, .lblOrdenar.Caption & " , " & Me.ListView1.SelectedItem.SubItems(3), Me.ListView1.SelectedItem.SubItems(3))
    End With
    

ElseIf lbldestino.Caption = "LISTClientes" Then
    
    With frmLISTADOClientesPropeg
        .lblOrdenar.Caption = IIf(Len(Trim$(.lblOrdenar.Caption)) > 0, .lblOrdenar.Caption & " , " & Me.ListView1.SelectedItem.SubItems(3), Me.ListView1.SelectedItem.SubItems(3))
    End With
    
    
    
    
ElseIf lbldestino.Caption = "LISTProv" Then
    
    With frmLISTADOProveepropeg
        .lblOrdenar.Caption = IIf(Len(Trim$(.lblOrdenar.Caption)) > 0, .lblOrdenar.Caption & " , " & Me.ListView1.SelectedItem.SubItems(3), Me.ListView1.SelectedItem.SubItems(3))
    End With
    
    
    
    
    
Else

    With frmVTAXPXVENDEDOR
        .lblOrdenar.Caption = IIf(Len(Trim$(.lblOrdenar.Caption)) > 0, .lblOrdenar.Caption & " , " & Me.ListView1.SelectedItem.SubItems(2), Me.ListView1.SelectedItem.SubItems(2))
    End With


End If




Unload Me


End Sub





  '  Productos.Codigoart, Productos.Descripcion, Productos.PVtaAnterior, Productos.PrecioBase, Productos.Utilidad, ([PrecioBase]*(1+([Utilidad]/100))) AS PrecioVta, Productos.Tipo, Productos.subtipo, Productos.Activo, Productos.Proveedor " & _



















Private Sub Cargarlistproductos()


With ListView1
    .ListItems.Add , , ""
    .ListItems(1).SubItems(2) = "Rubro ASC "
    .ListItems(1).SubItems(3) = "Tipodeproductos.Descripcion ASC "
    
    .ListItems.Add , , ""
    .ListItems(2).SubItems(2) = "Subrubro ASC "
    .ListItems(2).SubItems(3) = "subtiposdeproductos.Descripcion ASC "

    .ListItems.Add , , ""
    .ListItems(3).SubItems(2) = "Productos.Codigoart ASC "
    .ListItems(3).SubItems(3) = "Productos.Codigoart ASC "
    
    
    .ListItems.Add , , ""
    .ListItems(4).SubItems(2) = "Productos.Descripcion  ASC "
    .ListItems(4).SubItems(3) = "Productos.Descripcion  ASC "



End With




End Sub





'With frmBUS_ParaOrdenar
'.lbldestino.Caption = "LISTClientes"
'frmLISTADOClientesPropeg
'.Show vbModal
'End With


Private Sub Form_Activate()
    If lFirstActivate Then
        
        lFirstActivate = False
        
        If lbldestino.Caption = "ListProductos" Then
            Call Cargarlistproductos
        ElseIf Me.lbldestino.Caption = "Fichaproductos" Then
            Call Cargarlistproductos
        
        
        ElseIf Me.lbldestino.Caption = "LISTClientes" Then
            Call cargaOrdenarListClientes
        
        
        
        
        ElseIf Me.lbldestino.Caption = "LISTProv" Then
            Call cargaOrdenarListProveedores
        
        
        
        
        Else
            Call Cargarlist
        
        
        
        
        
        
        
        End If
    
    End If
End Sub




























Private Sub cargaOrdenarListClientes()

Dim nDesp As Long
Dim s As Integer
Dim r As Integer
Dim xcampo As Boolean
    
xcampo = False
    
ListView1.ListItems.Clear

With frmLISTADOClientesPropeg
    
    For s = 0 To .Gridcamposelegidos.Rows - 1
        ListView1.ListItems.Add , , ""
        ListView1.ListItems(s + 1).SubItems(2) = .Gridcamposelegidos.TextMatrix(s, 4) & " ASC "
        ListView1.ListItems(s + 1).SubItems(3) = .Gridcamposelegidos.TextMatrix(s, 7) & " ASC "
        
        
    Next s
    
    r = s
    
    s = 0
    
    For s = 0 To .Gridcamposelegidos.Rows - 1
        ListView1.ListItems.Add , , ""
        
        ListView1.ListItems(r + 1).SubItems(2) = .Gridcamposelegidos.TextMatrix(s, 4) & " DESC "
        ListView1.ListItems(r + 1).SubItems(3) = .Gridcamposelegidos.TextMatrix(s, 7) & " DESC "
        
        r = r + 1
    Next s
        
        
        
End With
    



End Sub














Private Sub cargaOrdenarListProveedores()

Dim nDesp As Long
Dim s As Integer
Dim r As Integer
Dim xcampo As Boolean
    
xcampo = False
    
ListView1.ListItems.Clear

With frmLISTADOProveepropeg
    
    For s = 0 To .Gridcamposelegidos.Rows - 1
        ListView1.ListItems.Add , , ""
        ListView1.ListItems(s + 1).SubItems(2) = .Gridcamposelegidos.TextMatrix(s, 4) & " ASC "
        ListView1.ListItems(s + 1).SubItems(3) = .Gridcamposelegidos.TextMatrix(s, 7) & " ASC "
        
        
    Next s
    
    r = s
    
    s = 0
    
    For s = 0 To .Gridcamposelegidos.Rows - 1
        ListView1.ListItems.Add , , ""
        
        ListView1.ListItems(r + 1).SubItems(2) = .Gridcamposelegidos.TextMatrix(s, 4) & " DESC "
        ListView1.ListItems(r + 1).SubItems(3) = .Gridcamposelegidos.TextMatrix(s, 7) & " DESC "
        
        r = r + 1
    Next s
        
        
        
End With
    



End Sub


