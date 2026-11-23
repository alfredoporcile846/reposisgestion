VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmListadoProdXprovee 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Listado productos"
   ClientHeight    =   9795
   ClientLeft      =   2370
   ClientTop       =   1275
   ClientWidth     =   14325
   Icon            =   "frmListadoProdXprovee.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9795
   ScaleWidth      =   14325
   Begin VB.CommandButton BtnMarcaTodo 
      Caption         =   "Tildar todos"
      Height          =   315
      Left            =   11160
      TabIndex        =   32
      Top             =   8160
      Width           =   1455
   End
   Begin VB.CommandButton BtnQuitarMarcas 
      Caption         =   "Quitar todos"
      Height          =   315
      Left            =   12720
      TabIndex        =   31
      Top             =   8160
      Width           =   1455
   End
   Begin VB.CommandButton Command5 
      Caption         =   "Command5"
      Height          =   735
      Left            =   15360
      TabIndex        =   28
      Top             =   4800
      Width           =   855
   End
   Begin VB.Frame Frame3 
      Height          =   2295
      Left            =   0
      TabIndex        =   4
      Top             =   0
      Width           =   14280
      Begin VB.CheckBox Checkcero 
         Caption         =   "Importe cero"
         Height          =   255
         Left            =   120
         TabIndex        =   30
         Top             =   1920
         Width           =   1455
      End
      Begin VB.CommandButton Command1 
         Caption         =   "Odenar por...."
         Height          =   315
         Left            =   10560
         TabIndex        =   25
         Top             =   1560
         Width           =   1455
      End
      Begin VB.CommandButton Command3 
         Height          =   315
         Left            =   10080
         Picture         =   "frmListadoProdXprovee.frx":0442
         Style           =   1  'Graphical
         TabIndex        =   24
         Top             =   1560
         Width           =   375
      End
      Begin VB.CommandButton cmdConsultar 
         Caption         =   "&Consultar"
         Default         =   -1  'True
         Height          =   735
         Left            =   13200
         Picture         =   "frmListadoProdXprovee.frx":09CC
         Style           =   1  'Graphical
         TabIndex        =   23
         ToolTipText     =   "Realiza la consulta de estado de stock"
         Top             =   360
         Width           =   855
      End
      Begin VB.CommandButton btnLimpiar 
         Caption         =   "&Limpiar"
         Height          =   735
         Left            =   12240
         Picture         =   "frmListadoProdXprovee.frx":1CF2
         Style           =   1  'Graphical
         TabIndex        =   22
         ToolTipText     =   "Limpia los combos para filtrar datos"
         Top             =   360
         Width           =   855
      End
      Begin VB.ComboBox cmbsubrubros 
         Height          =   315
         Left            =   5640
         Style           =   2  'Dropdown List
         TabIndex        =   20
         Top             =   1080
         Width           =   3495
      End
      Begin VB.TextBox txtdescripcion 
         Height          =   285
         Left            =   1800
         TabIndex        =   19
         Top             =   1080
         Width           =   3735
      End
      Begin VB.CommandButton Command2 
         Height          =   285
         Left            =   5160
         Picture         =   "frmListadoProdXprovee.frx":2F40
         Style           =   1  'Graphical
         TabIndex        =   15
         Top             =   480
         Width           =   375
      End
      Begin VB.CommandButton Command4 
         Caption         =   "......"
         Height          =   285
         Left            =   4800
         TabIndex        =   10
         Top             =   480
         Width           =   375
      End
      Begin VB.TextBox txtcoddesde 
         Height          =   285
         Left            =   120
         TabIndex        =   6
         Top             =   1080
         Width           =   1695
      End
      Begin VB.ComboBox cmbtipos 
         Height          =   315
         Left            =   5640
         Style           =   2  'Dropdown List
         TabIndex        =   5
         Top             =   480
         Width           =   3495
      End
      Begin VB.Label lblOrdenar 
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   120
         TabIndex        =   26
         Top             =   1560
         Width           =   9975
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Sub rubro de productos"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   5640
         TabIndex        =   21
         Top             =   840
         Width           =   2010
      End
      Begin VB.Label lblidproveedor 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0"
         Height          =   315
         Left            =   2160
         TabIndex        =   14
         Top             =   240
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.Label Label12 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Proveedor:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   195
         Left            =   120
         TabIndex        =   13
         Top             =   240
         Width           =   945
      End
      Begin VB.Label lbldesproveedor 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   840
         TabIndex        =   12
         Top             =   480
         Width           =   3975
      End
      Begin VB.Label lblcodigoproveedor 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   120
         TabIndex        =   11
         Top             =   480
         Width           =   735
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Descripcion"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   1800
         TabIndex        =   9
         Top             =   840
         Width           =   1005
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Codigo"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   120
         TabIndex        =   8
         Top             =   840
         Width           =   600
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Rubro de productos"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   5640
         TabIndex        =   7
         Top             =   240
         Width           =   1695
      End
   End
   Begin VB.Frame Frame1 
      Height          =   1095
      Left            =   0
      TabIndex        =   0
      Top             =   8520
      Width           =   14295
      Begin VB.CommandButton Btnredondeo 
         Caption         =   "Redondeo"
         Height          =   735
         Left            =   7320
         Picture         =   "frmListadoProdXprovee.frx":34CA
         Style           =   1  'Graphical
         TabIndex        =   29
         Top             =   240
         Width           =   1095
      End
      Begin VB.CommandButton btnaumentoXporc 
         Caption         =   "&Aumentos X %"
         Height          =   735
         Left            =   10440
         Picture         =   "frmListadoProdXprovee.frx":3A54
         Style           =   1  'Graphical
         TabIndex        =   18
         Top             =   240
         Width           =   855
      End
      Begin VB.CommandButton btnGuardarcambios 
         Caption         =   "&Guardar cambios"
         Height          =   735
         Left            =   9480
         Picture         =   "frmListadoProdXprovee.frx":3FDE
         Style           =   1  'Graphical
         TabIndex        =   17
         ToolTipText     =   "Imprime el Listado de estado de stock mostrado en pantalla"
         Top             =   240
         Width           =   855
      End
      Begin VB.CommandButton btnEliminarart 
         Caption         =   "&Eliminar"
         Height          =   735
         Left            =   8520
         Picture         =   "frmListadoProdXprovee.frx":4568
         Style           =   1  'Graphical
         TabIndex        =   16
         ToolTipText     =   "Exporta el listado a un archivo de Excel"
         Top             =   240
         Width           =   855
      End
      Begin VB.CommandButton btnSalir 
         Caption         =   "Salir"
         Height          =   735
         Left            =   13320
         Picture         =   "frmListadoProdXprovee.frx":4F6A
         Style           =   1  'Graphical
         TabIndex        =   3
         ToolTipText     =   "Sale de la consulta de Stock"
         Top             =   240
         Width           =   855
      End
      Begin VB.CommandButton btnImprimir 
         Caption         =   "&Imprimir"
         Height          =   735
         Left            =   12360
         Picture         =   "frmListadoProdXprovee.frx":53AC
         Style           =   1  'Graphical
         TabIndex        =   2
         ToolTipText     =   "Imprime el Listado de estado de stock mostrado en pantalla"
         Top             =   240
         Width           =   855
      End
      Begin VB.CommandButton BtnexpExcel 
         Caption         =   "&Excel"
         Height          =   735
         Left            =   11400
         Picture         =   "frmListadoProdXprovee.frx":57EE
         Style           =   1  'Graphical
         TabIndex        =   1
         ToolTipText     =   "Exporta el listado a un archivo de Excel"
         Top             =   240
         Width           =   855
      End
   End
   Begin MSComDlg.CommonDialog Controles 
      Left            =   15120
      Top             =   3960
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MSFlexGridLib.MSFlexGrid Grd 
      Height          =   5775
      Left            =   0
      TabIndex        =   27
      Top             =   2280
      Width           =   14280
      _ExtentX        =   25188
      _ExtentY        =   10186
      _Version        =   393216
      FixedCols       =   0
      AllowBigSelection=   0   'False
      AllowUserResizing=   1
   End
End
Attribute VB_Name = "frmListadoProdXprovee"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit



Dim aux As String


Dim sqlord As String
Dim BL As String

Dim xordensql As String



Dim conn As New ADODB.Connection

Const fmtNro = "####,##0.00"


Dim xtipo As Long

Dim xsubtipo As Long


Dim BLSTR As String














Private Sub btnaumentoXporc_Click()


FormINGPORCAUMENTOSS.Show vbModal




End Sub

Private Sub btnEliminarart_Click()

Dim sqla As String

Dim sMsg As String


If Me.Grd.Rows > 1 Then
    sMsg = "¿Confirma Eliminar? "
    sMsg = sMsg & Chr(13) & Me.Grd.TextMatrix(Grd.RowSel, 2)
    sMsg = sMsg & Chr(13) & Me.Grd.TextMatrix(Grd.RowSel, 5)
    sMsg = sMsg & Chr(13) & Me.Grd.TextMatrix(Grd.RowSel, 6)
    'sMsg = sMsg & Chr(13) & Me.Grd.TextMatrix(Grd.RowSel, 5)

    If MsgBox(sMsg, vbYesNo + vbInformation, "Atencion") = vbYes Then
        
        sqla = " DELETE * From Productos WHERE Productos.ID= " & CLng(Me.Grd.TextMatrix(Grd.RowSel, 0))
        conn.Execute sqla
        
        Call ConfGrilla
        Call loadbus
    End If

End If





End Sub

Private Sub BtnexpExcel_Click()
    
    
    
On Error GoTo cancelar
Dim NombreArchivo As String

'Controles.Filter = "Archivos de texto (*.txt)|*.txt|texto enriquecido_(*.rtf)|*.rtf|archivos de cllipper5(*.prg)|*.prg| todos los archivos(*.*)|*.* "

Controles.Filter = "Archivos de Excel (*.xls)|*.xls|*.* "
Controles.FilterIndex = 1
Controles.ShowSave
NombreArchivo = Controles.FileName

'If Controles.FilterIndex <> 2 Then
'    Texto.SaveFile NombreArchivo, rtfText
'Else
'If Right(NombreArchivo, 3) <> "rtf" Then
'    NombreArchivo = Left(NombreArchivo, Len(NombreArchivo) - 3) & "rtf"
'End If
'Texto.SaveFile NombreArchivo

'If Exportar_Excel(App.Path & "\libro1.xls", Grd) Then
If Exportar_Excel(NombreArchivo, Grd) Then
    MsgBox " Datos exportados en " & NombreArchivo, vbInformation
End If



cancelar:
Exit Sub

    



End Sub

Private Sub btnGuardarcambios_Click()

Dim sqla As String

Dim i As Integer
Dim n As Integer



'sSql = "UPDATE Laboratorios SET " & _
               " Nombre = '" & txtNombre.Text & "' ," & _
               " Registro = '" & Me.txtRegistro.Text & "' ," & _
               " Deleted = 0, " & _
               " IdLastUser = '" & GL_UserID & "'" & _
               " WHERE id = " & nId



If Me.Grd.Rows > 1 Then
    
    If MsgBox("¿Confirma actualizar todos los datos modificados?", vbYesNo + vbInformation, "Atencion") = vbYes Then
        For n = 1 To Grd.Rows - 1
            If Me.Grd.TextMatrix(n, 12) = Chr(254) Then
                If Me.Grd.TextMatrix(n, 11) = "M" Then
                    sqla = " UPDATE Productos SET " & _
                           " Productos.PVtaAnterior = " & CDbl(Me.Grd.TextMatrix(n, 7)) & " , " & _
                           " Productos.PrecioBase = " & CDbl(Grd.TextMatrix(n, 8)) & " , " & _
                           " Productos.Utilidad = " & CDbl(Grd.TextMatrix(n, 9)) & " , " & _
                           " Productos.PrecioVta = " & CDbl(Grd.TextMatrix(n, 10)) & " " & _
                           " WHERE  Productos.ID = " & CLng(Grd.TextMatrix(n, 0))
                    conn.Execute sqla
                End If
            End If
        Next n
        
        Call ConfGrilla
        Call loadbus
        Call pongocuadrosss
        
    
    End If

End If






End Sub

Private Sub BtnImprimir_Click()


Call ImprimirListado

End Sub

Private Sub btnLimpiar_Click()


xtipo = 0
xsubtipo = 0

Call ConfGrilla
Call levantotipos

txtcoddesde.Text = ""
txtdescripcion.Text = ""

lblcodigoproveedor.Caption = ""
lbldesproveedor.Caption = ""
lblidproveedor.Caption = 0


Checkcero.Value = 0







End Sub


Private Sub BtnMarcaTodo_Click()



Dim n As Integer




With Grd
    For n = 1 To .Rows - 1
        .Row = n
        .Col = 12
        '.CellFontName = "Wingdings"
        '.CellFontSize = 14
        '.CellAlignment = flexAlignCenterCenter
        .TextMatrix(n, 12) = Chr(254)
    Next n
End With



End Sub

Private Sub BtnQuitarMarcas_Click()



'MsgBox Chr(254)
'MsgBox Chr(168)




Dim n As Integer




With Grd
    For n = 1 To .Rows - 1
        .Row = n
        .Col = 12
        '.CellFontName = "Wingdings"
        '.CellFontSize = 14
        '.CellAlignment = flexAlignCenterCenter
        .TextMatrix(n, 12) = Chr(168)
    Next n
End With







End Sub

Private Sub Btnredondeo_Click()

Call REdondeoossx


End Sub

Private Sub BtnSalir_Click()
Unload Me


End Sub





Private Sub cmbsubrubros_Click()


With cmbsubrubros
    If .Text <> "Todos" Then
        xsubtipo = .ItemData(.ListIndex)
    Else
        xsubtipo = 0
    End If
End With


End Sub

Private Sub cmbtipos_Click()


With cmbtipos
    If .Text <> "Todos" Then
        xtipo = .ItemData(.ListIndex)
    Else
        xtipo = 0
    End If
End With




End Sub

Private Sub cmdConsultar_Click()

Call ConfGrilla
Call loadbus
Call pongocuadrosss

End Sub



Private Sub Command1_Click()

With frmBUS_ParaOrdenar
    .lbldestino.Caption = "ListProductos"
    .Show vbModal
End With

End Sub

Private Sub Command2_Click()

Me.lblcodigoproveedor.Caption = ""
Me.lbldesproveedor.Caption = ""
Me.lblidproveedor.Caption = 0



End Sub

Private Sub Command3_Click()

Me.lblOrdenar.Caption = ""

End Sub

Private Sub Command4_Click()


OPIMPRIMIR = ""
OPIMPRIMIR = "ADDPROVLISTPROD"
frmBUSPROVEEDORES.Show vbModal
OPIMPRIMIR = ""



End Sub

Private Sub Command5_Click()


Dim s As Integer

With Me.Grd
    For s = 2 To 11
        .Row = 0
        .Col = s
        MsgBox .ColWidth(s)
    Next s
End With


End Sub

Private Sub Form_Load()






If Principal.lblflato.BorderStyle = 0 Then
    Me.BackColor = &H8000000F
    conn.ConnectionString = Connect
Else
    Me.BackColor = &H80&
    conn.ConnectionString = ConnectPRUEBA
End If
conn.Open


Call CenterWin(Me)

Call ConfGrilla
Call levantotipos
Me.txtcoddesde.Text = ""
Me.lblcodigoproveedor.Caption = ""
Me.lbldesproveedor.Caption = ""
Me.lblidproveedor.Caption = 0





    Call PieDeFormulario(Me)
End Sub






















Private Sub loadbus()
    
    
    Dim rs As New ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    Dim sql1 As String
    Dim sql As String
    
    Dim i0 As Integer
    
    sql = ""
    
    
    
    
    
    
    If xtipo > 0 Then
        sql1 = sql1 & " AND Productos.Tipo = " & xtipo
    End If
    
    
    
    If xsubtipo > 0 Then
        sql1 = sql1 & " AND Productos.subtipo = " & xsubtipo
    End If
    
    
    
    If CLng(lblidproveedor.Caption) > 0 Then
        sql1 = sql1 & " AND Productos.Proveedor=" & Me.lblidproveedor.Caption
    End If
    
    
    
    
    
    If Me.txtcoddesde.Text <> "" Then
        sql1 = sql1 & " AND Productos.Codigoart  LIKE  '%" & txtcoddesde.Text & "%'"
    End If
    
    
    
    If txtdescripcion.Text <> "" Then
        sql1 = sql1 & " AND Productos.Descripcion  LIKE  '%" & txtdescripcion.Text & "%'"
    End If
    
    
    
    
    If Me.Checkcero.Value = 1 Then
        
        sql1 = sql1 & " AND Productos.PrecioVta =  0  "
    
    
    End If
    
    
    
    
    
    
    
    
    'If Len(Trim$(Me.txtbuscodigo.Text)) > 0 Then
    '    sSql = " trim(Ucase(Codigoart)) LIKE '%" & UCase(Me.txtbuscodigo.Text) & "%'"
    'End If
    
    
    'If Len(Trim$(Me.txtBusdescripcion.Text)) > 0 Then
    '    sSql = IIf(Len(sSql) > 0, sSql & " AND ", "")
    '    sSql = sSql & " TRIM(UCASE(Productos.Descripcion)) LIKE   '%" & UCase(Trim(Me.txtBusdescripcion.Text)) & "%'"
    'End If
    
    
    
    
    
    
    
    
    
    
    
    
    
    
    'sql = " SELECT Stock.IdArticulo, Productos.Codigoart, Productos.Descripcion, Productos.tipo, Tipodeproductos.Descripcion, Sum([Stock].[Cantidad]*IIf([Stock].[EoS]='E',1,-1)) AS Stock, Stock.Anulado , Productos.UnidadVta  " & _
          " FROM (Stock INNER JOIN Productos ON Stock.IdArticulo = Productos.ID) INNER JOIN Tipodeproductos ON Productos.tipo = Tipodeproductos.Codigo " & _
          " GROUP BY Stock.IdArticulo, Productos.Codigoart, Productos.Descripcion, Productos.tipo, Tipodeproductos.Descripcion, Stock.Anulado ,  Productos.UnidadVta  " & _
          " HAVING  ((Stock.Anulado)=False) " & sql1 & _
          IIf(Len(sqlord) > 0, "  ORDER BY " & sqlord, " ORDER BY Productos.Descripcion ")
    
    
    
    
    'sql = " SELECT Productos.ID, Productos.Codigoart, Productos.Descripcion, Productos.Proveedor, Productos.Claverefdelprov, Productos.Tipo, Productos.PrecioVta, Tipodeproductos.Descripcion, Proveedores.Codigo, Proveedores.RazonSoc, Productos.Activo " & _
          " FROM (Productos INNER JOIN Tipodeproductos ON Productos.Tipo = Tipodeproductos.Codigo) INNER JOIN Proveedores ON Productos.Proveedor = Proveedores.Id " & _
          " WHERE (((Productos.Activo)=True)) " & sql1 & _
          IIf(Len(sqlord) > 0, "  ORDER BY " & sqlord, " ORDER BY Productos.Descripcion ")
    
    
    
    
    
    'sql = " SELECT Productos.ID, Productos.Codigoart, Productos.Descripcion, Productos.Proveedor, Productos.Claverefdelprov, Productos.Tipo, Productos.PrecioVta, Tipodeproductos.Descripcion, Proveedores.Codigo, Proveedores.RazonSoc, Productos.Activo, Productos.Utilidad, Productos.PrecioBase, Productos.IVA, Productos.ImpVTA " & _
         " FROM (Productos INNER JOIN Tipodeproductos ON Productos.Tipo = Tipodeproductos.Codigo) INNER JOIN Proveedores ON Productos.Proveedor = Proveedores.Id " & _
         " WHERE (((Productos.Activo)=True)) " & sql1 & _
          IIf(Len(sqlord) > 0, "  ORDER BY " & sqlord, " ORDER BY Productos.Descripcion ")
    
    
    
    
    
    
    
        'sSql = " SELECT Productos.ID , Tipodeproductos.Descripcion , subtiposdeproductos.Descripcion  , Productos.Codigoart , Productos.Descripcion  " & txtprecios & _
           " FROM (Productos INNER JOIN Tipodeproductos ON Productos.Tipo = Tipodeproductos.Codigo) INNER JOIN subtiposdeproductos ON Productos.subtipo = subtiposdeproductos.Codigo " & _
           " Where (((Productos.ELIMINADO) = False) " & IIf(Len(sSql) > 0, " AND " & sSql, "") & ")" & _
           " ORDER BY Tipodeproductos.Descripcion, subtiposdeproductos.Descripcion, Productos.Descripcion  "

    
    
    
    
    
    
    
    
  'sql = " SELECT Productos.ID, Tipodeproductos.Descripcion, subtiposdeproductos.Descripcion, Productos.Codigoart, Productos.Descripcion, Productos.PVtaAnterior, Productos.PrecioBase, Productos.Utilidad, ([PrecioBase]*(1+([Utilidad]/100))) AS PrecioVta, Productos.subtipo, Productos.Tipo " & _
          " FROM (Productos INNER JOIN Tipodeproductos ON Productos.Tipo = Tipodeproductos.Codigo) INNER JOIN subtiposdeproductos ON Productos.subtipo = subtiposdeproductos.Codigo " & _
          " Where (((Productos.ELIMINADO) = False)) " & sql1 & _
          IIf(Len(sqlord) > 0, "  ORDER BY " & sqlord, " ORDER BY Productos.Descripcion ")
    
    
    
    
    
    
    
    
    
    
    
    
   sql = " SELECT Productos.ID, Tipodeproductos.Descripcion, subtiposdeproductos.Descripcion, Productos.Claverefdelprov, Productos.Codigoart, Productos.Descripcion, Productos.PVtaAnterior, Productos.PrecioBase, Productos.Utilidad, ([PrecioBase]*(1+([Utilidad]/100))) AS PrecioVta, Productos.Tipo, Productos.subtipo, Productos.Activo, Productos.Proveedor " & _
        " FROM (Productos INNER JOIN Tipodeproductos ON Productos.Tipo = Tipodeproductos.Codigo) INNER JOIN subtiposdeproductos ON Productos.subtipo = subtiposdeproductos.Codigo " & _
        " Where (((Productos.ELIMINADO) = False) And ((Productos.Activo) = True)  " & sql1 & " ) " & _
         IIf(Me.lblOrdenar.Caption <> "", " order by " & Me.lblOrdenar.Caption, " ORDER BY Tipodeproductos.Descripcion, subtiposdeproductos.Descripcion, Productos.Descripcion ")
    
    
    
    
    
    
    
    rs.Open sql, conn, adLockOptimistic
    
    If (rs.BOF And rs.EOF) = False Then
        rs.MoveFirst
        Do While Not rs.EOF
            Me.Grd.AddItem ""
            i0 = i0 + 1
            
            
        
        
        
        '.TextMatrix(0, 0) = ""
        '.TextMatrix(0, 1) = "##"
        '.TextMatrix(0, 2) = "Rubro"
        '.TextMatrix(0, 3) = "Sub Rubro"
        '.TextMatrix(0, 4) = "CodProv"
        '.TextMatrix(0, 5) = "Codigo"
        '.TextMatrix(0, 6) = "Descripción"
        '.TextMatrix(0, 7) = "PAnt"
        '.TextMatrix(0, 8) = "PBase"
        '.TextMatrix(0, 9) = "Util"
        '.TextMatrix(0, 10) = "PVenta"
        '.TextMatrix(0, 11) = ""
        '.TextMatrix(0, 12) = ""

        
            
            Grd.TextMatrix(Grd.Rows - 1, 0) = rs.Fields!Id
            Grd.TextMatrix(Grd.Rows - 1, 1) = i0
            Grd.TextMatrix(Grd.Rows - 1, 2) = rs.Fields("Tipodeproductos.Descripcion").Value
            Grd.TextMatrix(Grd.Rows - 1, 3) = rs.Fields("subtiposdeproductos.Descripcion").Value
            Grd.TextMatrix(Grd.Rows - 1, 4) = rs.Fields!Claverefdelprov
            Grd.TextMatrix(Grd.Rows - 1, 5) = rs.Fields!Codigoart
            Grd.TextMatrix(Grd.Rows - 1, 6) = rs.Fields("Descripcion").Value
            Grd.TextMatrix(Grd.Rows - 1, 7) = Format(rs.Fields!PVtaAnterior, fmtIMPORTE2)
            Grd.TextMatrix(Grd.Rows - 1, 8) = Format(rs.Fields("PrecioBase").Value, fmtIMPORTE2)
            Grd.TextMatrix(Grd.Rows - 1, 9) = Format(rs.Fields!Utilidad, fmtIMPORTE2)
            Grd.TextMatrix(Grd.Rows - 1, 10) = Format(rs.Fields!PrecioVta, fmtIMPORTE2)
            
            
            
            
            'Grd.Row = Grd.Rows - 1
            'Grd.Col = 11
            'Grd.CellFontName = "Wingdings"
            'Grd.CellFontSize = 14
            'Grd.CellAlignment = flexAlignCenterCenter
            
            
            
            
            
            'Grd.TextMatrix(Grd.Rows - 1, 11) = Chr(168)
                
            
            
            
            
            
            '.TextMatrix(Fila, NumeroCampo) = Chr(254) ' true
            '.TextMatrix(Fila, NumeroCampo) = Chr(168) ' false
            
            
            
            rs.MoveNext
        Loop
    End If
    rs.Close
    
    
                
                
                
                
                
                
                
      '.Row = Fila ' se posiciona en la fila
       '                 .Col = c '  .. en la columna
                        ' cambia la fuente para esta celda
        '                .CellFontName = "Wingdings"
         '               .CellFontSize = 14
          '              .CellAlignment = flexAlignCenterCenter
                        ' edita la celda
           '             If objRst(NumeroCampo).Value = True Then
            '                .TextMatrix(Fila, NumeroCampo) = Chr(254) ' false
             '           Else
              '              .TextMatrix(Fila, NumeroCampo) = Chr(168) ' true
               '         End If
                '    End With
                
                
                
                
                
                
                
                
                    

End Sub








Private Function ConfGrilla()
    Dim s As Integer
    With Me.Grd
        
        '.FixedCols = 0
        '.FixedCols = 1
        
        .Font.Size = 8
        
        .Clear
        .Cols = 13
        .FixedCols = 2

        .Rows = 1
        
        .ColWidth(0) = 0
        
        .ColWidth(1) = 500
        
        .ColWidth(2) = 2050
        .ColWidth(3) = 1000
        
        .ColWidth(4) = 1100
        .ColWidth(5) = 1100
        .ColWidth(6) = 3400
        
        
        .ColWidth(7) = 920
        .ColWidth(8) = 920
        .ColWidth(9) = 920
        .ColWidth(10) = 920
        
        .ColWidth(11) = 0
        .ColWidth(12) = 400
        
        .TextMatrix(0, 0) = ""
        .TextMatrix(0, 1) = "##"
        .TextMatrix(0, 2) = "Rubro"
        .TextMatrix(0, 3) = "Sub Rubro"
        .TextMatrix(0, 4) = "CodProv"
        .TextMatrix(0, 5) = "Codigo"
        .TextMatrix(0, 6) = "Descripción"
        .TextMatrix(0, 7) = "PAnt"
        .TextMatrix(0, 8) = "PBase"
        .TextMatrix(0, 9) = "Util"
        .TextMatrix(0, 10) = "PVenta"
        .TextMatrix(0, 11) = ""
        .TextMatrix(0, 12) = ""
        
        
        For s = 2 To 12
            .Row = 0
            .Col = s
            .CellFontBold = True
            .CellBackColor = vbCyan
        
        Next s
        
        
        
        
        
            
      
        
        
        
        
        .ColAlignment(2) = 1
        .ColAlignment(3) = 1
        .ColAlignment(4) = 1
        .ColAlignment(5) = 1
        .ColAlignment(6) = 1
        
        
        .ColAlignment(7) = 7
        .ColAlignment(8) = 7
        .ColAlignment(9) = 7
        .ColAlignment(10) = 7
        
        
        
        
        
        
        
        
        
        
        
        
        
        
        '.MergeCol(2) = True
        '.MergeCol(3) = True
        '.MergeCol(4) = True
        '.MergeCol(5) = True
        
        '.MergeRow(0) = True

        
        
    End With
    
End Function














Private Sub Form_Unload(Cancel As Integer)

    On Error Resume Next
    conn.Close

End Sub








Private Function levantotipos()

Dim sql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset


sql = " SELECT Codigo, Descripcion  From Tipodeproductos ORDER BY Descripcion "
rs.Open sql, conn, adLockOptimistic

cmbtipos.Clear
cmbtipos.AddItem "Todos"

If (rs.BOF And rs.EOF) = False Then
    rs.MoveFirst
    Do While Not rs.EOF
        cmbtipos.AddItem rs.Fields!Descripcion & " - " & rs.Fields!Codigo
        cmbtipos.ItemData(cmbtipos.ListCount - 1) = rs.Fields!Codigo
        rs.MoveNext
    Loop
End If

cmbtipos.ListIndex = 0
rs.Close


sql = " SELECT Codigo, Descripcion From subtiposdeproductos ORDER BY Descripcion "
rs.Open sql, conn, adLockOptimistic
With cmbsubrubros
    .Clear
    .AddItem "Todos"
    If (rs.BOF And rs.EOF) = False Then
        rs.MoveFirst
        Do While Not rs.EOF
            .AddItem rs.Fields!Descripcion & " - " & rs.Fields!Codigo
            .ItemData(.ListCount - 1) = rs.Fields!Codigo
            rs.MoveNext
        Loop
    End If
    .ListIndex = 0
End With
rs.Close


End Function




Private Sub Grd_Click()


'.TextMatrix(Fila, NumeroCampo) = Chr(254) ' false
'.TextMatrix(Fila, NumeroCampo) = Chr(168) ' true

With Grd
    If .TextMatrix(.RowSel, 12) = Chr(168) Then
        .TextMatrix(.RowSel, 12) = Chr(254)
    Else
        .TextMatrix(.RowSel, 12) = Chr(168)
    End If
End With



End Sub

Private Sub Grd_DblClick()


If Me.Grd.Rows > 1 Then
    With frmModpreciosXListprod
        .txtcodigo.Text = Me.Grd.TextMatrix(Me.Grd.RowSel, 5)
        .txtdescripcion.Text = Me.Grd.TextMatrix(Me.Grd.RowSel, 6)
        .Lbltipodeproducto.Caption = Me.Grd.TextMatrix(Me.Grd.RowSel, 2)
        .txtimpuestocaperco.Text = Format(Me.Grd.TextMatrix(Me.Grd.RowSel, 7), fmtIMPORTE2)
        .txtPreciobase.Text = Format(Me.Grd.TextMatrix(Me.Grd.RowSel, 8), fmtIMPORTE2)
        .txtUtilidad.Text = Format(Me.Grd.TextMatrix(Me.Grd.RowSel, 9), fmtIMPORTE2)
        .LblprecioVTA.Caption = Format(Me.Grd.TextMatrix(Me.Grd.RowSel, 10), fmtIMPORTE2)
        
        .lblprecioparaanterior.Caption = Format(Grd.TextMatrix(Grd.RowSel, 10), fmtIMPORTE2)
        
        .Show vbModal
    End With
End If



End Sub

Private Sub txtcoddesde_KeyPress(KeyAscii As Integer)

Dim f As String
f = UCase(Chr(KeyAscii))
KeyAscii = Asc(f)


End Sub










    Private Function Exportar_Excel(sOutputPath As String, FlexGrid As Object) As Boolean
      
        On Error GoTo Error_Handler
      
        Dim o_Excel     As Object
        Dim o_Libro     As Object
        Dim o_Hoja      As Object
        Dim Fila        As Long
        Dim Columna     As Long
          
        ' -- Crea el objeto Excel, el objeto workBook y el objeto sheet
        Set o_Excel = CreateObject("Excel.Application")
        Set o_Libro = o_Excel.Workbooks.Add
        Set o_Hoja = o_Libro.Worksheets.Add
          
        ' -- Bucle para Exportar los datos
        With FlexGrid
            For Fila = 1 To .Rows - 1
                For Columna = 0 To .Cols - 1
                    o_Hoja.Cells(Fila, Columna + 1).Value = .TextMatrix(Fila, Columna)
                Next
            Next
        End With
        o_Libro.Close True, sOutputPath
        ' -- Cerrar Excel
        o_Excel.Quit
        ' -- Terminar instancias
        Call ReleaseObjects(o_Excel, o_Libro, o_Hoja)
        Exportar_Excel = True
    Exit Function
      
    ' -- Controlador de Errores
Error_Handler:
        ' -- Cierra la hoja y el la aplicación Excel
        If Not o_Libro Is Nothing Then: o_Libro.Close False
        If Not o_Excel Is Nothing Then: o_Excel.Quit
        Call ReleaseObjects(o_Excel, o_Libro, o_Hoja)
        If Err.Number <> 1004 Then MsgBox Err.Description, vbCritical
    End Function
    
    
    ' -------------------------------------------------------------------
    ' \\ -- Eliminar objetos para liberar recursos
    ' -------------------------------------------------------------------
    Private Sub ReleaseObjects(o_Excel As Object, o_Libro As Object, o_Hoja As Object)
        If Not o_Excel Is Nothing Then Set o_Excel = Nothing
        If Not o_Libro Is Nothing Then Set o_Libro = Nothing
        If Not o_Hoja Is Nothing Then Set o_Hoja = Nothing
    End Sub
    
    
    
    
    
    
Public Function proveedordelprod(n As Long)

Dim sSql As String
Dim sRsA As New ADODB.Recordset


'sSql = " SELECT Tipodeproductos.Codigo, Tipodeproductos.Descripcion From Tipodeproductos WHERE  Tipodeproductos.Codigo = " & n
'sRsA.Open ssql, sConn, adOpenDynamic, adLockOptimistic




sSql = "  SELECT  * From Proveedores  WHERE  Proveedores.Id = " & n

sRsA.Open sSql, conn, adOpenStatic, adLockOptimistic

If (sRsA.BOF And sRsA.EOF) = False Then
    Me.lblidproveedor.Caption = sRsA.Fields!Id
    Me.lblcodigoproveedor.Caption = sRsA.Fields!Codigo
    Me.lbldesproveedor.Caption = sRsA.Fields!RazonSoc

End If
sRsA.Close




End Function







Public Function aumentossx(nn As Double)

Dim i As Integer
Dim n As Integer
Dim nRecargo As Double
Dim nNeg As Double


With Grd

'If nn > 0 Then
    If .Rows > 1 Then
        For n = 1 To .Rows - 1
            If .TextMatrix(n, 12) = Chr(254) Then
                If IsNumeric(.TextMatrix(n, 8)) Then
                    .TextMatrix(n, 7) = Format(CDbl(.TextMatrix(n, 10)), fmtIMPORTE2)
                    If nn > 0 Then
                        .TextMatrix(n, 8) = CDbl(.TextMatrix(n, 8)) * (1 + (nn / 100))
                    ElseIf nn < 0 Then
                        nNeg = nn * -1
                        .TextMatrix(n, 8) = CDbl(.TextMatrix(n, 8)) / (1 + (nNeg / 100))
                    End If
                    .TextMatrix(n, 8) = Format(.TextMatrix(n, 8), fmtIMPORTE2)
                    nRecargo = 1 + (CDbl(.TextMatrix(n, 9)) / 100)
                    .TextMatrix(n, 10) = (CDbl(.TextMatrix(n, 8)) * nRecargo)
                    .TextMatrix(n, 10) = Format(.TextMatrix(n, 10), fmtIMPORTE2)
                    .TextMatrix(n, 11) = "M"
                End If
            End If
        Next n
    End If
'End If


End With






End Function

    


















Private Sub ImprimirListado()

Dim nDesp As Long
Dim gcol As Long
Dim Printcol As Double

Dim sTemp As String
Dim lPrintHeader As Boolean


Dim aux As String



'If printerpdfsn = False Then
'    printerqueuso = printeractual
'Else
'    printerqueuso = "MagicPDF"
'End If
    
'Dim Prt As Printer
'' Establece la impresora que se utilizará para imprimir
'For Each Prt In Printers
'    If Prt.DeviceName = printerqueuso Then
'        Set Printer = Prt
'    End If
'Next


Printer.Orientation = 1
Printer.PaperSize = vbPRPSA4
Printer.ScaleMode = vbCentimeters


BLSTR = "                                                                                            "

lPrintHeader = True
    
If lPrintHeader Then
    Call PrintHeadMAC
    lPrintHeader = False
End If
    

With Me.Grd
    For nDesp = 1 To .Rows - 1
        
        If lPrintHeader Then
            Call PrintHeadMAC
            lPrintHeader = False
        End If
        
        Printer.FontBold = False
        Printer.Font.Bold = False
        Printer.Font.Size = 8
        Printer.Font.Name = "Tahoma"
        
        
        
        
        
                'aux = Right("00,000.00", Len(Format(gridDetalle.TextMatrix(nDesp, 10), "#,##0.00")))
                'Printer.CurrentX = 17.5 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
                'Printer.Print Format(gridDetalle.TextMatrix(nDesp, 10), "#,##0.00")

        
        'If nDesp = .Rows - 1 Then
        
       '     Printer.Line (0, Printer.CurrentY + 0.2)-(Printer.ScaleWidth, Printer.CurrentY + 0.2)
       '     Printer.CurrentY = Printer.CurrentY + 0.2
       '     Printer.Font.Bold = True
       ' End If
        
        
        
        For gcol = 2 To .Cols - 1
            
            If .ColWidth(gcol) > 200 Or gcol = 2 Or gcol = .Cols - 1 Then
            
            
            
            
            If gcol = 2 Then
                Printer.CurrentX = 0
                Printer.Print .TextMatrix(nDesp, gcol);
                
                'Printer.Print Left$(.TextMatrix(nDesp, gcol) & "" & BL$, 25);
            
            ElseIf gcol = 6 Then
                Printer.CurrentX = Printcol
                Printer.Print Left$(.TextMatrix(nDesp, gcol) & "" & BL$, 25);
            
            
            ElseIf gcol > 6 And gcol < .Cols - 1 Then
            
                
                aux = Right("00,000.00", Len(Format(.TextMatrix(nDesp, gcol), "#,##0.00")))
                Printer.CurrentX = Printcol + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
                Printer.Print Format(.TextMatrix(nDesp, gcol), "#,##0.00");
                
            
            
            ElseIf gcol = .Cols - 1 Then
                
                'Printer.CurrentX = Printcol
                'Printer.Print  .TextMatrix(nDesp, gcol)
                
                aux = Right("00,000.00", Len(Format(.TextMatrix(nDesp, gcol), "#,##0.00")))
                Printer.CurrentX = Printcol + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
                Printer.Print Format(.TextMatrix(nDesp, gcol), "#,##0.00")
                
            
            
            
            
            
            
            Else
                Printer.CurrentX = Printcol
                Printer.Print .TextMatrix(nDesp, gcol);
            End If
            
            
            
            Printcol = Printcol + (.ColWidth(gcol) / 620)
                
                
             
             
             
        End If
        
        Next gcol
        
        Printcol = 0
        
        If (Printer.Height - Printer.CurrentY) <= (16810) Then
            lPrintHeader = True
            Printer.NewPage
        End If
    
    Next nDesp

End With




'Printer.Line (0, Printer.CurrentY + 0.2)-(Printer.ScaleWidth, Printer.CurrentY + 0.2)
'Printer.CurrentY = Printer.CurrentY + 0.2



'Printer.Font.Bold = True
'Printer.Font.Size = 8
'Printer.Font.Name = "Tahoma"



'Printer.CurrentX = 13
'Printer.Print "Neto negocio:";
'Printer.CurrentX = 16
'Printer.Print Me.lblNegocio.Caption


'Printer.CurrentX = 13
'Printer.Print "Neto exterior:";
'Printer.CurrentX = 16
'Printer.Print Me.lblExterior.Caption


'Printer.CurrentX = 13
'Printer.Print "Total:";
'Printer.CurrentX = 16
'Printer.Print Me.lbltotal



'Printer.Line (0, Printer.CurrentY + 0.2)-(Printer.ScaleWidth, Printer.CurrentY + 0.2)
'Printer.CurrentY = Printer.CurrentY + 0.2



Printer.EndDoc



End Sub


















Private Sub PrintHeadMAC()

Dim sTitulo As String
    
Dim nDesp As Long
Dim gcol As Long
Dim Printcol As Double


Printer.PaperSize = vbPRPSA4
Printer.ScaleMode = vbCentimeters
Printer.Orientation = 1


Printer.FontName = "MS Sans Serif"
Printer.FontSize = 10
Printer.FontBold = True
    

Dim aux As String


'Printer.PaintPicture Picture1.Picture, 0, Printer.CurrentY, 1700, 700, , , 1500, 1000










Printer.CurrentY = Printer.CurrentY + 0.5

sTitulo = ""

Printer.CurrentX = (Printer.ScaleWidth - Printer.TextWidth(sTitulo)) / 2
Printer.FontUnderline = True
Printer.Print sTitulo;
    
Printer.FontUnderline = False


Printer.CurrentX = 17.5
Printer.Print "Pagina: " & Printer.Page





Printer.Print "Listado de productos"
'Printer.Print "Fecha desde:  " & Me.DTPicker1.Value & "  " & " Hasta  " & Me.DTPicker2.Value

Printer.FontSize = 8
Printer.CurrentY = Printer.CurrentY + 0.4
Printer.Line (0, Printer.CurrentY)-(Printer.ScaleWidth, Printer.CurrentY)

    
Printer.CurrentY = Printer.CurrentY + 0.2

With Me.Grd
    For nDesp = 0 To 0
        Printer.FontBold = False
        Printer.Font.Bold = False
        Printer.Font.Size = 8
        Printer.Font.Name = "Tahoma"
        
        
        
        
        
        
        
        
        
        
        For gcol = 2 To .Cols - 1
        
        
        If .ColWidth(gcol) > 200 Or gcol = 2 Or gcol = .Cols - 1 Then

        
            
            If gcol = 2 Then
                Printer.CurrentX = 0
                Printer.Print UCase(.TextMatrix(nDesp, gcol));
                'Printer.Print Left$(.TextMatrix(nDesp, gcol) & "" & BL$, 25);
            
            
            
            ElseIf gcol > 6 And gcol < .Cols - 1 Then
                
                'Printer.CurrentX = Printcol
                'Printer.Print UCase(.TextMatrix(nDesp, gcol))
                
                
                
                aux = Right("00000000", Len(Format(.TextMatrix(nDesp, gcol), "########")))
                Printer.CurrentX = Printcol + Printer.TextWidth("00000000") - Printer.TextWidth(aux)
                Printer.Print Format(.TextMatrix(nDesp, gcol), "########");

            
            
            
            
            ElseIf gcol = .Cols - 1 Then
                
                'Printer.CurrentX = Printcol
                'Printer.Print UCase(.TextMatrix(nDesp, gcol))
                
                
                aux = Right("000000000", Len(Format(.TextMatrix(nDesp, gcol), "#########")))
                Printer.CurrentX = Printcol + Printer.TextWidth("000000000") - Printer.TextWidth(aux)
                Printer.Print Format(.TextMatrix(nDesp, gcol), "#########")

            
            
            
            
            
            Else
                Printer.CurrentX = Printcol
                Printer.Print UCase(.TextMatrix(nDesp, gcol));
            End If
            
            
        End If
            
            
        Printcol = Printcol + (.ColWidth(gcol) / 620)
        
        Next gcol
        
        Printcol = 0
    
    Next nDesp
End With

Printer.FontSize = 8
Printer.CurrentY = Printer.CurrentY + 0.2
Printer.Line (0, Printer.CurrentY)-(Printer.ScaleWidth, Printer.CurrentY)

Printer.CurrentY = Printer.CurrentY + 0.2


    
End Sub























Private Function REdondeoossx()

Dim i As Integer
Dim n As Integer

Dim nRecargo As Double
Dim xunit As Double




    If Me.Grd.Rows > 1 Then
        For n = 1 To Grd.Rows - 1
            If IsNumeric(Me.Grd.TextMatrix(n, 8)) Then
                
                'Grd.TextMatrix(n, 7) = CDbl(Grd.TextMatrix(n, 10))
                
                
                xunit = CDbl(Me.Grd.TextMatrix(n, 8))
                If xunit > Int(xunit) Then
                    xunit = Int(xunit) + 1
                End If
                
                Grd.TextMatrix(n, 8) = Format(xunit, fmtIMPORTE2)
                
                nRecargo = 1 + (CDbl(Me.Grd.TextMatrix(n, 9)) / 100)
                Grd.TextMatrix(n, 10) = (CDbl(Me.Grd.TextMatrix(n, 8)) * nRecargo)
                Grd.TextMatrix(n, 10) = Format(Grd.TextMatrix(n, 10), fmtIMPORTE2)
                
                Grd.TextMatrix(n, 11) = "M"
            End If
        Next n
    End If





End Function

    



























Private Function pongocuadrosss()


Dim n As Integer

If Me.Grd.Rows > 1 Then
    For n = 1 To Grd.Rows - 1
        Grd.Row = n
        Grd.Col = 12
        Grd.CellFontName = "Wingdings"
        Grd.CellFontSize = 14
        Grd.CellAlignment = flexAlignCenterCenter
        Grd.TextMatrix(n, 12) = Chr(168)
    Next n
End If



End Function








    
   



