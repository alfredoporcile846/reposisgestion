VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmVTAXPRODUCTO11 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Consulta de Productos vendidos"
   ClientHeight    =   9300
   ClientLeft      =   1095
   ClientTop       =   3165
   ClientWidth     =   17835
   Icon            =   "frmVTAXPRODUCTO11.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9300
   ScaleWidth      =   17835
   Begin VB.ComboBox Cmbvendedor 
      Height          =   315
      Left            =   9720
      Style           =   2  'Dropdown List
      TabIndex        =   30
      Top             =   120
      Width           =   3495
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   5775
      Left            =   0
      TabIndex        =   25
      Top             =   1200
      Width           =   17295
      _ExtentX        =   30506
      _ExtentY        =   10186
      _Version        =   393216
      Style           =   1
      Tabs            =   2
      TabHeight       =   520
      TabCaption(0)   =   "Detalle"
      TabPicture(0)   =   "frmVTAXPRODUCTO11.frx":0442
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Grd"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Totales por producto"
      TabPicture(1)   =   "frmVTAXPRODUCTO11.frx":045E
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Grd2"
      Tab(1).Control(1)=   "Command1"
      Tab(1).Control(2)=   "Command2"
      Tab(1).ControlCount=   3
      Begin VB.CommandButton Command2 
         Caption         =   "&Excel"
         Height          =   855
         Left            =   -62400
         Picture         =   "frmVTAXPRODUCTO11.frx":047A
         Style           =   1  'Graphical
         TabIndex        =   27
         ToolTipText     =   "Exporta el listado a un archivo de Excel"
         Top             =   1200
         Width           =   855
      End
      Begin VB.CommandButton Command1 
         Caption         =   "&Imprimir"
         Height          =   735
         Left            =   -62400
         Picture         =   "frmVTAXPRODUCTO11.frx":08BC
         Style           =   1  'Graphical
         TabIndex        =   26
         ToolTipText     =   "Imprime el Listado de estado de stock mostrado en pantalla"
         Top             =   480
         Width           =   855
      End
      Begin MSFlexGridLib.MSFlexGrid Grd 
         Height          =   4935
         Left            =   120
         TabIndex        =   28
         Top             =   480
         Width           =   17040
         _ExtentX        =   30057
         _ExtentY        =   8705
         _Version        =   393216
         FixedCols       =   0
         BackColorBkg    =   16777215
         AllowBigSelection=   0   'False
         AllowUserResizing=   1
      End
      Begin MSFlexGridLib.MSFlexGrid Grd2 
         Height          =   5175
         Left            =   -74880
         TabIndex        =   31
         Top             =   360
         Width           =   12360
         _ExtentX        =   21802
         _ExtentY        =   9128
         _Version        =   393216
         FixedCols       =   0
         BackColorBkg    =   16777215
         AllowBigSelection=   0   'False
         AllowUserResizing=   1
      End
   End
   Begin VB.Frame Frame1 
      Height          =   1095
      Left            =   0
      TabIndex        =   9
      Top             =   7440
      Width           =   17175
      Begin VB.CommandButton BtnexpExcel 
         Caption         =   "&Excel"
         Height          =   735
         Left            =   12360
         Picture         =   "frmVTAXPRODUCTO11.frx":0CFE
         Style           =   1  'Graphical
         TabIndex        =   29
         ToolTipText     =   "Exporta el listado a un archivo de Excel"
         Top             =   240
         Width           =   855
      End
      Begin VB.CommandButton btnSalir 
         Caption         =   "Salir"
         Height          =   735
         Left            =   16200
         Picture         =   "frmVTAXPRODUCTO11.frx":1140
         Style           =   1  'Graphical
         TabIndex        =   13
         ToolTipText     =   "Sale de la consulta de Stock"
         Top             =   240
         Width           =   855
      End
      Begin VB.CommandButton btnImprimir 
         Caption         =   "&Imprimir"
         Height          =   735
         Left            =   13320
         Picture         =   "frmVTAXPRODUCTO11.frx":1582
         Style           =   1  'Graphical
         TabIndex        =   12
         ToolTipText     =   "Imprime el Listado de estado de stock mostrado en pantalla"
         Top             =   240
         Width           =   855
      End
      Begin VB.CommandButton cmdConsultar 
         Caption         =   "&Consultar"
         Default         =   -1  'True
         Height          =   735
         Left            =   15240
         Picture         =   "frmVTAXPRODUCTO11.frx":19C4
         Style           =   1  'Graphical
         TabIndex        =   11
         ToolTipText     =   "Realiza la consulta de estado de stock"
         Top             =   240
         Width           =   855
      End
      Begin VB.CommandButton btnLimpiar 
         Caption         =   "&Limpiar"
         Height          =   735
         Left            =   14280
         Picture         =   "frmVTAXPRODUCTO11.frx":2CEA
         Style           =   1  'Graphical
         TabIndex        =   10
         ToolTipText     =   "Limpia los combos para filtrar datos"
         Top             =   240
         Width           =   855
      End
   End
   Begin VB.ComboBox cmbtipos 
      Height          =   315
      Left            =   4440
      Style           =   2  'Dropdown List
      TabIndex        =   8
      Top             =   120
      Width           =   5175
   End
   Begin VB.TextBox txtcoddesde 
      Height          =   285
      Left            =   4440
      TabIndex        =   7
      Text            =   "Text1"
      Top             =   480
      Width           =   2175
   End
   Begin VB.TextBox txtcodhasta 
      Height          =   285
      Left            =   7440
      TabIndex        =   6
      Text            =   "Text2"
      Top             =   480
      Width           =   2175
   End
   Begin VB.TextBox txtdescdesde 
      Height          =   285
      Left            =   4440
      TabIndex        =   5
      Text            =   "Text1"
      Top             =   840
      Width           =   2175
   End
   Begin VB.TextBox txtdeschasta 
      Height          =   285
      Left            =   7440
      TabIndex        =   4
      Text            =   "Text2"
      Top             =   840
      Width           =   2175
   End
   Begin VB.Frame Frame2 
      Caption         =   "Ordenar por.."
      Height          =   615
      Left            =   6480
      TabIndex        =   0
      Top             =   9720
      Width           =   9735
      Begin VB.ComboBox cmbOrden 
         Height          =   315
         Index           =   0
         Left            =   360
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   240
         Width           =   3015
      End
      Begin VB.ComboBox cmbOrden 
         Height          =   315
         Index           =   1
         Left            =   3480
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   240
         Width           =   3015
      End
      Begin VB.ComboBox cmbOrden 
         Height          =   315
         Index           =   2
         Left            =   6600
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   240
         Width           =   3015
      End
   End
   Begin MSComCtl2.DTPicker DTPicker2 
      Height          =   300
      Left            =   840
      TabIndex        =   21
      Top             =   600
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   529
      _Version        =   393216
      Format          =   43057153
      CurrentDate     =   38836
   End
   Begin MSComCtl2.DTPicker DTPicker1 
      Height          =   300
      Left            =   840
      TabIndex        =   22
      Top             =   120
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   529
      _Version        =   393216
      Format          =   43057153
      CurrentDate     =   38836
   End
   Begin MSComDlg.CommonDialog Controles 
      Left            =   5040
      Top             =   7200
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Label Label9 
      AutoSize        =   -1  'True
      Caption         =   "Desde"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   120
      TabIndex        =   24
      Top             =   120
      Width           =   705
   End
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
      Caption         =   "Hasta"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   120
      TabIndex        =   23
      Top             =   600
      Width           =   630
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Tipo de productos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   2400
      TabIndex        =   20
      Top             =   120
      Width           =   1920
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Codigo"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   2400
      TabIndex        =   19
      Top             =   480
      Width           =   765
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Desde"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   3720
      TabIndex        =   18
      Top             =   480
      Width           =   705
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      Caption         =   "Hasta"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   6720
      TabIndex        =   17
      Top             =   480
      Width           =   630
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      Caption         =   "Descripcion"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   2400
      TabIndex        =   16
      Top             =   840
      Width           =   1260
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      Caption         =   "Desde"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   3720
      TabIndex        =   15
      Top             =   840
      Width           =   705
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      Caption         =   "Hasta"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   6720
      TabIndex        =   14
      Top             =   840
      Width           =   630
   End
End
Attribute VB_Name = "frmVTAXPRODUCTO11"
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
Dim NombreArchivo As String

Dim Idvendedor As Long








Private Sub BtnexpExcel_Click()




On Error GoTo cancelar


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

Private Sub BtnImprimir_Click()


Call Imprimir

End Sub

Private Sub btnLimpiar_Click()



'Dim s As Integer

'With Me.Grd
'    For s = 0 To 11
'        .Row = 0
'        .Col = s
'        MsgBox .ColWidth(s)
'    Next s
'End With









Call ConfGrilla
Call levantotipos

Call combosorden

Me.txtcoddesde.Text = ""
Me.txtcodhasta.Text = ""
Me.txtdescdesde.Text = ""
Me.txtdeschasta.Text = ""







End Sub

Private Sub BtnSalir_Click()
Unload Me


End Sub




Private Sub Cmborden_Click(Index As Integer)

sqlord = Me.cmbOrden(0).Text

If Len(Trim$(Me.cmbOrden(1).Text)) > 0 Then
    sqlord = IIf(Len(sqlord) > 0, sqlord & ", " & Me.cmbOrden(1).Text, Me.cmbOrden(1).Text)
End If

If Len(Trim$(Me.cmbOrden(2).Text)) > 0 Then
    sqlord = IIf(Len(sqlord) > 0, sqlord & ", " & Me.cmbOrden(2).Text, Me.cmbOrden(2).Text)
End If






End Sub

Private Sub Cmbvendedor_Click()


If Cmbvendedor.Text <> "Todos" Then
    Idvendedor = Cmbvendedor.ItemData(Cmbvendedor.ListIndex)
Else
    Idvendedor = 0
End If



End Sub

Private Sub cmdConsultar_Click()

Call ConfGrilla
Call ConfGrilla22
Call loadbus
Call loadbus22

End Sub



Private Sub Command1_Click()


Call Imprimir22



End Sub

Private Sub Command2_Click()




On Error GoTo cancelar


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
If Exportar_Excel(NombreArchivo, Grd2) Then
    MsgBox " Datos exportados en " & NombreArchivo, vbInformation
End If



cancelar:
Exit Sub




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
Call ConfGrilla22

Call combosorden
Call levantotipos


Call Loadvendeor(Me.Cmbvendedor)


Me.txtcoddesde.Text = ""
Me.txtcodhasta.Text = ""
Me.txtdescdesde.Text = ""
Me.txtdeschasta.Text = ""

Me.DTPicker1.Value = Date - 40

Me.DTPicker2.Value = Date

Me.SSTab1.Tab = 0



    Call PieDeFormulario(Me)
End Sub






















Private Sub loadbus()
    
    
    Dim rs As New ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    Dim sql1 As String
    Dim sql As String
    Dim i0 As Integer
    
    sql = ""
    
    
    
    
    
    Dim cccantidad As Double
    Dim ccunit As Double
    Dim ccimportest As Double
    
    
    cccantidad = 0
    ccunit = 0
    ccimportest = 0

    
    
    
    
    If Len(Trim$(Me.txtcoddesde.Text)) > 0 And Len(Trim$(Me.txtcodhasta.Text)) > 0 Then
        sql1 = " AND Productos.Codigoart  Between " & "'" & Me.txtcoddesde.Text & "'" & " AND " & "'" & Me.txtcodhasta.Text & "'"
    End If
    
    
    If Len(Trim$(Me.txtdescdesde.Text)) > 0 And Len(Trim$(Me.txtdeschasta.Text)) > 0 Then
        sql1 = IIf(Len(sql1) > 0, sql1 & " AND " & "Productos.Descripcion  Between " & "'" & Me.txtdescdesde.Text & "'" & " AND " & "'" & Me.txtdeschasta.Text & "'", " AND   Productos.Descripcion     Between " & "'" & Me.txtdescdesde.Text & "'" & " AND " & "'" & Me.txtdeschasta.Text & "'")
    End If
    
    
    If Not Me.cmbtipos.Text = "Todos" Then
        sql1 = IIf(Len(sql1) > 0, sql1 & " AND " & "Tipodeproductos.Descripcion=" & "'" & Me.cmbtipos.Text & "'", " AND Tipodeproductos.Descripcion=" & "'" & Me.cmbtipos.Text & "'")
    End If
    
    
    
    If Not Cmbvendedor.Text = "Todos" Then
        sql1 = IIf(Len(sql1) > 0, sql1 & " AND  Ctacte.VendFact= " & Idvendedor, " AND  Ctacte.VendFact= " & Idvendedor)
    End If
    
    
    
    
    
    
    
    
   'sql = " SELECT Ctacte.Fecha, Ctacte.NroCompbte, Artxfact.Tipo, Tipodeproductos.Descripcion, Productos.ID, Productos.Codigoart, Productos.Descripcion, Ctacte.IDcliente, Ctacte.Codigo, Ctacte.Nombre, Ctacte.Letra, Ctacte.Anulado, Artxfact.IVA, Artxfact.PU, Artxfact.Cantidad, ([artxfact].[iva]/100)+1 AS IVA2, [artxfact].[pu]/[iva2] AS UnitSIVA, Artxfact.UnidadVta, Artxfact.Importe, [unitSIVA]*[artxfact].[cantidad] AS ttotasival2, Ctacte.id " & _
         " FROM (Tipodeproductos INNER JOIN Productos ON Tipodeproductos.Codigo = Productos.tipo) INNER JOIN (Ctacte INNER JOIN Artxfact ON Ctacte.id = Artxfact.IDCompbte) ON Productos.ID = Artxfact.Idart " & _
         " Where  (Ctacte.Fecha Between #" & Format(Me.DTPicker1.Value, "mm/dd/yyyy") & "#" & " and # " & Format(Me.DTPicker2.Value, "mm/dd/yyyy") & "#) AND Ctacte.Anulado = False  " & sql1 & " ORDER BY Ctacte.id , Ctacte.Fecha , Ctacte.NroCompbte  "

    
    
    
  'sql = " SELECT Ctacte.Fecha, Ctacte.NroCompbte, Artxfact.Tipo, Tipodeproductos.Descripcion, Productos.ID, Productos.Codigoart, Productos.Descripcion, Ctacte.IDcliente, Ctacte.Codigo, Ctacte.Nombre, Ctacte.Letra, Ctacte.Anulado, Artxfact.IVA, Artxfact.PU, Artxfact.Cantidad, ([artxfact].[iva]/100)+1 AS IVA2, IIf([artxfact].[letra]='B',[artxfact].[pu]/[iva2],[artxfact].[pu]) AS UnitSIVA, Artxfact.UnidadVta, [unitSIVA]*[artxfact].[cantidad] AS ttotasival2, Ctacte.id, Artxfact.Importe " & _
        " FROM (Tipodeproductos INNER JOIN Productos ON Tipodeproductos.Codigo = Productos.tipo) INNER JOIN (Ctacte INNER JOIN Artxfact ON Ctacte.id = Artxfact.IDCompbte) ON Productos.ID = Artxfact.Idart " & _
        " Where  (Ctacte.Fecha Between #" & Format(Me.DTPicker1.Value, "mm/dd/yyyy") & "#" & " and # " & Format(Me.DTPicker2.Value, "mm/dd/yyyy") & "#) AND Ctacte.Anulado = False  " & sql1 & " ORDER BY Ctacte.id , Ctacte.Fecha , Ctacte.NroCompbte  "

    
    
    
    
    
    
    
    'SELECT Ctacte.Fecha, Ctacte.Nrosuc, Ctacte.NroCompbte, IIf([ctacte].[flato]=1,'PRE',IIf([ctacte].[tipo]=1,'FC' & [ctacte].[letra],'NC' & [ctacte].[letra])) AS stipo, Ctacte.flato, Productos.Codigoart, Productos.Descripcion, IIf([artxfact].[tipo]=3,IIf([artxfact].[letra]='B',(([artxfact].[pu]/1.21)*-1),([artxfact].[pu]*-1)),IIf(ctacte.flato=0,IIf([artxfact].[letra]='B',([artxfact].[pu]/1.21),[artxfact].[pu]),([artxfact].[pu]-([artxfact].[pu]*([artxfact].[Bonif]/100))))) AS UnitSIVA, IIf([Artxfact].[tipo]=3,[Artxfact].[cantidad]*-1,[Artxfact].[cantidad]) AS cantt, Ctacte.Anulado, Artxfact.Tipo, Ctacte.Autorizado, Tipodeproductos.Descripcion, Ctacte.Codigo, Ctacte.Nombre, Ctacte.id, Ctacte.VendFact
'FROM (Tipodeproductos INNER JOIN Productos ON Tipodeproductos.Codigo = Productos.Tipo) INNER JOIN (Ctacte INNER JOIN Artxfact ON Ctacte.id = Artxfact.IDCompbte) ON Productos.ID = Artxfact.Idart
'WHERE (((Ctacte.Fecha) Between #5/1/2019# And #5/31/2019#) AND ((Ctacte.flato)=0) AND ((Ctacte.Anulado)=False) AND ((Artxfact.Tipo)=1 Or (Artxfact.Tipo)=3) AND ((Ctacte.Autorizado)=True) AND ((Ctacte.VendFact)=4)) OR (((Ctacte.Fecha) Between #5/1/2019# And #5/31/2019#) AND ((Ctacte.flato)=1) AND ((Ctacte.Anulado)=False) AND ((Artxfact.Tipo)=1 Or (Artxfact.Tipo)=3) AND ((Ctacte.VendFact)=4))
'ORDER BY Ctacte.Fecha, Ctacte.Nrosuc, Ctacte.NroCompbte;

    
    
    
    
    
    
    
    
    
    
    
    
    
    
    sql = " SELECT Ctacte.Fecha, Ctacte.Nrosuc, Ctacte.NroCompbte, IIf([ctacte].[flato]=1,'PRE',IIf([ctacte].[tipo]=1,'FC' & [ctacte].[letra],'NC' & [ctacte].[letra])) AS stipo, Ctacte.flato, Productos.Codigoart, Productos.Descripcion, IIf([artxfact].[tipo]=3,IIf([artxfact].[letra]='B',((     [artxfact].[pu]/1.21)*-1),([artxfact].[pu]*-1)),   iif( ctacte.flato = 0 ,  IIf([artxfact].[letra]='B', ([artxfact].[pu]/1.21),[artxfact].[pu])   , (  [artxfact].[pu] -    (  [artxfact].[pu]  *  (   [artxfact].[Bonif] / 100 ))))) AS UnitSIVA, IIf([Artxfact].[tipo]=3,[Artxfact].[cantidad]*-1,[Artxfact].[cantidad]) AS cantt, Ctacte.Anulado, Artxfact.Tipo, Ctacte.Autorizado, Tipodeproductos.Descripcion, Ctacte.Codigo, Ctacte.Nombre  , Ctacte.id ,  Ctacte.VendFact    " & _
          " FROM (Tipodeproductos INNER JOIN Productos ON Tipodeproductos.Codigo = Productos.Tipo) INNER JOIN (Ctacte INNER JOIN Artxfact ON Ctacte.id = Artxfact.IDCompbte) ON Productos.ID = Artxfact.Idart " & _
          " WHERE (((Ctacte.Fecha) Between   #" & Format(Me.DTPicker1.Value, "mm/dd/yyyy") & "#" & " and # " & Format(Me.DTPicker2.Value, "mm/dd/yyyy") & "#   ) AND ((Ctacte.flato)=0) AND ((Ctacte.Anulado)=False) AND ((Artxfact.Tipo)=1 Or (Artxfact.Tipo)=3) AND ((Ctacte.Autorizado)=True))  " & sql1 & " OR (((Ctacte.Fecha) Between     #" & Format(Me.DTPicker1.Value, "mm/dd/yyyy") & "#" & " and # " & Format(Me.DTPicker2.Value, "mm/dd/yyyy") & "#  ) AND ((Ctacte.flato)=1) AND ((Ctacte.Anulado)=False) AND ((Artxfact.Tipo)=1 Or (Artxfact.Tipo)=3)) " & sql1 & _
          " ORDER BY Ctacte.Fecha, Ctacte.Nrosuc, Ctacte.NroCompbte  "

    
    
    
    
    rs.Open sql, conn, adLockOptimistic
    
    If (rs.BOF And rs.EOF) = False Then
        rs.MoveFirst
        Do While Not rs.EOF
            Me.Grd.AddItem ""
            i0 = i0 + 1
            
            '.TextMatrix(0, 0) = ""
            '.TextMatrix(0, 1) = "##"
            '.TextMatrix(0, 2) = "Fecha"
            '.TextMatrix(0, 3) = "NroCompbte"
            '.TextMatrix(0, 4) = "Tipo"
            '.TextMatrix(0, 5) = "Codigo"
            '.TextMatrix(0, 6) = "Descripción"
            '.TextMatrix(0, 7) = "Cliente"
            '.TextMatrix(0, 8) = "Cant."
            '.TextMatrix(0, 9) = "Unit"
            '.TextMatrix(0, 10) = "Importe"
            '.TextMatrix(0, 11) = ""

            Grd.TextMatrix(Grd.Rows - 1, 1) = i0
            Grd.TextMatrix(Grd.Rows - 1, 2) = rs.Fields("Fecha").Value
            Grd.TextMatrix(Grd.Rows - 1, 3) = rs.Fields!sTipo & " " & rs.Fields!Nrosuc & "-" & rs.Fields("NroCompbte").Value
            Grd.TextMatrix(Grd.Rows - 1, 4) = rs.Fields("Descripcion").Value
            Grd.TextMatrix(Grd.Rows - 1, 5) = rs.Fields("Codigoart").Value
            Grd.TextMatrix(Grd.Rows - 1, 6) = rs.Fields("Descripcion").Value
            Grd.TextMatrix(Grd.Rows - 1, 7) = rs.Fields("Codigo").Value & " - " & rs.Fields("Nombre").Value
            
            Grd.TextMatrix(Grd.Rows - 1, 8) = rs.Fields!cantt
            cccantidad = cccantidad + rs.Fields!cantt
            
            Grd.TextMatrix(Grd.Rows - 1, 9) = Format(rs.Fields!UnitSIVA, fmtIMPORTE2)
            ccunit = ccunit + rs.Fields!UnitSIVA
            
            Grd.TextMatrix(Grd.Rows - 1, 10) = Format(IIf(rs.Fields!cantt >= 0, rs.Fields!cantt * rs.Fields!UnitSIVA, ((rs.Fields!cantt * rs.Fields!UnitSIVA) * -1)), fmtIMPORTE2)
            ccimportest = ccimportest + IIf(rs.Fields!cantt >= 0, rs.Fields!cantt * rs.Fields!UnitSIVA, ((rs.Fields!cantt * rs.Fields!UnitSIVA) * -1))
            
            Grd.TextMatrix(Grd.Rows - 1, 11) = rs.Fields!Id
            
            
            
            rs.MoveNext
        Loop
    
        
        With Me.Grd
            .AddItem "" & vbTab & ""
            Grd.TextMatrix(Grd.Rows - 1, 8) = cccantidad
            Grd.TextMatrix(Grd.Rows - 1, 9) = Format(ccunit, fmtIMPORTE2)
            Grd.TextMatrix(Grd.Rows - 1, 10) = Format(ccimportest, fmtIMPORTE2)
        End With
        
    
    End If
    rs.Close
    
   
            
    
    
                
                
                    

End Sub








Private Function ConfGrilla()
    Dim s As Integer
    With Me.Grd
        
        '.FixedCols = 0
        '.FixedCols = 1
        
        .CellFontSize = 8
        .Clear
        .Cols = 12
        .FixedCols = 2

        .Rows = 1
        
        .ColWidth(0) = 0
        .ColWidth(1) = 465
        .ColWidth(2) = 1080
        .ColWidth(3) = 1680
        .ColWidth(4) = 1300
        .ColWidth(5) = 1100
        .ColWidth(6) = 4000
        .ColWidth(7) = 3600
        .ColWidth(8) = 600
        .ColWidth(9) = 1000
        .ColWidth(10) = 1100
        .ColWidth(11) = 0
        
        .TextMatrix(0, 0) = ""
        .TextMatrix(0, 1) = "##"
        .TextMatrix(0, 2) = "Fecha"
        .TextMatrix(0, 3) = "NroCompbte"
        .TextMatrix(0, 4) = "Tipo"
        .TextMatrix(0, 5) = "Codigo"
        .TextMatrix(0, 6) = "Descripción"
        .TextMatrix(0, 7) = "Cliente"
        .TextMatrix(0, 8) = "Cant."
        .TextMatrix(0, 9) = "Unit"
        .TextMatrix(0, 10) = "Importe"
        .TextMatrix(0, 11) = ""
        
        
        For s = 2 To 11
            .Row = 0
            .Col = s
            .CellFontBold = True
            .CellBackColor = vbCyan
        
        Next s
        
        
        .ColAlignment(1) = 1
        .ColAlignment(2) = 1
        .ColAlignment(3) = 1
        .ColAlignment(4) = 1
        .ColAlignment(5) = 1
        .ColAlignment(6) = 1
        .ColAlignment(7) = 1
        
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













Private Sub Imprimir()

Dim nDesp As Long
Dim sTemp As String
Dim lPrintHeader As Boolean

Printer.PaperSize = vbPRPSA4
Printer.ScaleMode = vbCentimeters


BL$ = "                                                                                            "



lPrintHeader = True
    
    
For nDesp = 1 To Grd.Rows - 1
    If lPrintHeader Then
        PrintHead
        lPrintHeader = False
    End If
    Printer.FontBold = False
    
    
    
    
    Printer.Font.Bold = False
    Printer.Font.Size = 8
    Printer.Font.Name = "Tahoma"
    
    
    
    
            '.TextMatrix(0, 0) = ""
            '.TextMatrix(0, 1) = "##"
            '.TextMatrix(0, 2) = "Fecha"
            '.TextMatrix(0, 3) = "NroCompbte"
            '.TextMatrix(0, 4) = "Tipo"
            '.TextMatrix(0, 5) = "Codigo"
            '.TextMatrix(0, 6) = "Descripción"
            '.TextMatrix(0, 7) = "Cliente"
            '.TextMatrix(0, 8) = "Cant."
            '.TextMatrix(0, 9) = "Unit"
            '.TextMatrix(0, 10) = "Importe"
            '.TextMatrix(0, 11) = ""

    
    
    sTemp = Grd.TextMatrix(nDesp, 2)     ' Left(Grd.TextMatrix(nDesp, 2), 20)
    Printer.CurrentX = 0.2
    Printer.Print sTemp;
        
    sTemp = Left(Grd.TextMatrix(nDesp, 3), 15)
    Printer.CurrentX = 1.9  '- Printer.TextWidth(sTemp)
    Printer.Print sTemp;
        
    sTemp = Left(Grd.TextMatrix(nDesp, 4), 12)
    Printer.CurrentX = 3.4 '- Printer.TextWidth(sTemp)
    Printer.Print sTemp;
    
    
    sTemp = Left(Grd.TextMatrix(nDesp, 5), 12)
    Printer.CurrentX = 5.3 '- Printer.TextWidth(sTemp)
    Printer.Print sTemp;
    
    sTemp = Left(Grd.TextMatrix(nDesp, 6), 18)
    Printer.CurrentX = 7.2 '- Printer.TextWidth(sTemp)
    Printer.Print sTemp;
    
    sTemp = Left(Grd.TextMatrix(nDesp, 7), 27)
    Printer.CurrentX = 10.5 '- Printer.TextWidth(sTemp)
    Printer.Print sTemp;
    
    
    
    'aux = Right("00,000.00", Len(Format(gridDetalle.TextMatrix(nDesp, 6), "#,##0.00")))
    'Printer.CurrentX = 15.5 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
    'Printer.Print Format(gridDetalle.TextMatrix(nDesp, 6), "#,##0.00");

    
    
    aux = Right("00,000", Len(Format(Grd.TextMatrix(nDesp, 8), "#,##0")))
    Printer.CurrentX = 15 + Printer.TextWidth("00,000") - Printer.TextWidth(aux)
    Printer.Print Format(Grd.TextMatrix(nDesp, 8), "#,##0");

    aux = Right("00,000.00", Len(Format(Grd.TextMatrix(nDesp, 9), "##,##0.00")))
    Printer.CurrentX = 16 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
    Printer.Print Format(Grd.TextMatrix(nDesp, 9), "##,##0.00");
    
    aux = Right("00,000.00", Len(Format(Grd.TextMatrix(nDesp, 10), "##,##0.00")))
    Printer.CurrentX = 18 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
    Printer.Print Format(Grd.TextMatrix(nDesp, 10), "##,##0.00")
    
    
    'Printer.Print sTemp
    'sTemp = Grd.TextMatrix(nDesp, 9)
    'Printer.CurrentX = 17.5
    'Printer.Print sTemp
    
    If (Printer.Height - Printer.CurrentY) <= (4) Then
        Printer.Print
        Printer.Print
        lPrintHeader = True
        Printer.NewPage
    End If
    
Next

Printer.Print

Printer.Line (0.2, Printer.CurrentY + 0.2)-(19, Printer.CurrentY + 0.2)


Printer.CurrentY = Printer.CurrentY + 0.2

Printer.Font.Bold = True
Printer.Font.Size = 8
Printer.Font.Name = "Tahoma"

sTemp = "Cantidad Total:"
Printer.CurrentX = 0.2
Printer.Print sTemp;
Printer.CurrentX = 3
'Printer.Print Me.lblcant.Caption


sTemp = "Importe total:"
Printer.CurrentX = 0.2
Printer.Print sTemp;
Printer.CurrentX = 3
'Printer.Print Me.lblimporte.Caption

'sTemp = "Total:"
'Printer.CurrentX = 13
'Printer.Print sTemp;
'Printer.CurrentX = 16
'Printer.Print Me.lblTotal

'Printer.Line (1.5, Printer.CurrentY + 0.2)-(19, Printer.CurrentY + 0.2)
'Printer.CurrentY = Printer.CurrentY + 0.2


Printer.EndDoc
End Sub







Private Sub PrintHead()
Dim sTemp As String

Printer.PaperSize = vbPRPSA4
Printer.ScaleMode = vbCentimeters
Printer.Font.Underline = False

'ENCABEZADO

Printer.Font.Bold = False
Printer.Font.Size = 16
Printer.Font.Name = "Tahoma"

Printer.Font.Size = 12

sTemp = "Consulta de vantas de productos"
Printer.CurrentX = 0.2
Printer.Print sTemp

sTemp = "Fecha  " & Date
Printer.CurrentX = 0.2
Printer.Print sTemp
Printer.Print
    
'.TextMatrix(0, 0) = ""
'.TextMatrix(0, 1) = "##"
'.TextMatrix(0, 2) = "Fecha"
'.TextMatrix(0, 3) = "NroCompbte"
'.TextMatrix(0, 4) = "Tipo"
'.TextMatrix(0, 5) = "Codigo"
'.TextMatrix(0, 6) = "Descripción"
'.TextMatrix(0, 7) = "Cliente"
'.TextMatrix(0, 8) = "Cant."
'.TextMatrix(0, 9) = "Unit"
'.TextMatrix(0, 10) = "Importe"
'.TextMatrix(0, 11) = ""


sTemp = "Fecha"
Printer.CurrentX = 0.2
Printer.Print sTemp;
    
sTemp = "Nro"
Printer.CurrentX = 1.9
Printer.Print sTemp;
    
    
sTemp = "Tipo"
Printer.CurrentX = 3.4
Printer.Print sTemp;
    

sTemp = "Codigo"
Printer.CurrentX = 5.3
Printer.Print sTemp;

sTemp = "Descripcion"
Printer.CurrentX = 7.2
Printer.Print sTemp;


sTemp = "Cliente"
Printer.CurrentX = 10.5
Printer.Print sTemp;


sTemp = "Cant."
Printer.CurrentX = 15.2
Printer.Print sTemp;
    

sTemp = "Unit."
Printer.CurrentX = 16.5
Printer.Print sTemp;



sTemp = "Importe"
Printer.CurrentX = 18
Printer.Print sTemp;


Printer.Print
    

End Sub


Private Sub Form_Unload(Cancel As Integer)

    On Error Resume Next
    conn.Close

End Sub








Private Function levantotipos()

Dim sql As String
Dim a As String
Dim B As String

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset


sql = " SELECT Tipodeproductos.Codigo, Tipodeproductos.Descripcion " & _
      " From Tipodeproductos ORDER BY Tipodeproductos.Descripcion "



rs.Open sql, conn, adLockOptimistic

Me.cmbtipos.Clear
Me.cmbtipos.AddItem "Todos"

If (rs.BOF And rs.EOF) = False Then
    rs.MoveFirst
    Do While Not rs.EOF
        'a = rs.Fields("Codigo").Value
        B = rs.Fields("Descripcion").Value
        cmbtipos.AddItem B '& "-" & a
        rs.MoveNext
    Loop
End If

rs.Close



cmbtipos.ListIndex = 0



End Function




Private Sub Grd_DblClick()

If Me.Grd.Rows > 1 Then
    'frmMovdeStock.lblidproducto.Caption = Me.Grd.TextMatrix(Me.Grd.RowSel, 11)
    'frmMovdeStock.Label2.Caption = Me.Grd.TextMatrix(Me.Grd.RowSel, 3)
    'frmMovdeStock.Label5.Caption = Me.Grd.TextMatrix(Me.Grd.RowSel, 4)
    'frmMovdeStock.DTPicker1.Value = "01/01/2010"
    'frmMovdeStock.Show vbModal
End If

End Sub

Private Sub txtcoddesde_KeyPress(KeyAscii As Integer)

Dim f As String
f = UCase(Chr(KeyAscii))
KeyAscii = Asc(f)


End Sub

Private Sub txtcodhasta_KeyPress(KeyAscii As Integer)

Dim f As String
f = UCase(Chr(KeyAscii))
KeyAscii = Asc(f)


End Sub

Private Sub txtdescdesde_KeyPress(KeyAscii As Integer)
Dim f As String
f = UCase(Chr(KeyAscii))
KeyAscii = Asc(f)


End Sub

Private Sub txtdeschasta_KeyPress(KeyAscii As Integer)

Dim f As String
f = UCase(Chr(KeyAscii))
KeyAscii = Asc(f)


End Sub






Private Sub combosorden()
Dim i As Integer
    For i = 0 To 2
        Me.cmbOrden(i).Clear
        Me.cmbOrden(i).AddItem "Productos.Descripcion"
        Me.cmbOrden(i).AddItem "Productos.Codigoart"
        Me.cmbOrden(i).AddItem "Tipodeproductos.Descripcion"
    Next i
End Sub






Private Function ConfGrilla22()
    Dim s As Integer
    With Me.Grd2
        
        '.FixedCols = 0
        '.FixedCols = 1
        
        .CellFontSize = 8
        .Clear
        .Cols = 12
        .FixedCols = 2

        .Rows = 1
        
        .ColWidth(0) = 0
        .ColWidth(1) = 300
        .ColWidth(2) = 0
        .ColWidth(3) = 0
        .ColWidth(4) = 0
        .ColWidth(5) = 1300
        .ColWidth(6) = 3000
        .ColWidth(7) = 0
        .ColWidth(8) = 800
        .ColWidth(9) = 0
        .ColWidth(10) = 1500
        .ColWidth(11) = 0
        
        .TextMatrix(0, 0) = ""
        .TextMatrix(0, 1) = "##"
        .TextMatrix(0, 2) = ""
        .TextMatrix(0, 3) = "NroCompbte"
        .TextMatrix(0, 4) = "Tipo"
        .TextMatrix(0, 5) = "Codigo"
        .TextMatrix(0, 6) = "Descripción"
        .TextMatrix(0, 7) = "Cliente"
        .TextMatrix(0, 8) = "Cant"
        .TextMatrix(0, 9) = "Unit"
        .TextMatrix(0, 10) = "Importe"
        .TextMatrix(0, 11) = ""
        
        
        For s = 2 To 11
            .Row = 0
            .Col = s
            .CellFontBold = True
            .CellBackColor = vbCyan
        
        Next s
        
        
        .ColAlignment(5) = 1
        .ColAlignment(7) = 1
        
        '.MergeCol(2) = True
        '.MergeCol(3) = True
        '.MergeCol(4) = True
        '.MergeCol(5) = True
        
        '.MergeRow(0) = True

        
        
    End With
    
End Function



Private Sub loadbus22()
    
    
    Dim rs As New ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    Dim sql1 As String
    Dim sql As String
    Dim i0 As Integer
    
    
    
    Dim cccantidad As Double
    Dim ccunit As Double
    Dim ccimportest As Double
    
    
    cccantidad = 0
    ccunit = 0
    ccimportest = 0

    
    
    
    
    
    i0 = 0
    
    sql = ""
    
    If Len(Trim$(Me.txtcoddesde.Text)) > 0 And Len(Trim$(Me.txtcodhasta.Text)) > 0 Then
        sql1 = " AND Productos.Codigoart  Between " & "'" & Me.txtcoddesde.Text & "'" & " AND " & "'" & Me.txtcodhasta.Text & "'"
    End If
    
    
    If Len(Trim$(Me.txtdescdesde.Text)) > 0 And Len(Trim$(Me.txtdeschasta.Text)) > 0 Then
        sql1 = IIf(Len(sql1) > 0, sql1 & " AND " & "Productos.Descripcion  Between " & "'" & Me.txtdescdesde.Text & "'" & " AND " & "'" & Me.txtdeschasta.Text & "'", " AND   Productos.Descripcion     Between " & "'" & Me.txtdescdesde.Text & "'" & " AND " & "'" & Me.txtdeschasta.Text & "'")
    End If
    
    
    If Not Me.cmbtipos.Text = "Todos" Then
        sql1 = IIf(Len(sql1) > 0, sql1 & " AND " & "Tipodeproductos.Descripcion=" & "'" & Me.cmbtipos.Text & "'", " AND Tipodeproductos.Descripcion=" & "'" & Me.cmbtipos.Text & "'")
    End If
    
    
    
    If Not Cmbvendedor.Text = "Todos" Then
        sql1 = IIf(Len(sql1) > 0, sql1 & " AND  Ctacte.VendFact= " & Idvendedor, " AND  Ctacte.VendFact= " & Idvendedor)
    End If

    
    
    
    
   'sql = " SELECT Ctacte.Fecha, Ctacte.NroCompbte, Artxfact.Tipo, Tipodeproductos.Descripcion, Productos.ID, Productos.Codigoart, Productos.Descripcion, Ctacte.IDcliente, Ctacte.Codigo, Ctacte.Nombre, Ctacte.Letra, Ctacte.Anulado, Artxfact.IVA, Artxfact.PU, Artxfact.Cantidad, ([artxfact].[iva]/100)+1 AS IVA2, [artxfact].[pu]/[iva2] AS UnitSIVA, Artxfact.UnidadVta, Artxfact.Importe, [unitSIVA]*[artxfact].[cantidad] AS ttotasival2, Ctacte.id " & _
         " FROM (Tipodeproductos INNER JOIN Productos ON Tipodeproductos.Codigo = Productos.tipo) INNER JOIN (Ctacte INNER JOIN Artxfact ON Ctacte.id = Artxfact.IDCompbte) ON Productos.ID = Artxfact.Idart " & _
         " Where  (Ctacte.Fecha Between #" & Format(Me.DTPicker1.Value, "mm/dd/yyyy") & "#" & " and # " & Format(Me.DTPicker2.Value, "mm/dd/yyyy") & "#) AND Ctacte.Anulado = False  " & sql1 & " ORDER BY Ctacte.id , Ctacte.Fecha , Ctacte.NroCompbte  "

    
    
    
  'sql = " SELECT Ctacte.Fecha, Ctacte.NroCompbte, Artxfact.Tipo, Tipodeproductos.Descripcion, Productos.ID, Productos.Codigoart, Productos.Descripcion, Ctacte.IDcliente, Ctacte.Codigo, Ctacte.Nombre, Ctacte.Letra, Ctacte.Anulado, Artxfact.IVA, Artxfact.PU, Artxfact.Cantidad, ([artxfact].[iva]/100)+1 AS IVA2, IIf([artxfact].[letra]='B',[artxfact].[pu]/[iva2],[artxfact].[pu]) AS UnitSIVA, Artxfact.UnidadVta, [unitSIVA]*[artxfact].[cantidad] AS ttotasival2, Ctacte.id, Artxfact.Importe " & _
        " FROM (Tipodeproductos INNER JOIN Productos ON Tipodeproductos.Codigo = Productos.tipo) INNER JOIN (Ctacte INNER JOIN Artxfact ON Ctacte.id = Artxfact.IDCompbte) ON Productos.ID = Artxfact.Idart " & _
        " Where  (Ctacte.Fecha Between #" & Format(Me.DTPicker1.Value, "mm/dd/yyyy") & "#" & " and # " & Format(Me.DTPicker2.Value, "mm/dd/yyyy") & "#) AND Ctacte.Anulado = False  " & sql1 & " ORDER BY Ctacte.id , Ctacte.Fecha , Ctacte.NroCompbte  "

    
    
    
    
    
    
    
    
    
    
   'sql = " SELECT Productos.Codigoart, Productos.Descripcion, Artxfact.IVA, Sum(Artxfact.PU) AS SumaDePU, Sum(Artxfact.Cantidad) AS SumaDeCantidad, Sum(IIf([artxfact].[letra]='B',(([artxfact].[pu]/1.21)*[artxfact].[cantidad]),([artxfact].[pu]*[artxfact].[cantidad]))) AS UnitSIVA " & _
         " FROM (Tipodeproductos INNER JOIN Productos ON Tipodeproductos.Codigo = Productos.tipo) INNER JOIN (Ctacte INNER JOIN Artxfact ON Ctacte.id = Artxfact.IDCompbte) ON Productos.ID = Artxfact.Idart " & _
         " Where  (Ctacte.Fecha Between #" & Format(Me.DTPicker1.Value, "mm/dd/yyyy") & "#" & " and # " & Format(Me.DTPicker2.Value, "mm/dd/yyyy") & "#) AND Ctacte.Anulado = False  AND  Artxfact.Tipo = 1  " & sql1 & _
         " GROUP BY Productos.Codigoart, Productos.Descripcion, Artxfact.IVA " & _
         " ORDER BY Productos.Codigoart "
    
    
    
    
         '" WHERE (((Ctacte.Fecha) Between #1/1/2013# And #1/31/2013#) AND ((Artxfact.Tipo)=1) AND ((Tipodeproductos.Descripcion)="Ceras") AND ((Ctacte.Anulado)=False))
    
    
    
    
    
    
    
    
    
    
    
    
    
  sql = "  SELECT Tipodeproductos.Descripcion, Productos.Codigoart, Productos.Descripcion, Sum(IIf([Artxfact].[tipo]=3,[Artxfact].[cantidad]*-1,[Artxfact].[cantidad])) AS cantt, Sum(IIf([ctacte].[flato]=1,IIf([ctacte].[tipo]=1,(([artxfact].[pu]-([artxfact].[pu]*([artxfact].[bonif]/100)))*[artxfact].[cantidad]),((([artxfact].[pu]-([artxfact].[pu]*([artxfact].[bonif]/100)))*[artxfact].[cantidad])*-1)),IIf([ctacte].[tipo]=1,IIf([ctacte].[letra]='B',((([artxfact].[pu]-([artxfact].[pu]*([artxfact].[bonif]/100)))/1.21)*[artxfact].[cantidad]),[artxfact].[pu]*[artxfact].[cantidad]),IIf([ctacte].[letra]='B',((([artxfact].[pu]-([artxfact].[pu]*([artxfact].[bonif]/100))/1.21)*[artxfact].[cantidad])*-1),(([artxfact].[pu]-([artxfact].[pu]*([artxfact].[bonif]/100)))*[artxfact].[cantidad])*-1)))) AS ImporteTT " & _
        "  FROM (Tipodeproductos INNER JOIN Productos ON Tipodeproductos.Codigo = Productos.Tipo) INNER JOIN (Ctacte INNER JOIN Artxfact ON Ctacte.id = Artxfact.IDCompbte) ON Productos.ID = Artxfact.Idart " & _
        "  WHERE (((Ctacte.Anulado)=False) AND ((Artxfact.Tipo)=1 Or (Artxfact.Tipo)=3) AND ((Ctacte.Fecha) Between    #" & Format(Me.DTPicker1.Value, "mm/dd/yyyy") & "#" & " and # " & Format(Me.DTPicker2.Value, "mm/dd/yyyy") & "# ) AND ((Ctacte.Autorizado)=True) AND ((Ctacte.flato)=0))  " & sql1 & "    OR (((Ctacte.Anulado)=False) AND ((Artxfact.Tipo)=1 Or (Artxfact.Tipo)=3) AND ((Ctacte.Fecha) Between    #" & Format(Me.DTPicker1.Value, "mm/dd/yyyy") & "#" & " and # " & Format(Me.DTPicker2.Value, "mm/dd/yyyy") & "# ) AND ((Ctacte.flato)=1))   " & sql1 & _
        "  GROUP BY Tipodeproductos.Descripcion, Productos.Codigoart, Productos.Descripcion " & _
        "  ORDER BY Tipodeproductos.Descripcion, Productos.Codigoart "

    
    
    'MsgBox sql
    
    
    
    rs.Open sql, conn, adLockOptimistic
    
    If (rs.BOF And rs.EOF) = False Then
        rs.MoveFirst
        Do While Not rs.EOF
            Me.Grd2.AddItem ""
            i0 = i0 + 1
            
        '.ColWidth(0) = 0
        '.ColWidth(1) = 300
        '.ColWidth(2) = 0
        '.ColWidth(3) = 0
        '.ColWidth(4) = 0
        '.ColWidth(5) = 1300
        '.ColWidth(6) = 3000
        '.ColWidth(7) = 0
        '.ColWidth(8) = 800
        '.ColWidth(9) = 0
        '.ColWidth(10) = 1500
        '.ColWidth(11) = 0
        
        '.TextMatrix(0, 0) = ""
        '.TextMatrix(0, 1) = "##"
        '.TextMatrix(0, 2) = ""
        '.TextMatrix(0, 3) = "NroCompbte"
        '.TextMatrix(0, 4) = "Tipo"
        '.TextMatrix(0, 5) = "Codigo"
        '.TextMatrix(0, 6) = "Descripción"
        '.TextMatrix(0, 7) = "Cliente"
        '.TextMatrix(0, 8) = "Cant"
        '.TextMatrix(0, 9) = "Unit"
        '.TextMatrix(0, 10) = "Importe"
        '.TextMatrix(0, 11) = ""

            
            Grd2.TextMatrix(Grd2.Rows - 1, 1) = i0
            Grd2.TextMatrix(Grd2.Rows - 1, 5) = rs.Fields("Codigoart").Value
            Grd2.TextMatrix(Grd2.Rows - 1, 6) = rs.Fields("Descripcion").Value
            Grd2.TextMatrix(Grd2.Rows - 1, 8) = rs.Fields("cantt").Value
            Grd2.TextMatrix(Grd2.Rows - 1, 10) = Format(rs.Fields("ImporteTT").Value, fmtIMPORTE2)
            
            
            cccantidad = cccantidad + rs.Fields!cantt
            
            ccimportest = ccimportest + rs.Fields!ImporteTT

            
            
            
            
           
            
            rs.MoveNext
        Loop
    
        
        
        With Me.Grd2
            .AddItem "" & vbTab & ""
            .TextMatrix(.Rows - 1, 8) = cccantidad
            .TextMatrix(.Rows - 1, 10) = Format(ccimportest, fmtIMPORTE2)
        End With

        
        
        
    
    End If
    rs.Close
    
    
    
                
                
                    

End Sub






Private Sub Imprimir22()

Dim nDesp As Long
Dim sTemp As String
Dim lPrintHeader As Boolean

Printer.PaperSize = vbPRPSA4
Printer.ScaleMode = vbCentimeters


BL$ = "                                                                                            "



lPrintHeader = True
    
    
For nDesp = 1 To Grd2.Rows - 1
    
    If lPrintHeader Then
        
        Call PrintHead22
        
        lPrintHeader = False
    End If
    
    Printer.FontBold = False
    Printer.Font.Bold = False
    Printer.Font.Size = 8
    Printer.Font.Name = "Tahoma"
    
    
    
    
            '.TextMatrix(0, 0) = ""
            '.TextMatrix(0, 1) = "##"
            '.TextMatrix(0, 2) = "Fecha"
            '.TextMatrix(0, 3) = "NroCompbte"
            '.TextMatrix(0, 4) = "Tipo"
            '.TextMatrix(0, 5) = "Codigo"
            '.TextMatrix(0, 6) = "Descripción"
            '.TextMatrix(0, 7) = "Cliente"
            '.TextMatrix(0, 8) = "Cant."
            '.TextMatrix(0, 9) = "Unit"
            '.TextMatrix(0, 10) = "Importe"
            '.TextMatrix(0, 11) = ""

    
    
    
    
    
    sTemp = Left(Grd2.TextMatrix(nDesp, 5), 20)
    Printer.CurrentX = 0.2 '- Printer.TextWidth(sTemp)
    Printer.Print sTemp;
    
    sTemp = Left(Grd2.TextMatrix(nDesp, 6), 30)
    Printer.CurrentX = 2.5 '- Printer.TextWidth(sTemp)
    Printer.Print sTemp;
    
    
    
    'aux = Right("00,000.00", Len(Format(gridDetalle.TextMatrix(nDesp, 6), "#,##0.00")))
    'Printer.CurrentX = 15.5 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
    'Printer.Print Format(gridDetalle.TextMatrix(nDesp, 6), "#,##0.00");

    
    
    aux = Right("00,000", Len(Format(Grd2.TextMatrix(nDesp, 8), "#,##0")))
    Printer.CurrentX = 8 + Printer.TextWidth("00,000") - Printer.TextWidth(aux)
    Printer.Print Format(Grd2.TextMatrix(nDesp, 8), "#,##0");

    'aux = Right("00,000.00", Len(Format(Grd.TextMatrix(nDesp, 9), "##,##0.00")))
    'Printer.CurrentX = 16 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
    'Printer.Print Format(Grd.TextMatrix(nDesp, 9), "##,##0.00");
    
    
    
    aux = Right("00,000.00", Len(Format(Grd2.TextMatrix(nDesp, 10), "##,##0.00")))
    Printer.CurrentX = 10 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
    Printer.Print Format(Grd2.TextMatrix(nDesp, 10), "##,##0.00")
    
    
    'Printer.Print sTemp
    'sTemp = Grd.TextMatrix(nDesp, 9)
    'Printer.CurrentX = 17.5
    'Printer.Print sTemp
    
    If (Printer.Height - Printer.CurrentY) <= (4) Then
        Printer.Print
        Printer.Print
        lPrintHeader = True
        Printer.NewPage
    End If
    
Next

Printer.Print

Printer.Line (0.2, Printer.CurrentY + 0.2)-(19, Printer.CurrentY + 0.2)


Printer.CurrentY = Printer.CurrentY + 0.2

Printer.Font.Bold = True
Printer.Font.Size = 8
Printer.Font.Name = "Tahoma"

sTemp = "Cantidad Total:"
Printer.CurrentX = 0.2
Printer.Print sTemp;
Printer.CurrentX = 3
'Printer.Print Me.lblcant.Caption


sTemp = "Importe total:"
Printer.CurrentX = 0.2
Printer.Print sTemp;
Printer.CurrentX = 3
'Printer.Print Me.lblimporte.Caption




Printer.EndDoc
End Sub




Private Sub PrintHead22()

Dim sTemp As String

Printer.PaperSize = vbPRPSA4
Printer.ScaleMode = vbCentimeters
Printer.Font.Underline = False

'ENCABEZADO

Printer.Font.Bold = False
Printer.Font.Size = 16
Printer.Font.Name = "Tahoma"

Printer.Font.Size = 12

sTemp = "Consulta de totales"
Printer.CurrentX = 0.2
Printer.Print sTemp

sTemp = "Fecha  " & Date
Printer.CurrentX = 0.2
Printer.Print sTemp
Printer.Print
    
'.TextMatrix(0, 0) = ""
'.TextMatrix(0, 1) = "##"
'.TextMatrix(0, 2) = "Fecha"
'.TextMatrix(0, 3) = "NroCompbte"
'.TextMatrix(0, 4) = "Tipo"
'.TextMatrix(0, 5) = "Codigo"
'.TextMatrix(0, 6) = "Descripción"
'.TextMatrix(0, 7) = "Cliente"
'.TextMatrix(0, 8) = "Cant."
'.TextMatrix(0, 9) = "Unit"
'.TextMatrix(0, 10) = "Importe"
'.TextMatrix(0, 11) = ""




sTemp = "Codigo"
Printer.CurrentX = 0.2
Printer.Print sTemp;


sTemp = "Descripcion"
Printer.CurrentX = 2.5
Printer.Print sTemp;




sTemp = "Cant."
Printer.CurrentX = 8
Printer.Print sTemp;
    

'sTemp = "Unit."
'Printer.CurrentX = 16.5
'Printer.Print sTemp;



sTemp = "Subtotal"
Printer.CurrentX = 10
Printer.Print sTemp


Printer.Print
    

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
















Private Sub Loadvendeor(Cmb As ComboBox)

Dim sql As String

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset
    



sql = " SELECT Vendedor.Id, Vendedor.Nombre " & _
      " From Vendedor " & _
      " ORDER BY Vendedor.Nombre "




rs.Open sql, conn, adLockOptimistic

With rs
    Cmb.Clear
    Cmb.AddItem "Todos"
    If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
            Cmb.AddItem !Nombre & " - " & !Id
            Cmb.ItemData(Cmb.ListCount - 1) = !Id
            .MoveNext
        Wend
    End If
End With
rs.Close

Cmb.ListIndex = 0




End Sub







