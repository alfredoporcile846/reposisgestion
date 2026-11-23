VERSION 5.00
Object = "{C4847593-972C-11D0-9567-00A0C9273C2A}#8.0#0"; "crviewer.dll"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmRPTABASTO 
   Caption         =   "Form1"
   ClientHeight    =   10275
   ClientLeft      =   1125
   ClientTop       =   1830
   ClientWidth     =   18690
   LinkTopic       =   "Form1"
   ScaleHeight     =   10275
   ScaleWidth      =   18690
   Begin VB.CommandButton Command3 
      Caption         =   "Destildar todos"
      Height          =   615
      Left            =   1200
      TabIndex        =   9
      Top             =   7320
      Width           =   855
   End
   Begin VB.TextBox Txtprecio 
      Height          =   405
      Left            =   3000
      TabIndex        =   7
      Top             =   1920
      Width           =   1215
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Visualizar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   2880
      TabIndex        =   6
      Top             =   7320
      Width           =   1695
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Tildar  todos"
      Height          =   615
      Left            =   120
      TabIndex        =   4
      Top             =   7320
      Width           =   975
   End
   Begin VB.TextBox Txtperiodo 
      Height          =   375
      Left            =   3000
      MaxLength       =   5
      TabIndex        =   1
      Top             =   1200
      Width           =   855
   End
   Begin CRVIEWERLibCtl.CRViewer CRViewer1 
      Height          =   6495
      Left            =   5640
      TabIndex        =   0
      Top             =   1200
      Width           =   12855
      DisplayGroupTree=   0   'False
      DisplayToolbar  =   -1  'True
      EnableGroupTree =   0   'False
      EnableNavigationControls=   -1  'True
      EnableStopButton=   -1  'True
      EnablePrintButton=   -1  'True
      EnableZoomControl=   -1  'True
      EnableCloseButton=   -1  'True
      EnableProgressControl=   -1  'True
      EnableSearchControl=   -1  'True
      EnableRefreshButton=   -1  'True
      EnableDrillDown =   -1  'True
      EnableAnimationControl=   0   'False
      EnableSelectExpertButton=   0   'False
      EnableToolbar   =   -1  'True
      DisplayBorder   =   -1  'True
      DisplayTabs     =   0   'False
      DisplayBackgroundEdge=   -1  'True
      SelectionFormula=   ""
      EnablePopupMenu =   0   'False
      EnableExportButton=   -1  'True
      EnableSearchExpertButton=   0   'False
      EnableHelpButton=   0   'False
   End
   Begin MSComctlLib.ListView ListView1 
      Height          =   4215
      Left            =   120
      TabIndex        =   3
      Top             =   2640
      Width           =   5295
      _ExtentX        =   9340
      _ExtentY        =   7435
      View            =   3
      LabelEdit       =   1
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      Checkboxes      =   -1  'True
      FullRowSelect   =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      Appearance      =   1
      MousePointer    =   4
      NumItems        =   0
   End
   Begin VB.Label Label3 
      Caption         =   "Precio a aplicar:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   720
      TabIndex        =   8
      Top             =   1920
      Width           =   2055
   End
   Begin VB.Label Label2 
      Caption         =   "Informe de ABASTO"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   480
      TabIndex        =   5
      Top             =   240
      Width           =   5175
   End
   Begin VB.Label Label1 
      Caption         =   "PERIODO (MM/AA):"
      Height          =   255
      Left            =   720
      TabIndex        =   2
      Top             =   1200
      Width           =   1575
   End
End
Attribute VB_Name = "frmRPTABASTO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim dia1 As String
Dim mes1 As String
Dim ano1 As String


Dim dia2 As String
Dim mes2 As String
Dim ano2 As String
Dim indice As Integer
Dim B As Integer

Dim QUIENESSON(20) As Integer

Dim crApp As New CRAXDRT.Application
Dim crReport As New CRAXDRT.Report

Dim conn As ADODB.Connection
Dim RSabasto As New ADODB.Recordset
Dim sql As String
           
  
Private Sub Cargodatos()

 Dim Row, tc_num As Integer
 Dim li As ListItem
 Dim a, B As String

Set conn = New ADODB.Connection

conn.ConnectionString = Connect
conn.Open


RSabasto.Open " SELECT * From Clientes  where clientes.ABASTO=TRUE ORDER BY Clientes.RazonSoc ", conn, adOpenDynamic, adLockOptimistic




'SELECT Clientes.*, Clientes.ABASTO, Clientes.RazonSoc
'From clientes
'Where (((clientes.ABASTO) = True))
'ORDER BY Clientes.RazonSoc;


      
If (RSabasto.BOF And RSabasto.EOF) = False Then
    
   
     
   
 RSabasto.MoveFirst
 indice = 1
 ListView1.ListItems.Clear
        

   
     
     'populate the list view
    With Me.ListView1
         
        .CheckBoxes = True
         
        .ColumnHeaders.Add , , "Elijo"
        .ColumnHeaders(1).Width = 500
        .ColumnHeaders.Add , , "Codigo"
        .ColumnHeaders(2).Width = 1500
        .ColumnHeaders.Add , , "Cliente"
        .ColumnHeaders(3).Width = 3500
         
        .HideColumnHeaders = False
        .View = 3
        .Gridlines = True
        .MultiSelect = True
     End With
         
    Do While Not RSabasto.EOF
            Set li = ListView1.ListItems.Add(, , "")
            li.SubItems(1) = RSabasto.Fields("Codcli")
            li.SubItems(2) = RSabasto.Fields("RazonSoc")
    
    RSabasto.MoveNext
    Loop
   
      
End If


     
End Sub




Private Sub Command1_Click()
Dim I As Integer

 For I = 1 To Me.ListView1.ListItems.Count
 
  Me.ListView1.ListItems.Item(I).Checked = True
 Next I
End Sub

Private Sub Command2_Click()
 consultarpt
End Sub

Private Sub Command3_Click()
Dim I As Integer

 For I = 1 To Me.ListView1.ListItems.Count
 
  Me.ListView1.ListItems.Item(I).Checked = False
 Next I

End Sub

Private Sub Form_Activate()
 Me.Txtperiodo.SetFocus
End Sub

Private Sub Form_Load()

Call CenterWin(Me)


 Cargodatos

    Call PieDeFormulario(Me)
End Sub

Private Sub consultarpt()
Dim hay, ix, son, jon As Integer
Dim sql, sqltext As String

 Set crReport = crApp.OpenReport(Connectrpt & "Reportes\rptABASTO.rpt")
 


' verifico si hay alguno checkeado
hay = 0
For ix = 1 To Me.ListView1.ListItems.Count
  If ListView1.ListItems(ix).Checked Then
   hay = hay + 1
  End If
Next ix
If hay = 0 Then
  MsgBox "No hay ningún item marcado...", vbCritical, "Atencion"
 Exit Sub
End If
' ------------------------------------------------

' verifico si pusieron precio
 If Me.Txtprecio.Text = "" Then
 MsgBox "Falta determinar precio a aplicar...", vbCritical, "Atencion"
 Exit Sub
 End If

' Pongo en un array los items marcados para mandar al reporte
B = 1
For jon = 1 To ListView1.ListItems.Count
   If ListView1.ListItems(jon).Checked Then
  'Proceso el elemento marcado
   QUIENESSON(B) = Me.ListView1.ListItems(jon).SubItems(1)
   B = B + 1
  End If
Next jon
' ------------------------------------------------


sql = ""
sqltext = ""

sql = "("
For son = 1 To (B - 1)

    sqltext = " {ABASTO.Codigo}= " & QUIENESSON(son) & IIf(son < (B - 1), "  Or ", "")
    sql = sql + sqltext
Next
   
   sql = sql & ")  AND {ABASTO.PERIODO}= " & "'" & Me.Txtperiodo.Text & "'"
   
 crReport.RecordSelectionFormula = sql
 
 crReport.ParameterFields(1).AddCurrentValue (Val(Me.Txtprecio.Text))
  
  

CRViewer1.ReportSource = crReport
CRViewer1.ViewReport

End Sub

Private Sub Form_Unload(Cancel As Integer)

    On Error Resume Next
    conn.Close


End Sub

Private Sub Txtperiodo_LostFocus()

 If InStr(Me.Txtperiodo, "/") <> 3 Then
  MsgBox "Formato erroneo"
  Txtperiodo.Text = ""
 Me.Txtperiodo.SetFocus
End If
  
End Sub
