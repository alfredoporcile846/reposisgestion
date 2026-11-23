VERSION 5.00
Object = "{C4847593-972C-11D0-9567-00A0C9273C2A}#8.0#0"; "crviewer.dll"
Begin VB.Form frmListadoProveedoresinsumos 
   Caption         =   "Listado de Proveedores Insumos"
   ClientHeight    =   10305
   ClientLeft      =   1545
   ClientTop       =   855
   ClientWidth     =   13935
   LinkTopic       =   "Form1"
   ScaleHeight     =   10305
   ScaleWidth      =   13935
   Begin VB.Data DataRubroppal 
      Caption         =   "DataRubroPPal"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   300
      Left            =   7440
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   1560
      Visible         =   0   'False
      Width           =   3495
   End
   Begin VB.ComboBox cmbprincipal 
      Height          =   315
      Left            =   2040
      TabIndex        =   6
      Top             =   1560
      Width           =   2535
   End
   Begin VB.Data DataCli 
      Caption         =   "ORDENCLI"
      Connect         =   "Access"
      DatabaseName    =   "H:\SISFACT\GEST_VTA.MDB"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   7440
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "ORDEN"
      Top             =   1200
      Visible         =   0   'False
      Width           =   3495
   End
   Begin VB.ComboBox ComboCli 
      Height          =   315
      Left            =   360
      TabIndex        =   4
      Top             =   480
      Width           =   3735
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Busqueda Proveedores"
      Height          =   975
      Left            =   120
      TabIndex        =   3
      Top             =   120
      Width           =   5775
   End
   Begin VB.CommandButton btnCancelar 
      Caption         =   "Cerrar"
      Height          =   795
      Left            =   10560
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   0
      Width           =   1050
   End
   Begin VB.CommandButton btnOk 
      Caption         =   "Buscar"
      Height          =   795
      Left            =   9480
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   0
      Width           =   1035
   End
   Begin CRVIEWERLibCtl.CRViewer CRViewer1 
      Height          =   7095
      Left            =   0
      TabIndex        =   0
      Top             =   2520
      Width           =   13815
      DisplayGroupTree=   -1  'True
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
      EnableAnimationControl=   -1  'True
      EnableSelectExpertButton=   0   'False
      EnableToolbar   =   -1  'True
      DisplayBorder   =   -1  'True
      DisplayTabs     =   -1  'True
      DisplayBackgroundEdge=   -1  'True
      SelectionFormula=   ""
      EnablePopupMenu =   -1  'True
      EnableExportButton=   0   'False
      EnableSearchExpertButton=   0   'False
      EnableHelpButton=   0   'False
   End
   Begin VB.Label lblcodpostal 
      Caption         =   "Insumo Principal:"
      Height          =   375
      Left            =   600
      TabIndex        =   5
      Top             =   1560
      Width           =   1335
   End
End
Attribute VB_Name = "frmListadoProveedoresinsumos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim crApp As New CRAXDRT.Application
Dim crReport As New CRAXDRT.Report
Dim sql As String
Dim RsEmpresas As Recordset
Dim db As Database

Private Sub btnCancelar_Click()
 Unload Me
End Sub

Private Sub btnOk_Click()

   consultarpt
 
    
End Sub

Private Sub consultarpt()
Dim Empresa As String
Dim PERIODO As String
Dim ano As String


connectrpt = "c:\c\rh\nuevo proyecto\"





Set crReport = crApp.OpenReport(connectrpt & "INFORMEclientes.rpt")

sql = ""
If Me.ComboCli.Text <> "" Then
      sql = " {Clientes.Codigo}=" & Val(Me.ComboCli.Text)
End If
If Me.txtCodPostal <> "" Then
     sql = ""
     sql = " {Clientes.CodigoPos}=" & "'" & Me.txtCodPostal & "'"
End If



crReport.RecordSelectionFormula = sql
CRViewer1.ReportSource = crReport
CRViewer1.ViewReport


End Sub
Sub LoadComboAnio()
Dim Anio As Integer

For Anio = 2005 To 2050
 cmbAnio.AddItem Anio
Next
 
End Sub
Private Sub LoadComboEmpresas()
    With cmbEmpresa
        .Clear
        If RsEmpresas.RecordCount > 0 Then
            RsEmpresas.MoveFirst
            While Not RsEmpresas.EOF
                .AddItem RsEmpresas!Nombre & " - " & RsEmpresas!Id
                RsEmpresas.MoveNext
            Wend
            '.ListIndex = 0
        End If
    End With

End Sub
Private Sub LoadClientes()
Dim Cod, Nom As String
    '******************************
    'Llenado del combo de clientes.
    '******************************

    ComboCli.Clear
    If DataCli.Recordset.RecordCount >= 1 Then
        DataCli.Recordset.MoveFirst
        While Not DataCli.Recordset.EOF
            If Not IsNull(DataCli.Recordset("Codcli")) Then
                Cod = DataCli.Recordset("Codcli")
            Else
                Cod = ""
            End If
            If Not IsNull(DataCli.Recordset("RazonSoc")) Then
                Nom = DataCli.Recordset("RazonSoc")
            Else
                Nom = ""
            End If
            ComboCli.AddItem Format(Val(Cod), "0000") & " - " & Nom
            DataCli.Recordset.MoveNext
        Wend
   End If
End Sub
Private Sub Buscar()
consultarpt
End Sub
Private Sub LoadRubroPPal()
Dim Cod, Nom As String
    '******************************
    'Llenado del combo de clientes.
    '******************************

    cmbprincipal.Clear
    If DataRubroppal.Recordset.RecordCount >= 1 Then
        DataRubroppal.Recordset.MoveFirst
        While Not DataRubroppal.Recordset.EOF
            If Not IsNull(DataRubroppal.Recordset("Codcli")) Then
                Cod = DataRubroppal.Recordset("Codcli")
            Else
                Cod = ""
            End If
            If Not IsNull(DataRubroppal.Recordset("Descripcion")) Then
                Nom = DataRubroppal.Recordset("Descripcion")
            Else
                Nom = ""
            End If
            cmbprincipal.AddItem Format(Val(Cod), "0000") & " - " & Nom
            DataRubroppal.Recordset.MoveNext
        Wend
   End If
End Sub
Private Sub Form_Activate()
Call LoadRubroPPal
Call LoadClientes
End Sub

Private Sub Form_Load()
DataCli.DatabaseName = GetPathMDB()
DataRubroppal.DatabaseName = GetPathMDB()
Set db = OpenDatabase(GetPathMDB())




    Call PieDeFormulario(Me)
End Sub
