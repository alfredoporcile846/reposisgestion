VERSION 5.00
Object = "{C4847593-972C-11D0-9567-00A0C9273C2A}#8.0#0"; "crviewer.dll"
Begin VB.Form frmrptHISTORIALDERECIBOS 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Listado de Historial"
   ClientHeight    =   8535
   ClientLeft      =   1620
   ClientTop       =   2265
   ClientWidth     =   10890
   Icon            =   "frmrptHISTORIALDERECIBOS.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8535
   ScaleWidth      =   10890
   WindowState     =   2  'Maximized
   Begin VB.CommandButton btnBuscar 
      Caption         =   "&Buscar"
      Height          =   615
      Left            =   8160
      TabIndex        =   4
      Top             =   240
      Width           =   855
   End
   Begin VB.CommandButton btnaddcliente 
      Caption         =   "...."
      Height          =   315
      Left            =   7320
      TabIndex        =   3
      Top             =   480
      Width           =   375
   End
   Begin VB.CommandButton btnquitarnombre 
      Height          =   315
      Left            =   7680
      Picture         =   "frmrptHISTORIALDERECIBOS.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   480
      Width           =   375
   End
   Begin VB.TextBox txtcodprov 
      Height          =   315
      Left            =   120
      Locked          =   -1  'True
      TabIndex        =   1
      Top             =   480
      Width           =   975
   End
   Begin VB.TextBox txtBusNombre 
      Height          =   315
      Left            =   1080
      Locked          =   -1  'True
      TabIndex        =   0
      Top             =   480
      Width           =   6255
   End
   Begin CRVIEWERLibCtl.CRViewer CRViewer1 
      Height          =   6495
      Left            =   120
      TabIndex        =   6
      Top             =   960
      Width           =   8175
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
   Begin VB.Label Label21 
      BackStyle       =   0  'Transparent
      Caption         =   "Nombre:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   120
      TabIndex        =   5
      Top             =   240
      Width           =   1335
   End
End
Attribute VB_Name = "frmrptHISTORIALDERECIBOS"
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


Dim crApp As New CRAXDRT.Application
Dim crReport As New CRAXDRT.Report
Dim sql As String


Dim conn As New ADODB.Connection








Private Sub btnaddcliente_Click()

OPIMPRIMIR = "RPTHISTRECICLIENTES"
frmBUSCLIENTES.Show vbModal
OPIMPRIMIR = ""


End Sub

Private Sub btnBuscar_Click()

Call consultarpt

End Sub

Private Sub btnquitarnombre_Click()

txtcodprov.Text = ""
txtBusNombre.Text = ""
Call consultarpt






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




Call consultarpt


    Call PieDeFormulario(Me)
End Sub

Private Sub Form_Resize()
Call RPTsize(CRViewer1, Me)
End Sub






Private Sub RPTsize(reporte As Object, formulario As Form)
reporte.Top = 1200
reporte.Left = 0
reporte.Height = formulario.ScaleHeight - 2500
reporte.Width = formulario.ScaleWidth
End Sub











Private Sub consultarpt()


'dia1 = Day(Me.TextFechaDesde.Text)
'mes1 = Format(Month(Me.TextFechaDesde.Text), "00")
'ano1 = Year(Me.TextFechaDesde.Text)

'dia2 = Day(Me.TextFechaHasta.Text)
'mes2 = Format(Month(Me.TextFechaHasta.Text), "00")
'ano2 = Year(Me.TextFechaHasta.Text)


'CR1.SelectionFormula = "{Ofertas.OferFechaPropuesta} in Date(" & Agno1 & "," & mes1 & "," _
'& Dia1 & ") to Date(" & Agno2 & "," & Mes2 & "," & Dia2 & ")"



If Len(Trim$(Me.txtcodprov.Text)) > 0 Then
    'Set crReport = crApp.OpenReport(App.Path & "\rptrecibosHistorial.rpt")
    Set crReport = crApp.OpenReport(IIf(Principal.lblflato.BorderStyle = 0, Connectrpt, ConnectPRUEBArpt) & "rptrecibosHistorial.rpt")
    sql = " {Ctacte.Tipo}=7 AND {Ctacte.Codigo} = " & CLng(Me.txtcodprov.Text)
    crReport.RecordSelectionFormula = sql
Else
    'Set crReport = crApp.OpenReport(App.Path & "\rptrecibosHistorial.rpt")
    
    
    
    Set crReport = crApp.OpenReport(IIf(Principal.lblflato.BorderStyle = 0, Connectrpt, ConnectPRUEBArpt) & "rptrecibosHistorial.rpt")

    
    
    
    
    'sql = " {Chequexreci.Utilizado}= 'S' and {Chequexreci.Fecha} in date (" & ano1 & "," & mes1 & "," & dia1 & ") to date (" & ano2 & "," & mes2 & "," & dia2 & ")         "
    'crReport.RecordSelectionFormula = sql
End If


CRViewer1.ReportSource = crReport
CRViewer1.ViewReport


End Sub







Public Function ADDCLIENTEREPORTE(nrocliente As Long)
    Dim sql As String
    Dim rs As New ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    'sql = " SELECT Proveedores.Id, Proveedores.Codigo, Proveedores.RazonSoc " & _
          " From Proveedores WHERE  Proveedores.Id = " & nrocliente
    
    sql = " SELECT Clientes.id, Clientes.CodCli, Clientes.RazonSoc " & _
          " From clientes WHERE  Clientes.id = " & nrocliente
    
    rs.Open sql, conn, adLockOptimistic
    
    If (rs.BOF And rs.EOF) = False Then
        If Not IsNull(rs.Fields("RazonSoc").Value) Then
            Me.txtcodprov.Text = rs!CodCli
            txtBusNombre.Text = rs!RazonSoc
        End If
    End If
    rs.Close

End Function




Private Sub Form_Unload(Cancel As Integer)

    On Error Resume Next
    conn.Close


End Sub
