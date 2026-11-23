VERSION 5.00
Object = "{C4847593-972C-11D0-9567-00A0C9273C2A}#8.0#0"; "crviewer.dll"
Begin VB.Form frmRPTCLIENTES 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Listado de Clientes"
   ClientHeight    =   8115
   ClientLeft      =   1965
   ClientTop       =   2115
   ClientWidth     =   10770
   Icon            =   "frmRPTCLIENTES.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8115
   ScaleWidth      =   10770
   WindowState     =   2  'Maximized
   Begin CRVIEWERLibCtl.CRViewer CRViewer1 
      Height          =   6495
      Left            =   0
      TabIndex        =   0
      Top             =   0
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
End
Attribute VB_Name = "frmRPTCLIENTES"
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








Private Sub Form_Load()

'Me.TextFechaDesde.Text = Date
'Me.TextFechaHasta.Text = Date

Call consultarpt


    Call PieDeFormulario(Me)
End Sub

Private Sub Form_Resize()
Call RPTsize(CRViewer1, Me)
End Sub






Private Sub RPTsize(reporte As Object, formulario As Form)
reporte.Top = 0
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




    'If Principal.lblflato.BorderStyle = 0 Then
    '    Me.BackColor = &H8000000F
    '    Conn.ConnectionString = Connect
    'Else
    '    Me.BackColor = &H00000080&
    '    Conn.ConnectionString = ConnectPRUEBA
    'End If



Set crReport = crApp.OpenReport(IIf(Principal.lblflato.BorderStyle = 0, Connectrpt, ConnectPRUEBArpt) & "rptclientes.rpt")

'MsgBox IIf(Principal.lblflato.BorderStyle = 0, Connectrpt, ConnectPRUEBArpt) & "rptclientes.rpt"


'Set crReport = crApp.OpenReport(App.Path & "\rptclientes.rpt")

'sql = " {Chequexreci.Utilizado}= 'S' and {Chequexreci.Fecha} in date (" & ano1 & "," & mes1 & "," & dia1 & ") to date (" & ano2 & "," & mes2 & "," & dia2 & ")         "

'sql = " {Chequexreci.Utilizado}= 'N'  "
'crReport.RecordSelectionFormula = sql



CRViewer1.ReportSource = crReport
CRViewer1.ViewReport


End Sub









