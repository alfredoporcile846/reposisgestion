VERSION 5.00
Object = "{C4847593-972C-11D0-9567-00A0C9273C2A}#8.0#0"; "crviewer.dll"
Begin VB.Form FormRPTPRINTRECIBOS 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "  Printer Recibos"
   ClientHeight    =   8940
   ClientLeft      =   3240
   ClientTop       =   1845
   ClientWidth     =   12960
   Icon            =   "frmRptPrintRecibos.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8940
   ScaleWidth      =   12960
   WindowState     =   2  'Maximized
   Begin VB.CommandButton btnfin 
      Cancel          =   -1  'True
      Caption         =   "Salir"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   1440
      Picture         =   "frmRptPrintRecibos.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   0
      Width           =   1455
   End
   Begin VB.Timer Timer1 
      Interval        =   9000
      Left            =   5520
      Top             =   7800
   End
   Begin VB.CommandButton BtnGenerarPDF 
      Caption         =   "Generar Doc. PDF"
      Height          =   615
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   1410
   End
   Begin CRVIEWERLibCtl.CRViewer CRViewer1 
      Height          =   6495
      Left            =   360
      TabIndex        =   1
      Top             =   840
      Width           =   10935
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
   Begin VB.Label lblIDCpte 
      BorderStyle     =   1  'Fixed Single
      Caption         =   "0"
      Height          =   255
      Left            =   10800
      TabIndex        =   3
      Top             =   360
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.Label lblIDRC 
      Alignment       =   1  'Right Justify
      BorderStyle     =   1  'Fixed Single
      Caption         =   "0"
      Height          =   255
      Left            =   9480
      TabIndex        =   2
      Top             =   360
      Visible         =   0   'False
      Width           =   1215
   End
End
Attribute VB_Name = "FormRPTPRINTRECIBOS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim crApp As New CRAXDRT.Application
Dim crReport As New CRAXDRT.Report

Dim sql As String
Dim conn As New ADODB.Connection
Dim lFirstActivate As Boolean
Dim a As Integer

Private Sub btnfin_Click()
    Call Unload(Me)
End Sub

Private Sub BtnGenerarPDF_Click()
Set crReport = crApp.OpenReport(Connectrpt & "Reportes\rptPrintRecibos.rpt")
Call ConfigurarConexionCrystal(crReport)
sql = " {Ctacte.id}= " & Me.lblIDCpte.Caption
With FormRECIBOS
    
    sql = " {Ctacte.id}=  " & lblIDCpte.Caption
    crReport.RecordSelectionFormula = sql
    crReport.ExportOptions.FormatType = crEFTPortableDocFormat
    crReport.ExportOptions.DestinationType = crEDTDiskFile
    crReport.ExportOptions.PDFExportAllPages = True
    crReport.ExportOptions.DiskFileName = Connectrpt & "Recibos\" & "REC " & .TextNroSuc.Text & "-" & .TextNroRecibo.Text & " " & .lblnombrecliente.Caption & ".pdf"
    crReport.Export False

End With
End Sub

Private Sub Form_Activate()
    If lFirstActivate Then
        lFirstActivate = False
    End If
End Sub

Private Sub Form_Load()
    conn.ConnectionString = Connect
    conn.Open
    lFirstActivate = True
    Call PieDeFormulario(Me)
End Sub

Private Sub Form_Resize()
    Call RPTsize(CRViewer1, Me)
    Call consultarpt
End Sub

Private Sub RPTsize(reporte As Object, formulario As Form)
    reporte.Top = 1200
    reporte.Left = 0
    reporte.Height = formulario.ScaleHeight - 2500
    reporte.Width = formulario.ScaleWidth
End Sub

Private Sub consultarpt()

Dim sql As String

sql = " DELETE  " & _
      " FROM PrintrptFACXRECI "
conn.Execute sql

sql = " INSERT INTO PrintrptFACXRECI  (  Detalle )  " & _
      " SELECT [Factxreci].[tipocomp] + ' ' + [Factxreci].[NroFactura] AS Expr1  " & _
      " From FactXReci " & _
      " Where (((FactXReci.IDrecibo) = " & lblIDCpte.Caption & "))" & _
      " ORDER BY [Factxreci].[tipocomp] + ' ' + [Factxreci].[NroFactura]"
conn.Execute sql

sql = " DELETE  " & _
      " FROM PrintrptFACXRECICheques "
conn.Execute sql


sql = " INSERT INTO PrintrptFACXRECICheques ( Fecha, FechaPagDif, NroCheque, Importe, Utilizado, Banco ) " & _
      " SELECT Chequexreci.Fecha, Chequexreci.FechaPagDif, Chequexreci.NroCheque, Chequexreci.Importe, Chequexreci.Utilizado, Chequexreci.Banco " & _
      " From Chequexreci " & _
      " WHERE (((Chequexreci.IDrecibo)= " & lblIDCpte.Caption & "))"

conn.Execute sql

Set crReport = crApp.OpenReport(Connectrpt & "Reportes\rptPrintRecibos.rpt")
Call ConfigurarConexionCrystal(crReport)

sql = " {Ctacte.id}= " & Me.lblIDCpte.Caption
crReport.RecordSelectionFormula = sql

CRViewer1.ReportSource = crReport
CRViewer1.ViewReport



End Sub

Private Sub Form_Unload(Cancel As Integer)
    On Error Resume Next
    conn.Close
End Sub


Private Sub Timer1_Timer()
    If a < 1 Then
        a = a + 1
        'CRViewer1.Refresh
    End If
End Sub
