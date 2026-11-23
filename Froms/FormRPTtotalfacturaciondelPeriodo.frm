VERSION 5.00
Object = "{C4847593-972C-11D0-9567-00A0C9273C2A}#8.0#0"; "crviewer.dll"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form FormRPTtotalfacturaciondelPeriodo 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Totales de facturacion por periodo"
   ClientHeight    =   8340
   ClientLeft      =   2985
   ClientTop       =   1710
   ClientWidth     =   11910
   Icon            =   "FormRPTtotalfacturaciondelPeriodo.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   0
   ScaleWidth      =   0
   WindowState     =   2  'Maximized
   Begin VB.TextBox TextFechaHasta 
      Height          =   285
      Left            =   2040
      TabIndex        =   4
      Top             =   480
      Width           =   1635
   End
   Begin VB.TextBox TextFechaDesde 
      Height          =   285
      Left            =   120
      TabIndex        =   3
      Top             =   480
      Width           =   1635
   End
   Begin VB.CommandButton btnCancelar 
      Caption         =   "Cerrar"
      Height          =   795
      Left            =   9960
      Picture         =   "FormRPTtotalfacturaciondelPeriodo.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   120
      Width           =   1050
   End
   Begin VB.CommandButton btnOk 
      Caption         =   "Buscar"
      Height          =   795
      Left            =   8880
      Picture         =   "FormRPTtotalfacturaciondelPeriodo.frx":058C
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   120
      Width           =   1035
   End
   Begin MSComDlg.CommonDialog Controles 
      Left            =   12360
      Top             =   8520
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin CRVIEWERLibCtl.CRViewer CRViewer1 
      Height          =   4935
      Left            =   360
      TabIndex        =   0
      Top             =   1440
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
   Begin VB.Label Label2 
      Appearance      =   0  'Flat
      BackColor       =   &H00808080&
      BackStyle       =   0  'Transparent
      Caption         =   "Hasta"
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
      Height          =   255
      Left            =   2040
      TabIndex        =   6
      Top             =   240
      Width           =   1455
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Desde"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   5
      Top             =   240
      Width           =   1455
   End
End
Attribute VB_Name = "FormRPTtotalfacturaciondelPeriodo"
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



Private Sub btnCancelar_Click()

Call Unload(Me)


End Sub

Private Sub btnOk_Click()

Call consultarpt


End Sub

Private Sub Form_Load()


Me.BackColor = &H8000000F
conn.ConnectionString = Connect


conn.Open



Call CenterWin(Me)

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



Dim sql As String




If IsDate(TextFechaDesde.Text) And IsDate(TextFechaHasta.Text) Then

    dia1 = Day(Me.TextFechaDesde.Text)
    mes1 = Format(Month(Me.TextFechaDesde.Text), "00")
    ano1 = Year(Me.TextFechaDesde.Text)

    dia2 = Day(Me.TextFechaHasta.Text)
    mes2 = Format(Month(Me.TextFechaHasta.Text), "00")
    ano2 = Year(Me.TextFechaHasta.Text)


    sql = " UPDATE Vendedor SET Vendedor.Consperiodo =  '" & Me.TextFechaDesde.Text & " Y " & Me.TextFechaHasta.Text & "'"
    conn.Execute sql



Else


    sql = " UPDATE Vendedor SET Vendedor.Consperiodo =  ' ' "
    conn.Execute sql





End If


'CR1.SelectionFormula = "{Ofertas.OferFechaPropuesta} in Date(" & Agno1 & "," & mes1 & "," _
'& Dia1 & ") to Date(" & Agno2 & "," & Mes2 & "," & Dia2 & ")"



'If Len(Trim$(Me.txtcodprov.Text)) > 0 Then
'    'Set crReport = crApp.OpenReport(App.Path & "\rptrecibosHistorial.rpt")
'    Set crReport = crApp.OpenReport(IIf(Principal.lblflato.BorderStyle = 0, Connectrpt, ConnectPRUEBArpt) & "rptrecibosHistorial.rpt")
'    sql = " {Ctacte.Tipo}=7 AND {Ctacte.Codigo} = " & CLng(Me.txtcodprov.Text)
'    crReport.RecordSelectionFormula = sql
'Else
    'Set crReport = crApp.OpenReport(App.Path & "\rptrecibosHistorial.rpt")
    
    
    
    
    
    
    
    'sql = " {Chequexreci.Utilizado}= 'S' and {Chequexreci.Fecha} in date (" & ano1 & "," & mes1 & "," & dia1 & ") to date (" & ano2 & "," & mes2 & "," & dia2 & ")         "
    'crReport.RecordSelectionFormula = sql
'End If


    
Set crReport = crApp.OpenReport(Connectrpt & "TotalesporPeriodo.rpt")


sql = ""


'If Idvendedor > 0 Then
'    sql = " {Informavtascobranzas.VendFact}= " & Idvendedor
'End If



If IsDate(TextFechaDesde.Text) And IsDate(TextFechaHasta.Text) Then

sql = IIf(sql <> "", sql & " AND ", "") & " {TotalesporPeriodo.Fecha} in date (" & ano1 & "," & mes1 & "," & dia1 & ") to date (" & ano2 & "," & mes2 & "," & dia2 & ")  "

End If


crReport.RecordSelectionFormula = sql


CRViewer1.ReportSource = crReport

CRViewer1.ViewReport




End Sub









Private Sub Form_Unload(Cancel As Integer)

    On Error Resume Next
    conn.Close


End Sub


Private Sub TextFechaDesde_KeyPress(KeyAscii As Integer)

    KeyAscii = fmtFecha(TextFechaDesde, KeyAscii)


End Sub

Private Sub TextFechaHasta_KeyPress(KeyAscii As Integer)

    KeyAscii = fmtFecha(TextFechaHasta, KeyAscii)


End Sub
















