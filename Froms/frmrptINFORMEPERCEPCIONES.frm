VERSION 5.00
Object = "{C4847593-972C-11D0-9567-00A0C9273C2A}#8.0#0"; "crviewer.dll"
Begin VB.Form frmrptINFORMEPERCEPCIONES 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Informe de Percepciones de Ingresos Brutos"
   ClientHeight    =   8235
   ClientLeft      =   4635
   ClientTop       =   1755
   ClientWidth     =   7200
   Icon            =   "frmrptINFORMEPERCEPCIONES.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8235
   ScaleWidth      =   7200
   WindowState     =   2  'Maximized
   Begin VB.CommandButton btnOk 
      Caption         =   "Buscar"
      Height          =   795
      Left            =   2760
      Picture         =   "frmrptINFORMEPERCEPCIONES.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   0
      Width           =   1035
   End
   Begin VB.CommandButton btnCancelar 
      Caption         =   "Cerrar"
      Height          =   795
      Left            =   3840
      Picture         =   "frmrptINFORMEPERCEPCIONES.frx":0A3F
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   0
      Width           =   1050
   End
   Begin VB.TextBox TextFechaDesde 
      Height          =   285
      Left            =   0
      TabIndex        =   1
      Top             =   480
      Width           =   1275
   End
   Begin VB.TextBox TextFechaHasta 
      Height          =   285
      Left            =   1440
      TabIndex        =   0
      Top             =   480
      Width           =   1275
   End
   Begin CRVIEWERLibCtl.CRViewer CRViewer1 
      Height          =   6495
      Left            =   0
      TabIndex        =   4
      Top             =   840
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
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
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
      Height          =   255
      Left            =   0
      TabIndex        =   6
      Top             =   240
      Width           =   1455
   End
   Begin VB.Label Label2 
      Appearance      =   0  'Flat
      BackColor       =   &H00808080&
      BackStyle       =   0  'Transparent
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
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   1500
      TabIndex        =   5
      Top             =   240
      Width           =   1455
   End
End
Attribute VB_Name = "frmrptINFORMEPERCEPCIONES"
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






Private Sub btncancelar_Click()

Unload Me

End Sub

Private Sub btnOk_Click()

If IsDate(Me.TextFechaDesde.Text) = True And IsDate(Me.TextFechaHasta.Text) = True Then
    Call consultarpt
End If



End Sub

Private Sub Form_Load()

Me.TextFechaDesde.Text = Date - 15
Me.TextFechaHasta.Text = Date

Call consultarpt


    Call PieDeFormulario(Me)
End Sub

Private Sub Form_Resize()
Call RPTsize(CRViewer1, Me)
End Sub






Private Sub RPTsize(reporte As Object, formulario As Form)
reporte.Top = 1000
reporte.Left = 0
reporte.Height = formulario.ScaleHeight - 2500
reporte.Width = formulario.ScaleWidth
End Sub











Private Sub consultarpt()


'SELECT Ctacte.Fecha, Ctacte.Tipo, Ctacte.Nrosuc, Ctacte.NroCompbte, Ctacte.Codigo, Ctacte.Nombre, Ctacte.NroCuit, Ctacte.Autorizado, Ctacte.Retenibr, IIf([ctacte.Tipo]=1,"FC",IIf([ctacte.tipo]=2,"ND","NC")) AS tipoNomb, IIf([ctacte].[tipo]=3,[ctacte].[retenibr]*-1,[ctacte.retenibr]) AS Percep INTO PercepcionesInfo
'From Ctacte
'WHERE (((Ctacte.Fecha) Between #12/1/2015# And #12/31/2015#) AND ((Ctacte.Retenibr)>0))
'ORDER BY Ctacte.Fecha, Ctacte.Tipo;



dia1 = Day(Me.TextFechaDesde.Text)
mes1 = Format(Month(Me.TextFechaDesde.Text), "00")
ano1 = Year(Me.TextFechaDesde.Text)

dia2 = Day(Me.TextFechaHasta.Text)
mes2 = Format(Month(Me.TextFechaHasta.Text), "00")
ano2 = Year(Me.TextFechaHasta.Text)


'CR1.SelectionFormula = "{Ofertas.OferFechaPropuesta} in Date(" & Agno1 & "," & mes1 & "," _
'& Dia1 & ") to Date(" & Agno2 & "," & Mes2 & "," & Dia2 & ")"

'Set crReport = crApp.OpenReport(App.Path & "\rptrecibos.rpt")



Set crReport = crApp.OpenReport(IIf(Principal.lblflato.BorderStyle = 0, Connectrpt, ConnectPRUEBArpt) & "InfPercepcion.rpt")




'sql = " {Altas de Datos.TIPO}= 7   AND   {Altas de Datos.RETENIBR}>0   AND  {Altas de Datos.Fecha} in date (" & ano1 & "," & mes1 & "," & dia1 & ") to date (" & ano2 & "," & mes2 & "," & dia2 & ")         "



'sql = " {Ctacte.Tipo}= 1 and  {Ctacte.Retenibr} >0 AND {Ctacte.Anulado}= false AND {Ctacte.Fecha} in date (" & ano1 & "," & mes1 & "," & dia1 & ") to date (" & ano2 & "," & mes2 & "," & dia2 & ")  "





sql = " ( {Ctacte.Tipo}=2  OR {Ctacte.Tipo}= 1  OR {Ctacte.Tipo}= 3  )  AND  {Ctacte.Retenibr}>0 AND {Ctacte.Anulado}= false AND {Ctacte.Fecha} in date (" & ano1 & "," & mes1 & "," & dia1 & ") to date (" & ano2 & "," & mes2 & "," & dia2 & ")  "


crReport.RecordSelectionFormula = sql
CRViewer1.ReportSource = crReport
CRViewer1.ViewReport


End Sub




Private Sub TextFechaDesde_KeyPress(KeyAscii As Integer)

    KeyAscii = fmtFecha(TextFechaDesde, KeyAscii)


End Sub

Private Sub TextFechaHasta_KeyPress(KeyAscii As Integer)

    KeyAscii = fmtFecha(TextFechaHasta, KeyAscii)


End Sub








