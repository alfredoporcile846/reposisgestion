VERSION 5.00
Object = "{C4847593-972C-11D0-9567-00A0C9273C2A}#8.0#0"; "crviewer.dll"
Begin VB.Form frmrptCOMISIONES 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Listado de Comisiones"
   ClientHeight    =   8115
   ClientLeft      =   2550
   ClientTop       =   2175
   ClientWidth     =   9510
   Icon            =   "frmrptCOMISIONES.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8115
   ScaleWidth      =   9510
   WindowState     =   2  'Maximized
   Begin VB.TextBox TextFechaHasta 
      Height          =   285
      Left            =   1440
      TabIndex        =   3
      Top             =   480
      Width           =   1275
   End
   Begin VB.TextBox TextFechaDesde 
      Height          =   285
      Left            =   0
      TabIndex        =   2
      Top             =   480
      Width           =   1275
   End
   Begin VB.CommandButton btnCancelar 
      Caption         =   "Cerrar"
      Height          =   795
      Left            =   3840
      Picture         =   "frmrptCOMISIONES.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   0
      Width           =   1050
   End
   Begin VB.CommandButton btnOk 
      Caption         =   "Buscar"
      Height          =   795
      Left            =   2760
      Picture         =   "frmrptCOMISIONES.frx":058C
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   0
      Width           =   1035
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
      TabIndex        =   6
      Top             =   240
      Width           =   1455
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
      TabIndex        =   5
      Top             =   240
      Width           =   1455
   End
End
Attribute VB_Name = "frmrptCOMISIONES"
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








Private Sub Btncancelar_Click()

Unload Me

End Sub

Private Sub btnOk_Click()

If IsDate(Me.TextFechaDesde.Text) = True And IsDate(Me.TextFechaHasta.Text) = True Then
    Call Cargodatos
    Call consultarpt
End If



End Sub

Private Sub Form_Load()







Me.TextFechaDesde.Text = Date
Me.TextFechaHasta.Text = Date


Call Cargodatos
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


dia1 = Day(Me.TextFechaDesde.Text)
mes1 = Format(Month(Me.TextFechaDesde.Text), "00")
ano1 = Year(Me.TextFechaDesde.Text)

dia2 = Day(Me.TextFechaHasta.Text)
mes2 = Format(Month(Me.TextFechaHasta.Text), "00")
ano2 = Year(Me.TextFechaHasta.Text)


'CR1.SelectionFormula = "{Ofertas.OferFechaPropuesta} in Date(" & Agno1 & "," & mes1 & "," _
'& Dia1 & ") to Date(" & Agno2 & "," & Mes2 & "," & Dia2 & ")"

'Set crReport = crApp.OpenReport(App.Path & "\comisiones.rpt")



Set crReport = crApp.OpenReport(IIf(Principal.lblflato.BorderStyle = 0, Connectrpt, ConnectPRUEBArpt) & "comisiones.rpt")




'sql = " {Consultacomisionfinal222.Fecha}   in date (" & ano1 & "," & mes1 & "," & dia1 & ") to date (" & ano2 & "," & mes2 & "," & dia2 & ")         "

'crReport.RecordSelectionFormula = sql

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






Private Sub Cargodatos()

If Principal.lblflato.BorderStyle = 0 Then
    'Me.BackColor = &H8000000F
    conn.ConnectionString = Connect
Else
    'Me.BackColor = &H80&
    conn.ConnectionString = ConnectPRUEBA
End If
conn.Open




sql = " DELETE  * FROM CVendedor "

conn.Execute (sql)



If Principal.lblflato.BorderStyle = 0 Then

    sql = " INSERT INTO CVendedor ( CodVendedor, Vendedor_Nombre, Idcli, Codigo, Fecha, Ctacte_Nombre, NroFactura, Idcompbte, COMISION, Tipo, Neto, Letra, neto2, SaldoComision ) " & _
          " SELECT DISTINCT Factxreci.CodVendedor, Vendedor.Nombre, Factxreci.Idcli, Ctacte.Codigo, Factxreci.Fecha, Ctacte.Nombre, Factxreci.NroFactura, Factxreci.Idcompbte, Clientes.COMISION, Ctacte.Tipo, Ctacte.Neto, Ctacte.Letra, IIf([letra]='A',[Neto],([neto]/1.21)) AS neto2, ([neto2]*([Comision]/100)) AS SaldoComision " & _
          " FROM (Ctacte INNER JOIN Clientes ON Ctacte.IDcliente = Clientes.id) INNER JOIN (Factxreci INNER JOIN Vendedor ON Factxreci.CodVendedor = Vendedor.Codigo) ON Ctacte.id = Factxreci.Idcompbte " & _
          " WHERE (((Factxreci.CodVendedor)=1) AND ((Factxreci.Fecha) Between #" & Format(TextFechaDesde.Text, "mm/dd/yyyy") & "#" & " and # " & Format(TextFechaHasta.Text, "mm/dd/yyyy") & "#  ) AND ((Ctacte.Tipo)=1)) " & _
          " ORDER BY Factxreci.Fecha, Ctacte.Nombre, Factxreci.NroFactura "

    conn.Execute (sql)
    
    
    'sql = " INSERT INTO CVendedor ( Fecha, Vendedor_Nombre, Codigo, Ctacte_Nombre, COMISION, Tipo, Neto, Letra, neto2, SaldoComision, NroFactura, Idcli ) " & _
           " SELECT DISTINCT Ctacte.Fecha, Vendedor.Nombre, Ctacte.Codigo, Ctacte.Nombre, Clientes.COMISION, Ctacte.Tipo, Ctacte.Neto, Ctacte.Letra, IIf([letra]= 'A',([Neto]*-1),(([neto]/1.21)*-1)) AS neto2, ([neto2]*([Comision]/100)) AS SaldoComision, Ctacte.NroCompbte, Ctacte.IDcliente " & _
           " FROM (Ctacte INNER JOIN Clientes ON Ctacte.IDcliente = Clientes.id) INNER JOIN Vendedor ON Ctacte.VendFact = Vendedor.Codigo " & _
           " WHERE (((Ctacte.Fecha) Between   #" & Format(TextFechaDesde.Text, "mm/dd/yyyy") & "#" & " and # " & Format(TextFechaHasta.Text, "mm/dd/yyyy") & "#     ) AND ((Ctacte.Tipo)=3)) " & _
           " ORDER BY Ctacte.Nombre "
      
      
      
      
      
    sql = " INSERT INTO CVendedor ( Fecha, Vendedor_Nombre, Codigo, Ctacte_Nombre, COMISION, Tipo, Neto, Letra, neto2, SaldoComision, NroFactura, Idcli, CodVendedor, Idcompbte ) " & _
          " SELECT DISTINCT Ctacte.Fecha, Vendedor.Nombre, Ctacte.Codigo, Ctacte.Nombre, Clientes.COMISION, Ctacte.Tipo, Ctacte.Neto, Ctacte.Letra, IIf([letra]='A' ,([Neto]*-1),(([neto]/1.21)*-1)) AS neto2, ([neto2]*([Comision]/100)) AS SaldoComision, Ctacte.NroCompbte, Ctacte.IDcliente, Vendedor.Codigo, Ctacte.id " & _
          " FROM (Ctacte INNER JOIN Clientes ON Ctacte.IDcliente = Clientes.id) INNER JOIN Vendedor ON Ctacte.VendFact = Vendedor.Codigo " & _
          " WHERE (((Ctacte.Fecha) Between   #" & Format(TextFechaDesde.Text, "mm/dd/yyyy") & "#" & " and # " & Format(TextFechaHasta.Text, "mm/dd/yyyy") & "# ) AND ((Ctacte.Tipo)=3)) " & _
          " ORDER BY Ctacte.Nombre "

    conn.Execute (sql)



Else


sql = " INSERT INTO CVendedor ( CodVendedor, Vendedor_Nombre, Idcli, Codigo, Fecha, Ctacte_Nombre, NroFactura, Idcompbte, COMISION, Tipo, Neto, Letra, neto2, SaldoComision ) " & _
          " SELECT DISTINCT Factxreci.CodVendedor, Vendedor.Nombre, Factxreci.Idcli, Ctacte.Codigo, Factxreci.Fecha, Ctacte.Nombre, Factxreci.NroFactura, Factxreci.Idcompbte, Clientes.COMISION, Ctacte.Tipo, Ctacte.Neto, Ctacte.Letra,  [Neto] AS neto2, ([neto2]*([Comision]/100)) AS SaldoComision " & _
          " FROM (Ctacte INNER JOIN Clientes ON Ctacte.IDcliente = Clientes.id) INNER JOIN (Factxreci INNER JOIN Vendedor ON Factxreci.CodVendedor = Vendedor.Codigo) ON Ctacte.id = Factxreci.Idcompbte " & _
          " WHERE (((Factxreci.CodVendedor)=1) AND ((Factxreci.Fecha) Between #" & Format(TextFechaDesde.Text, "mm/dd/yyyy") & "#" & " and # " & Format(TextFechaHasta.Text, "mm/dd/yyyy") & "#  ) AND ((Ctacte.Tipo)=1)) " & _
          " ORDER BY Factxreci.Fecha, Ctacte.Nombre, Factxreci.NroFactura "

    conn.Execute (sql)
    
    
    'sql = " INSERT INTO CVendedor ( Fecha, Vendedor_Nombre, Codigo, Ctacte_Nombre, COMISION, Tipo, Neto, Letra, neto2, SaldoComision, NroFactura, Idcli ) " & _
           " SELECT DISTINCT Ctacte.Fecha, Vendedor.Nombre, Ctacte.Codigo, Ctacte.Nombre, Clientes.COMISION, Ctacte.Tipo, Ctacte.Neto, Ctacte.Letra, IIf([letra]= 'A',([Neto]*-1),(([neto]/1.21)*-1)) AS neto2, ([neto2]*([Comision]/100)) AS SaldoComision, Ctacte.NroCompbte, Ctacte.IDcliente " & _
           " FROM (Ctacte INNER JOIN Clientes ON Ctacte.IDcliente = Clientes.id) INNER JOIN Vendedor ON Ctacte.VendFact = Vendedor.Codigo " & _
           " WHERE (((Ctacte.Fecha) Between   #" & Format(TextFechaDesde.Text, "mm/dd/yyyy") & "#" & " and # " & Format(TextFechaHasta.Text, "mm/dd/yyyy") & "#     ) AND ((Ctacte.Tipo)=3)) " & _
           " ORDER BY Ctacte.Nombre "
      
      
      
      
      
    sql = " INSERT INTO CVendedor ( Fecha, Vendedor_Nombre, Codigo, Ctacte_Nombre, COMISION, Tipo, Neto, Letra, neto2, SaldoComision, NroFactura, Idcli, CodVendedor, Idcompbte ) " & _
          " SELECT DISTINCT Ctacte.Fecha, Vendedor.Nombre, Ctacte.Codigo, Ctacte.Nombre, Clientes.COMISION, Ctacte.Tipo, Ctacte.Neto, Ctacte.Letra,  ([Neto]*-1) AS neto2, ([neto2]*([Comision]/100)) AS SaldoComision, Ctacte.NroCompbte, Ctacte.IDcliente, Vendedor.Codigo, Ctacte.id " & _
          " FROM (Ctacte INNER JOIN Clientes ON Ctacte.IDcliente = Clientes.id) INNER JOIN Vendedor ON Ctacte.VendFact = Vendedor.Codigo " & _
          " WHERE (((Ctacte.Fecha) Between   #" & Format(TextFechaDesde.Text, "mm/dd/yyyy") & "#" & " and # " & Format(TextFechaHasta.Text, "mm/dd/yyyy") & "# ) AND ((Ctacte.Tipo)=3)) " & _
          " ORDER BY Ctacte.Nombre "

    conn.Execute (sql)





End If



conn.Close



End Sub







