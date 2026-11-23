VERSION 5.00
Object = "{C4847593-972C-11D0-9567-00A0C9273C2A}#8.0#0"; "crviewer.dll"
Begin VB.Form FormFACTURASPENDIENTESS 
   Caption         =   "Facturas pendientes"
   ClientHeight    =   8475
   ClientLeft      =   2895
   ClientTop       =   2130
   ClientWidth     =   11190
   BeginProperty Font 
      Name            =   "Times New Roman"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FormFACTURASPENDIENTESS.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   8475
   ScaleWidth      =   11190
   WindowState     =   2  'Maximized
   Begin VB.Timer Timer1 
      Interval        =   12000
      Left            =   7920
      Top             =   240
   End
   Begin VB.ComboBox Cmbvendedor 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   4080
      Style           =   2  'Dropdown List
      TabIndex        =   8
      Top             =   600
      Width           =   3495
   End
   Begin VB.CommandButton btnOk 
      Caption         =   "Buscar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   795
      Left            =   8880
      Picture         =   "FormFACTURASPENDIENTESS.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   240
      Width           =   1035
   End
   Begin VB.CommandButton btnCancelar 
      Caption         =   "Cerrar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   795
      Left            =   9960
      Picture         =   "FormFACTURASPENDIENTESS.frx":0A3F
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   240
      Width           =   1050
   End
   Begin VB.TextBox TextFechaDesde 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   120
      TabIndex        =   3
      Top             =   600
      Width           =   1635
   End
   Begin VB.TextBox TextFechaHasta 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   2040
      TabIndex        =   2
      Top             =   600
      Width           =   1635
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   5880
      TabIndex        =   1
      Top             =   8520
      Visible         =   0   'False
      Width           =   1815
   End
   Begin CRVIEWERLibCtl.CRViewer CRViewer1 
      Height          =   6495
      Left            =   120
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
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "vendedor"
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
      Left            =   4080
      TabIndex        =   9
      Top             =   360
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
      TabIndex        =   7
      Top             =   360
      Width           =   1455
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
      Top             =   360
      Width           =   1455
   End
End
Attribute VB_Name = "FormFACTURASPENDIENTESS"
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


Dim Idvendedor As Long


Dim conn As New ADODB.Connection


Dim a As Integer












Private Sub btnCancelar_Click()

Call Unload(Me)

End Sub

Private Sub btnOk_Click()


'do evente


'lblEstado.Caption = "Calculando Saldos iniciales..."
DoEvents


Call consultarpt

DoEvents


a = 1



End Sub

Private Sub Cmbvendedor_Click()


If Cmbvendedor.Text <> "Todos" Then
    Idvendedor = Cmbvendedor.ItemData(Cmbvendedor.ListIndex)
Else
    Idvendedor = 0
End If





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



Call Loadvendeor(Cmbvendedor)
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


    sql = " UPDATE Vendedor SET Vendedor.Consperiodo =  '" & Me.TextFechaDesde.Text & " - " & Me.TextFechaHasta.Text & "'"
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


    
Set crReport = crApp.OpenReport(Connectrpt & "Facturaspendientesss.rpt")


sql = " {@SALTOTAL}>0 "


If Idvendedor > 0 Then
    sql = sql & " AND {Informavtascobranzas.VendFact}= " & Idvendedor
End If



If IsDate(TextFechaDesde.Text) And IsDate(TextFechaHasta.Text) Then
    sql = sql & " AND {Informavtascobranzas.Fecha} in date (" & ano1 & "," & mes1 & "," & dia1 & ") to date (" & ano2 & "," & mes2 & "," & dia2 & ")  "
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


















Private Sub Timer1_Timer()

If a < 2 Then
    a = a + 1
    CRViewer1.Refresh
End If


End Sub




















