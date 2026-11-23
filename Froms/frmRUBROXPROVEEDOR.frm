VERSION 5.00
Object = "{C4847593-972C-11D0-9567-00A0C9273C2A}#8.0#0"; "crviewer.dll"
Begin VB.Form frmRUBROXPROVEEDOR 
   Caption         =   "Rubros principales de Proveedores"
   ClientHeight    =   8715
   ClientLeft      =   1650
   ClientTop       =   1545
   ClientWidth     =   16650
   LinkTopic       =   "Form1"
   ScaleHeight     =   8715
   ScaleWidth      =   16650
   Begin VB.CommandButton btnBuscar 
      Caption         =   "&Buscar"
      Height          =   615
      Left            =   11280
      TabIndex        =   3
      Top             =   120
      Width           =   855
   End
   Begin CRVIEWERLibCtl.CRViewer CRViewer1 
      Height          =   6735
      Left            =   240
      TabIndex        =   2
      Top             =   1200
      Width           =   16095
      DisplayGroupTree=   0   'False
      DisplayToolbar  =   -1  'True
      EnableGroupTree =   -1  'True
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
   Begin VB.ComboBox cmbrubroppal 
      Height          =   315
      Left            =   4800
      TabIndex        =   0
      Top             =   240
      Width           =   4335
   End
   Begin VB.Label Label1 
      Caption         =   "Elija Rubro:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   2520
      TabIndex        =   1
      Top             =   240
      Width           =   1815
   End
End
Attribute VB_Name = "frmRUBROXPROVEEDOR"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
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
Private Function cargorubros()

Dim sql As String
Dim a As String
Dim B As String

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset


sql = " SELECT Rubroppal.id, Rubroppal.Descripcion " & _
      " From Rubroppal ORDER BY Rubroppal.Descripcion "



rs.Open sql, conn, adLockOptimistic

Me.cmbrubroppal.Clear
Me.cmbrubroppal.AddItem "Todos"

If (rs.BOF And rs.EOF) = False Then
    rs.MoveFirst
    Do While Not rs.EOF
        'a = rs.Fields("Codigo").Value
        B = rs.Fields("Descripcion").Value
        cmbrubroppal.AddItem B '& "-" & a
        rs.MoveNext
    Loop
End If

rs.Close



cmbrubroppal.ListIndex = 0



End Function
Private Sub consultarpt()


sql = ""

Set crReport = crApp.OpenReport(Connectrpt & "LISTADOproveedoresrubos.rpt")

 


If Len(Trim$(Me.cmbrubroppal.Text)) > 0 And Me.cmbrubroppal.Text <> "Todos" Then
    
    sql = sql & IIf(Len(sql) > 0, " AND ", "") & " {Proveedores.RubroPpal}=  " & "'" & Me.cmbrubroppal.Text & "'"


End If


crReport.RecordSelectionFormula = sql
CRViewer1.ReportSource = crReport
CRViewer1.ViewReport


End Sub

Private Sub btnBuscar_Click()
Call consultarpt
End Sub

Private Sub Form_Activate()
If Principal.lblFlato.BorderStyle = 0 Then
    Me.BackColor = &H8000000F
    conn.ConnectionString = Connect
Else
    Me.BackColor = &H80&
    conn.ConnectionString = ConnectPRUEBA
End If
conn.Open


Call CenterWin(Me)


Call cargorubros

End Sub

