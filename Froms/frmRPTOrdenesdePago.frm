VERSION 5.00
Object = "{C4847593-972C-11D0-9567-00A0C9273C2A}#8.0#0"; "crviewer.dll"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmRPTOrdenesdePago 
   Caption         =   "Listado de Ordenes de Pago"
   ClientHeight    =   7605
   ClientLeft      =   4935
   ClientTop       =   1950
   ClientWidth     =   12420
   Icon            =   "frmRPTOrdenesdePago.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   7605
   ScaleWidth      =   12420
   Begin VB.CommandButton btnOrdenPago 
      Caption         =   "OP"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   795
      Left            =   4920
      TabIndex        =   8
      Top             =   0
      Width           =   1095
   End
   Begin VB.CommandButton btnOk 
      Caption         =   "Buscar"
      Height          =   795
      Left            =   3840
      Picture         =   "frmRPTOrdenesdePago.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   0
      Width           =   1035
   End
   Begin VB.CommandButton btnCancelar 
      Caption         =   "Cerrar"
      Height          =   795
      Left            =   6120
      Picture         =   "frmRPTOrdenesdePago.frx":0A3F
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   0
      Width           =   1050
   End
   Begin VB.TextBox TextFechaDesde 
      Height          =   285
      Left            =   0
      TabIndex        =   2
      Top             =   480
      Width           =   1275
   End
   Begin VB.TextBox TextFechaHasta 
      Height          =   285
      Left            =   1440
      TabIndex        =   1
      Top             =   480
      Width           =   1275
   End
   Begin VB.CommandButton Btnexportarexcel 
      Caption         =   "&Exportar"
      Height          =   795
      Left            =   2760
      Picture         =   "frmRPTOrdenesdePago.frx":0B89
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   0
      Width           =   1035
   End
   Begin CRVIEWERLibCtl.CRViewer CRViewer1 
      Height          =   6495
      Left            =   0
      TabIndex        =   5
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
   Begin MSComDlg.CommonDialog Controles 
      Left            =   10200
      Top             =   3120
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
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
      Left            =   0
      TabIndex        =   7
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
         Size            =   8.25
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
End
Attribute VB_Name = "frmRPTOrdenesdePago"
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






Private Sub btnCancelar_Click()

Unload Me

End Sub

Private Sub Btnexportarexcel_Click()




    
On Error GoTo cancelar
Dim NombreArchivo As String

'Controles.Filter = "Archivos de texto (*.txt)|*.txt|texto enriquecido_(*.rtf)|*.rtf|archivos de cllipper5(*.prg)|*.prg| todos los archivos(*.*)|*.* "

Controles.Filter = "Archivos de Excel (*.xls)|*.xls|*.* "
Controles.FilterIndex = 1
Controles.ShowSave
NombreArchivo = Controles.FileName

'If Controles.FilterIndex <> 2 Then
'    Texto.SaveFile NombreArchivo, rtfText
'Else
'If Right(NombreArchivo, 3) <> "rtf" Then
'    NombreArchivo = Left(NombreArchivo, Len(NombreArchivo) - 3) & "rtf"
'End If
'Texto.SaveFile NombreArchivo

'If Exportar_Excel(App.Path & "\libro1.xls", Grd) Then
If Exportar_Excel(NombreArchivo) Then
    MsgBox " Datos exportados en " & NombreArchivo, vbInformation
End If



cancelar:
Exit Sub

    




End Sub

Private Sub btnOk_Click()

If IsDate(Me.TextFechaDesde.Text) = True And IsDate(Me.TextFechaHasta.Text) = True Then
    Call consultarpt
End If



End Sub

Private Sub btnOrdenPago_Click()

frmordpago.Show vbModal


End Sub

Private Sub Form_Load()

Me.TextFechaDesde.Text = Date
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


dia1 = Day(Me.TextFechaDesde.Text)
mes1 = Format(Month(Me.TextFechaDesde.Text), "00")
ano1 = Year(Me.TextFechaDesde.Text)

dia2 = Day(Me.TextFechaHasta.Text)
mes2 = Format(Month(Me.TextFechaHasta.Text), "00")
ano2 = Year(Me.TextFechaHasta.Text)


'CR1.SelectionFormula = "{Ofertas.OferFechaPropuesta} in Date(" & Agno1 & "," & mes1 & "," _
'& Dia1 & ") to Date(" & Agno2 & "," & Mes2 & "," & Dia2 & ")"

'Set crReport = crApp.OpenReport(App.Path & "\rptrecibos.rpt")




Set crReport = crApp.OpenReport(IIf(Principal.lblflato.BorderStyle = 0, Connectrpt, ConnectPRUEBArpt) & "rptop.rpt")




sql = " {Altas de Datos.Tipo}=7  AND  {Altas de Datos.Fecha} in date (" & ano1 & "," & mes1 & "," & dia1 & ") to date (" & ano2 & "," & mes2 & "," & dia2 & ")         "




'sql = " {Altas de Datos.TIPO}=7 "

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

















Private Function Exportar_Excel(sOutputPath As String) As Boolean
      
        On Error GoTo Error_Handler
      
        
        
        Dim sConn As New ADODB.Connection
        
        
        Dim sql As String
        
        Set sConn = New ADODB.Connection
        sConn.ConnectionString = Connect
        sConn.Open

        
        
        Dim sRs As New ADODB.Recordset
        Set sRs = New ADODB.Recordset
        
        
        Dim o_Excel     As Object
        Dim o_Libro     As Object
        Dim o_Hoja      As Object
        Dim Fila        As Long
        Dim Columna     As Long
          
          
        ' -- Crea el objeto Excel, el objeto workBook y el objeto sheet
        Set o_Excel = CreateObject("Excel.Application")
        Set o_Libro = o_Excel.Workbooks.Add
        Set o_Hoja = o_Libro.Worksheets.Add
          
        ' -- Bucle para Exportar los datos
        
        Fila = 0
        
        sql = " SELECT Ctacte.id, Ctacte.NroCompbte, Ctacte.Fecha, Ctacte.Nombre, Ctacte.Tipo, Ctacte.Total, Ctacte.EFECTIVO, Ctacte.CHEQUES, Ctacte.Reteniva, Ctacte.Retengan, Ctacte.Retenibr, Ctacte.ProvinciaIIBB, Ctacte.Retensuss " & _
              " From Ctacte Where (((Ctacte.Tipo) = 7) And ((Ctacte.Anulado) = False) And ((Ctacte.flato) = 0)) ORDER BY  Ctacte.Fecha , Ctacte.NroCompbte "
        
        sRs.Open sql, sConn, adOpenStatic, adLockOptimistic
    
        If (sRs.BOF And sRs.EOF) = False Then
            sRs.MoveFirst
            Do While Not sRs.EOF
                'For Fila = 0 To sRs.RecordCount - 1
                For Columna = 0 To sRs.Fields.Count - 1
                    
                    If Columna = 1 Then
                        o_Hoja.Cells(Fila + 1, Columna + 1).Value = "0001" & "-" & sRs.Fields(Columna).Value
                    Else
                        o_Hoja.Cells(Fila + 1, Columna + 1).Value = sRs.Fields(Columna).Value
                    End If
                    
                
                Next Columna
                'Next Fila
                
                
                Fila = Fila + 1
                
                sRs.MoveNext
            Loop
            
        
        End If
        
        
        'With FlexGrid
        '    For Fila = 0 To .Rows - 1
        '        For Columna = 0 To .Cols - 1
        '            'o_Hoja.Cells(Fila + 1, Columna + 1).Value = .TextMatrix(Fila, Columna)
        '            If Columna = 1 And Fila >= 1 Then
        '                o_Hoja.Cells(Fila + 1, Columna + 1).Value = .TextMatrix(Fila, Columna) & "."
        '                'o_Excel.Columns(Columna).Select
        '                'o_Excel.Selection.NumberFormat = "DD/MM/AAAA"
        '            Else
        '                o_Hoja.Cells(Fila + 1, Columna + 1).Value = .TextMatrix(Fila, Columna)
        '            End If
        '        Next Columna
        '    Next Fila
        'End With
        
        
        
        sRs.Close
        sConn.Close
        Set sConn = Nothing
        Set sRs = Nothing

        
        
        o_Libro.Close True, sOutputPath
        ' -- Cerrar Excel
        o_Excel.Quit
        ' -- Terminar instancias
        Call ReleaseObjects(o_Excel, o_Libro, o_Hoja)
        Exportar_Excel = True
        
        
    
    Exit Function
      
    ' -- Controlador de Errores
Error_Handler:
        ' -- Cierra la hoja y el la aplicación Excel
        
        
        sRs.Close
        sConn.Close
        Set sConn = Nothing
        Set sRs = Nothing
        
        
        If Not o_Libro Is Nothing Then: o_Libro.Close False
        If Not o_Excel Is Nothing Then: o_Excel.Quit
        Call ReleaseObjects(o_Excel, o_Libro, o_Hoja)
        If Err.Number <> 1004 Then MsgBox Err.Description, vbCritical
    
    
    End Function











  
    ' -------------------------------------------------------------------
    ' \\ -- Eliminar objetos para liberar recursos
    ' -------------------------------------------------------------------
    Private Sub ReleaseObjects(o_Excel As Object, o_Libro As Object, o_Hoja As Object)
        If Not o_Excel Is Nothing Then Set o_Excel = Nothing
        If Not o_Libro Is Nothing Then Set o_Libro = Nothing
        If Not o_Hoja Is Nothing Then Set o_Hoja = Nothing
    End Sub
    
    






















