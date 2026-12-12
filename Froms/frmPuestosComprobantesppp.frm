VERSION 5.00
Begin VB.Form frmPuestosComprobantes 
   Caption         =   "Puntos de venta por puesto"
   ClientHeight    =   5475
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   8235
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5475
   ScaleWidth      =   8235
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnSalir 
      Caption         =   "Salir"
      Height          =   600
      Left            =   7200
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   4440
      Width           =   870
   End
   Begin VB.CommandButton btnGuardar 
      Caption         =   "Guardar"
      Height          =   600
      Left            =   6240
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   4440
      Width           =   870
   End
   Begin VB.ComboBox cmbPuesto 
      Height          =   315
      Left            =   240
      TabIndex        =   1
      Style           =   2  'Dropdown List
      Top             =   600
      Width           =   2295
   End
   Begin VB.ListBox lstComprobantes 
      Height          =   2595
      Left            =   240
      TabIndex        =   0
      Top             =   1320
      Width           =   7815
   End
   Begin VB.Label lblPuesto 
      AutoSize        =   -1  'True
      Caption         =   "Puesto:"
      Height          =   195
      Left            =   240
      TabIndex        =   6
      Top             =   360
      Width           =   540
   End
   Begin VB.Label lblComprobantes 
      AutoSize        =   -1  'True
      Caption         =   "Puntos de venta habilitados:"
      Height          =   195
      Left            =   240
      TabIndex        =   5
      Top             =   1080
      Width           =   1860
   End
   Begin VB.Label lblAyuda 
      Caption         =   "Marque los puntos de venta que este puesto puede utilizar."
      Height          =   375
      Left            =   240
      TabIndex        =   2
      Top             =   3960
      Width           =   6135
   End
End
Attribute VB_Name = "frmPuestosComprobantes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private m_Flatos() As Long
Private m_Sucursales() As Long
Private m_IdCargado As Long
Private m_CargaValida As Boolean
Private m_Cargando As Boolean

Private Sub Form_Load()
    Dim rs As ADODB.Recordset
    Dim conn As ADODB.Connection
    On Error GoTo ControlError
    m_Cargando = True
    btnGuardar.Enabled = False
    Set conn = New ADODB.Connection
    conn.ConnectionString = Connect
    conn.Open
    Set rs = conn.Execute("SELECT IdPuesto, Nombre FROM PuestosVenta ORDER BY Nombre")
    cmbPuesto.Clear
    Do While Not rs.EOF
        cmbPuesto.AddItem rs!IdPuesto & " - " & rs!Nombre
        cmbPuesto.ItemData(cmbPuesto.NewIndex) = CLng(rs!IdPuesto)
        rs.MoveNext
    Loop
    rs.Close
    conn.Close
    m_Cargando = False
    If cmbPuesto.ListCount > 0 Then cmbPuesto.ListIndex = 0
    Call PieDeFormulario(Me)
    Exit Sub
ControlError:
    m_Cargando = False
    MsgBox Err.Description, vbExclamation, "Error al cargar puestos"
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    If Not conn Is Nothing Then conn.Close
End Sub

Private Sub cmbPuesto_Click()
    If m_Cargando Then Exit Sub
    If cmbPuesto.ListIndex < 0 Then Exit Sub
    CargarComprobantes
End Sub

Private Sub CargarComprobantes()
    Dim conn As ADODB.Connection
    Dim rs As ADODB.Recordset
    Dim nIdPuesto As Long
    Dim i As Long
    Dim sSQL As String
    Dim sEtiqueta As String
    On Error GoTo ControlError
    m_CargaValida = False
    btnGuardar.Enabled = False
    lstComprobantes.Clear
    nIdPuesto = cmbPuesto.ItemData(cmbPuesto.ListIndex)
    Set conn = New ADODB.Connection
    conn.ConnectionString = Connect
    conn.Open

    ' UNION conserva asignaciones existentes aunque ya no esten en Nrofact.
    sSQL = "SELECT d.Flato, d.Sucursal, " & _
           "CASE WHEN p.IdPuesto IS NULL THEN 0 ELSE 1 END AS Habilitado " & _
           "FROM (SELECT Flato, Sucursal FROM dbo.Nrofact " & _
           "WHERE Flato IS NOT NULL AND Sucursal IS NOT NULL " & _
           "UNION SELECT Flato, Sucursal FROM dbo.PuestosVentaXComprobantes " & _
           "WHERE IdPuesto = " & nIdPuesto & ") d " & _
           "LEFT JOIN dbo.PuestosVentaXComprobantes p " & _
           "ON p.Flato = d.Flato AND p.Sucursal = d.Sucursal " & _
           "AND p.IdPuesto = " & nIdPuesto & _
           " ORDER BY d.Flato, d.Sucursal"
    Set rs = conn.Execute(sSQL)
    Do While Not rs.EOF
        i = lstComprobantes.ListCount
        ReDim Preserve m_Flatos(0 To i)
        ReDim Preserve m_Sucursales(0 To i)
        m_Flatos(i) = CLng(rs!Flato)
        m_Sucursales(i) = CLng(rs!Sucursal)
        sEtiqueta = "Sucursal " & Format$(m_Sucursales(i), "0000")
        If m_Flatos(i) = 0 Then
            sEtiqueta = sEtiqueta & " - Formal"
        ElseIf m_Flatos(i) = 1 Then
            sEtiqueta = sEtiqueta & " - Informal"
        Else
            sEtiqueta = sEtiqueta & " - Flato " & m_Flatos(i)
        End If
        lstComprobantes.AddItem sEtiqueta
        lstComprobantes.ItemData(lstComprobantes.NewIndex) = i
        lstComprobantes.Selected(lstComprobantes.NewIndex) = (rs!Habilitado = 1)
        rs.MoveNext
    Loop
    rs.Close
    conn.Close
    m_IdCargado = nIdPuesto
    m_CargaValida = True
    btnGuardar.Enabled = True
    Exit Sub
ControlError:
    MsgBox Err.Description, vbExclamation, "Error al cargar puntos de venta"
    On Error Resume Next
    lstComprobantes.Clear
    If Not rs Is Nothing Then rs.Close
    If Not conn Is Nothing Then conn.Close
End Sub

Private Sub btnGuardar_Click()
    Dim conn As ADODB.Connection
    Dim nIdPuesto As Long
    Dim i As Long
    Dim j As Long
    Dim nMarcadas As Long
    Dim bTrans As Boolean
    Dim sError As String
    On Error GoTo ControlError
    If cmbPuesto.ListIndex < 0 Or Not m_CargaValida Then Exit Sub
    nIdPuesto = cmbPuesto.ItemData(cmbPuesto.ListIndex)
    If nIdPuesto <> m_IdCargado Then Exit Sub
    For i = 0 To lstComprobantes.ListCount - 1
        If lstComprobantes.Selected(i) Then nMarcadas = nMarcadas + 1
    Next
    If nMarcadas = 0 Then
        If MsgBox("El puesto quedara sin puntos de venta habilitados. Continua?", _
                  vbYesNo + vbQuestion, "ATENCION") <> vbYes Then Exit Sub
    End If
    Set conn = New ADODB.Connection
    conn.ConnectionString = Connect
    conn.Open
    conn.BeginTrans
    bTrans = True
    conn.Execute "DELETE FROM dbo.PuestosVentaXComprobantes WHERE IdPuesto = " & nIdPuesto, , adExecuteNoRecords
    For i = 0 To lstComprobantes.ListCount - 1
        If lstComprobantes.Selected(i) Then
            j = lstComprobantes.ItemData(i)
            conn.Execute "INSERT INTO dbo.PuestosVentaXComprobantes " & _
                         "(IdPuesto, Flato, Sucursal) VALUES (" & _
                         nIdPuesto & ", " & m_Flatos(j) & ", " & _
                         m_Sucursales(j) & ")", , adExecuteNoRecords
        End If
    Next
    conn.CommitTrans
    bTrans = False
    conn.Close
    MsgBox "Puntos de venta guardados para " & cmbPuesto.Text, vbInformation
    Exit Sub
ControlError:
    sError = Err.Description
    On Error Resume Next
    If Not conn Is Nothing Then
        If bTrans Then conn.RollbackTrans
        conn.Close
    End If
    MsgBox sError, vbExclamation, "Error al guardar"
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub
