VERSION 5.00
Begin VB.Form frmPuestosComprobantes 
   Caption         =   "Puntos de venta por puesto"
   ClientHeight    =   5475
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   10500
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5475
   ScaleWidth      =   10500
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnSalir 
      Caption         =   "Salir"
      Height          =   600
      Left            =   9360
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   4440
      Width           =   870
   End
   Begin VB.CommandButton btnGuardar 
      Caption         =   "Guardar"
      Height          =   600
      Left            =   8400
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   4440
      Width           =   870
   End
   Begin VB.ComboBox cmbPuesto 
      Height          =   315
      Left            =   240
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   600
      Width           =   2295
   End
   Begin VB.ListBox lstComprobantes 
      Height          =   2595
      Left            =   240
      TabIndex        =   0
      Top             =   1320
      Width           =   4200
   End
   Begin VB.ListBox lstHabilitados 
      Height          =   2595
      Left            =   6000
      TabIndex        =   7
      Top             =   1320
      Width           =   4200
   End
   Begin VB.CommandButton btnAgregar 
      Caption         =   "Agregar >"
      Height          =   420
      Left            =   4560
      TabIndex        =   9
      Top             =   1800
      Width           =   1320
   End
   Begin VB.CommandButton btnQuitar 
      Caption         =   "< Quitar"
      Height          =   420
      Left            =   4560
      TabIndex        =   10
      Top             =   2400
      Width           =   1320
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
      Caption         =   "Sucursales disponibles:"
      Height          =   195
      Left            =   240
      TabIndex        =   5
      Top             =   1080
      Width           =   1860
   End
   Begin VB.Label lblAyuda 
      Caption         =   "Agregue o quite sucursales y presione Guardar para confirmar."
      Height          =   375
      Left            =   240
      TabIndex        =   2
      Top             =   3960
      Width           =   6135
   End
   Begin VB.Label lblHabilitados 
      Caption         =   "Sucursales habilitadas:"
      Height          =   255
      Left            =   6000
      TabIndex        =   8
      Top             =   1080
      Width           =   4200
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
Private m_Modificado As Boolean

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
        cmbPuesto.AddItem rs!idPuesto & " - " & rs!Nombre
        cmbPuesto.ItemData(cmbPuesto.NewIndex) = CLng(rs!idPuesto)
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
    If m_Modificado Then
        If MsgBox("Descartar los cambios sin guardar?", vbYesNo + vbQuestion) <> vbYes Then
            Dim k As Long
            m_Cargando = True
            For k = 0 To cmbPuesto.ListCount - 1
                If cmbPuesto.ItemData(k) = m_IdCargado Then cmbPuesto.ListIndex = k: Exit For
            Next k
            m_Cargando = False
            Exit Sub
        End If
    End If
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
    lstHabilitados.Clear
    m_Modificado = False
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
    i = 0
    Do While Not rs.EOF
        ReDim Preserve m_Flatos(0 To i)
        ReDim Preserve m_Sucursales(0 To i)
        m_Flatos(i) = CLng(rs!flato)
        m_Sucursales(i) = CLng(rs!sucursal)
        sEtiqueta = "Sucursal " & Format$(m_Sucursales(i), "0000")
        If m_Flatos(i) = 0 Then
            sEtiqueta = sEtiqueta & " - Formal"
        ElseIf m_Flatos(i) = 1 Then
            sEtiqueta = sEtiqueta & " - Informal"
        Else
            sEtiqueta = sEtiqueta & " - Flato " & m_Flatos(i)
        End If
        If rs!habilitado = 1 Then
            lstHabilitados.AddItem sEtiqueta
            lstHabilitados.ItemData(lstHabilitados.NewIndex) = i
        Else
            lstComprobantes.AddItem sEtiqueta
            lstComprobantes.ItemData(lstComprobantes.NewIndex) = i
        End If
        i = i + 1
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
    lstHabilitados.Clear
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
    
    For i = 0 To lstHabilitados.ListCount - 1
            j = lstHabilitados.ItemData(i)
            conn.Execute "INSERT INTO dbo.PuestosVentaXComprobantes " & _
                         "(IdPuesto, Flato, Sucursal) VALUES (" & _
                         nIdPuesto & ", " & m_Flatos(j) & ", " & _
                         m_Sucursales(j) & ")", , adExecuteNoRecords
    Next
    conn.CommitTrans
    bTrans = False
    conn.Close
    m_Modificado = False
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

Private Sub btnAgregar_Click()
    MoverSucursal lstComprobantes, lstHabilitados
End Sub

Private Sub btnQuitar_Click()
    MoverSucursal lstHabilitados, lstComprobantes
End Sub

Private Sub MoverSucursal(ByVal origen As ListBox, ByVal destino As ListBox)
    Dim i As Long
    If Not m_CargaValida Then Exit Sub
    i = origen.ListIndex
    If i < 0 Then Exit Sub
    destino.AddItem origen.List(i)
    destino.ItemData(destino.NewIndex) = origen.ItemData(i)
    origen.RemoveItem i
    m_Modificado = True
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If m_Modificado Then
        If MsgBox("Salir sin guardar los cambios?", vbYesNo + vbQuestion) <> vbYes Then Cancel = 1
    End If
End Sub
