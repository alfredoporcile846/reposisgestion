VERSION 5.00
Begin VB.Form frmPuestosComprobantes 
   Caption         =   "Comprobantes por Puesto"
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
      Picture         =   "frmPuestosComprobantes.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   4440
      Width           =   870
   End
   Begin VB.CommandButton btnGuardar 
      Caption         =   "Guardar"
      Height          =   600
      Left            =   6240
      Picture         =   "frmPuestosComprobantes.frx":014A
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   4440
      Width           =   870
   End
   Begin VB.ComboBox cmbPuesto 
      Height          =   315
      Left            =   240
      TabIndex        =   1
      Text            =   "cmbPuesto"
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
      Caption         =   "Comprobantes habilitados:"
      Height          =   195
      Left            =   240
      TabIndex        =   5
      Top             =   1080
      Width           =   1860
   End
   Begin VB.Label lblAyuda 
      Caption         =   "Marque los comprobantes que este puesto puede emitir (series de la tabla Nrofact)."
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

' =============================================================
' frmPuestosComprobantes (20261110)
' Vinculacion puesto -> comprobantes que puede emitir
' (tabla PuestosVentaXComprobantes: IdPuesto + Tipo + Flato,
' una fila por cada serie de Nrofact que queda habilitada).
' Flato 0 = comprobante formal, Flato 1 = informal.
' =============================================================

Private m_Tipos() As Long
Private m_Flatos() As Long
Private m_Cant As Long
Private lCargando As Boolean

Private Sub Form_Load()
Dim rs As New ADODB.Recordset
Dim conn As ADODB.Connection

    Set conn = New ADODB.Connection
    conn.ConnectionString = Connect
    conn.Open

    rs.Open " SELECT IdPuesto, Nombre FROM PuestosVenta ORDER BY IdPuesto ", conn, adOpenStatic, adLockReadOnly
    cmbPuesto.Clear
    Do While Not rs.EOF
        cmbPuesto.AddItem rs!idPuesto & " - " & rs!Nombre & ""
        rs.MoveNext
    Loop
    rs.Close
    conn.Close

    If cmbPuesto.ListCount > 0 Then cmbPuesto.ListIndex = 0

    Call PieDeFormulario(Me)

End Sub

Private Sub cmbPuesto_Click()
    If cmbPuesto.ListIndex < 0 Then Exit Sub
    Call CargarComprobantes
End Sub

Private Sub CargarComprobantes()
Dim rs As New ADODB.Recordset
Dim conn As ADODB.Connection
Dim nIdPuesto As Long
Dim nDesp As Long
Dim sEtiqueta As String

    nIdPuesto = Val(Left$(cmbPuesto.Text, InStr(cmbPuesto.Text, " - ") - 1))

    lstComprobantes.Clear
    m_Cant = 0
    ReDim m_Tipos(1 To 100)
    ReDim m_Flatos(1 To 100)

    Set conn = New ADODB.Connection
    conn.ConnectionString = Connect
    conn.Open

    ' series de Nrofact (Tipo + Flato)
    rs.Open " SELECT Tipo, Sucursal, Compbte, Flato FROM Nrofact ORDER BY Tipo, Flato ", conn, adOpenStatic, adLockReadOnly
    Do While Not rs.EOF
        m_Cant = m_Cant + 1
        If m_Cant > UBound(m_Tipos) Then
            ReDim Preserve m_Tipos(1 To UBound(m_Tipos) + 50)
            ReDim Preserve m_Flatos(1 To UBound(m_Flatos) + 50)
        End If
        m_Tipos(m_Cant) = rs!tipo
        m_Flatos(m_Cant) = rs!flato

        sEtiqueta = rs!Compbte & " - Tipo " & rs!tipo & " - Sucursal " & rs!sucursal
        If Val(rs!flato & "") = 1 Then
            sEtiqueta = sEtiqueta & " (informal)"
        Else
            sEtiqueta = sEtiqueta & " (formal)"
        End If
        lstComprobantes.AddItem sEtiqueta
        lstComprobantes.ItemData(lstComprobantes.NewIndex) = m_Cant
        rs.MoveNext
    Loop
    rs.Close

    ' marcadas para este puesto
    rs.Open " SELECT Tipo, Flato FROM PuestosVentaXComprobantes WHERE IdPuesto = " & nIdPuesto, conn, adOpenStatic, adLockReadOnly
    lCargando = True
    Do While Not rs.EOF
        For nDesp = 0 To lstComprobantes.ListCount - 1
            'If m_Tipos(lstComprobantes.ItemData(nDesp)) = rs!tipo And m_Flatos(lstComprobantes.ItemData(nDesp)) = rs!flato Then
                lstComprobantes.Selected(nDesp) = True
                Exit For
            End If
        Next
        rs.MoveNext
    Loop
    rs.Close
    lCargando = False

    conn.Close

End Sub

Private Sub btnGuardar_Click()
Dim conn As ADODB.Connection
Dim nIdPuesto As Long
Dim nDesp As Long
Dim nMarcadas As Long

    If cmbPuesto.ListIndex < 0 Then
        MsgBox "Seleccione el puesto.", vbExclamation, "ATENCION"
        Exit Sub
    End If

    nIdPuesto = Val(Left$(cmbPuesto.Text, InStr(cmbPuesto.Text, " - ") - 1))

    nMarcadas = 0
    For nDesp = 0 To lstComprobantes.ListCount - 1
        If lstComprobantes.Selected(nDesp) Then nMarcadas = nMarcadas + 1
    Next

    If nMarcadas = 0 Then
        If MsgBox("No hay comprobantes marcados: el puesto no podra emitir ningun comprobante. Continua?", vbYesNo + vbQuestion, "ATENCION") = vbNo Then
            Exit Sub
        End If
    End If

    Set conn = New ADODB.Connection
    conn.ConnectionString = Connect
    conn.Open

    conn.Execute " DELETE FROM PuestosVentaXComprobantes WHERE IdPuesto = " & nIdPuesto

    For nDesp = 0 To lstComprobantes.ListCount - 1
        If lstComprobantes.Selected(nDesp) Then
            conn.Execute " INSERT INTO PuestosVentaXComprobantes (IdPuesto, Tipo, Flato) VALUES (" & nIdPuesto & ", " & m_Tipos(lstComprobantes.ItemData(nDesp)) & ", " & m_Flatos(lstComprobantes.ItemData(nDesp)) & ")"
        End If
    Next

    conn.Close

    MsgBox "Vinculacion guardada para el puesto " & cmbPuesto.Text & ".", vbInformation, "ATENCION"

End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub lstComprobantes_Click()

End Sub
