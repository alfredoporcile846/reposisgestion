VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmINSUMOSPORPRODUCTOS 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Insumos por Productos"
   ClientHeight    =   6345
   ClientLeft      =   2730
   ClientTop       =   2535
   ClientWidth     =   9570
   Icon            =   "frmINSUMOSPORPRODUCTOS.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6345
   ScaleWidth      =   9570
   Begin VB.Frame Frame3 
      Enabled         =   0   'False
      Height          =   3855
      Left            =   0
      TabIndex        =   11
      Top             =   1680
      Width           =   9495
      Begin VB.CommandButton btnAddsectores 
         BackColor       =   &H00C0C0C0&
         Caption         =   "&Agregar"
         Height          =   375
         Left            =   50
         Style           =   1  'Graphical
         TabIndex        =   13
         Top             =   3360
         Width           =   975
      End
      Begin VB.CommandButton btnQuitsectores 
         BackColor       =   &H00C0C0C0&
         Caption         =   "&Quitar"
         Height          =   375
         Left            =   1080
         Style           =   1  'Graphical
         TabIndex        =   12
         Top             =   3360
         Width           =   975
      End
      Begin MSFlexGridLib.MSFlexGrid Grid 
         Height          =   3255
         Left            =   50
         TabIndex        =   14
         Top             =   120
         Width           =   9375
         _ExtentX        =   16536
         _ExtentY        =   5741
         _Version        =   393216
      End
   End
   Begin VB.Frame Frame2 
      Height          =   765
      Left            =   0
      TabIndex        =   6
      Top             =   5520
      Width           =   9495
      Begin VB.CommandButton btnCancelar 
         Cancel          =   -1  'True
         Caption         =   "Cerrar"
         Height          =   600
         Left            =   8520
         Picture         =   "frmINSUMOSPORPRODUCTOS.frx":0442
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   120
         Width           =   870
      End
      Begin VB.CommandButton btnGuardar 
         Caption         =   "Guardar"
         Height          =   600
         Left            =   7560
         Picture         =   "frmINSUMOSPORPRODUCTOS.frx":058C
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   120
         Width           =   870
      End
      Begin VB.CommandButton btnAlta 
         Caption         =   "Nuevo"
         Height          =   600
         Left            =   6600
         Picture         =   "frmINSUMOSPORPRODUCTOS.frx":06D6
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   120
         Width           =   870
      End
      Begin VB.Label lblFlato 
         BackStyle       =   0  'Transparent
         Height          =   255
         Left            =   7200
         TabIndex        =   10
         Top             =   480
         Width           =   975
      End
   End
   Begin VB.Frame Frame1 
      Height          =   975
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9375
      Begin VB.CommandButton btnaddjuegos 
         Caption         =   "...."
         Height          =   315
         Left            =   6000
         TabIndex        =   1
         Top             =   480
         Width           =   375
      End
      Begin VB.Label LblIDProd 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   7080
         TabIndex        =   15
         Top             =   480
         Visible         =   0   'False
         Width           =   855
      End
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "Producto:"
         BeginProperty Font 
            Name            =   "Arial Black"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   375
         Left            =   120
         TabIndex        =   4
         Top             =   120
         Width           =   2415
      End
      Begin VB.Label lblCodprod 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   120
         TabIndex        =   3
         Top             =   480
         Width           =   1335
      End
      Begin VB.Label lbldesproductos 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1440
         TabIndex        =   2
         Top             =   480
         Width           =   4575
      End
   End
   Begin VB.Label Label1 
      BackColor       =   &H00C0FFFF&
      Caption         =   " Compuesto por los siguientes insumos:"
      Height          =   255
      Left            =   0
      TabIndex        =   5
      Top             =   1320
      Width           =   3255
   End
   Begin VB.Line Line1 
      BorderColor     =   &H0080FFFF&
      BorderWidth     =   2
      X1              =   9360
      X2              =   0
      Y1              =   1200
      Y2              =   1200
   End
End
Attribute VB_Name = "frmINSUMOSPORPRODUCTOS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Dim conn As New ADODB.Connection
Dim rs As New ADODB.Recordset
Dim lNew As Boolean


Dim lFirstActivate As Boolean


Dim vcodigo As Integer
Dim rutaimg As String

Dim modif As Boolean


Dim lInEdit As Boolean


Private Sub btnaddjuegos_Click()
    'frmABMFICHADEPRODUCTOS.Show vbModal
    frmBUSPRODUCTOS.Show vbModal
    If Me.lbldesproductos.Caption <> "" Then
        Me.Frame1.Enabled = False
        Me.Frame3.Enabled = True
        Call Cargarlist
    End If
    
        
        
End Sub

Private Sub btnAddsectores_Click()

frmBUSINSUMOS.Show vbModal



End Sub

Private Sub btnAlta_Click()
    ResetVars
    Call EnableEdit(True)
End Sub

Private Sub btnCancelar_Click()
    If lInEdit Then
        Call ConfGrid
        Call ResetVars
        Frame3.Enabled = False
        EnableEdit False
    Else
        conn.Close
        Unload Me
    End If
End Sub


Private Sub btnGuardar_Click()

Dim sMsg As String
    
    sMsg = ""
    
    'If Me.txtdescprovincia.Text = "" Then
    '    sMsg = sMsg & Chr(13) & "- Nombre del Banco "
    'End If
    
    
    
    
    If sMsg <> "" Then
        sMsg = "Faltan  datos " & sMsg
        MsgBox sMsg, vbInformation, "Atencion"
        Exit Sub
    
    Else
        Call GuardarRegistro
        Call ResetVars
        Call ConfGrid
        Call EnableEdit(False)
        
    

    
    End If

End Sub




Private Sub btnQuitsectores_Click()

Dim nD As Long
Dim nD2 As Long


        '.TextMatrix(0, 0) = ""
        '.TextMatrix(0, 1) = "" 'idproducto
        '.TextMatrix(0, 2) = "" 'idinsumo
        '.TextMatrix(0, 3) = "##"
        '.TextMatrix(0, 4) = "Cod. de Insumo"
        '.TextMatrix(0, 5) = "Descripción"
        '.TextMatrix(0, 6) = "Cant."
        '.TextMatrix(0, 7) = "Unidad"


If Grid.RowSel >= 1 Then
    
    For nD = 0 To Grid.Cols - 1
        Grid.TextMatrix(Grid.RowSel, nD) = ""
    Next
    
    For nD2 = 1 To Grid.Rows - 2
        If Grid.TextMatrix(nD2, 4) = "" Then
            If Grid.TextMatrix(nD2 + 1, 4) <> "" Then
                For nD = 0 To Grid.Cols - 1
                    Grid.TextMatrix(nD2, nD) = Grid.TextMatrix(nD2 + 1, nD)
                    Grid.TextMatrix(nD2 + 1, nD) = ""
                Next
            End If
        End If
    Next
    
    Grid.Rows = nD2
End If

For nD2 = 1 To Grid.Rows - 1
    Me.Grid.TextMatrix(nD2, 3) = nD2
Next nD2


End Sub

Private Sub Form_Load()


CenterWin Me
Set conn = New ADODB.Connection

conn.ConnectionString = Connect
conn.Open


Set rs = New ADODB.Recordset

'rs.Open Allprovincias, Conn, adOpenDynamic, adLockOptimistic
'Call Cargarlist

Call ConfGrid



EnableEdit False

    Call PieDeFormulario(Me)
End Sub



Private Sub Cargarlist()
    Dim Indice As Integer
    Dim RSlista As New ADODB.Recordset
    
    
    RSlista.Open " SELECT INSUMOSXPROD.Id, INSUMOSXPROD.IDProducto, INSUMOSXPROD.IDInsumo , INSUMOS.CODIGO, INSUMOS.DESC, INSUMOSXPROD.CANTIDAD, INSUMOS.UNIDADES, INSUMOS.Activo " & _
                 " FROM INSUMOS INNER JOIN INSUMOSXPROD ON INSUMOS.ID = INSUMOSXPROD.IDInsumo " & _
                 " WHERE  INSUMOSXPROD.IDProducto = " & Me.LblIDProd.Caption & "  AND  INSUMOS.Activo=True ", conn, adOpenDynamic, adLockOptimistic
    
    
    
        '.TextMatrix(0, 0) = ""
        '.TextMatrix(0, 1) = "" 'idproducto
        '.TextMatrix(0, 2) = "" 'idinsumo
        '.TextMatrix(0, 3) = "##"
        '.TextMatrix(0, 4) = "Cod. de Insumo"
        '.TextMatrix(0, 5) = "Descripción"
        '.TextMatrix(0, 6) = "Cantidad"
        '.TextMatrix(0, 7) = "Unidad"

    
    
    
    
    If (RSlista.BOF And RSlista.EOF) = False Then
        RSlista.MoveFirst
        Do While Not RSlista.EOF
            Me.Grid.AddItem "" & vbTab & ""
            Me.Grid.TextMatrix(Me.Grid.Rows - 1, 0) = ""
            Me.Grid.TextMatrix(Me.Grid.Rows - 1, 1) = RSlista.Fields("IDProducto").Value
            Me.Grid.TextMatrix(Me.Grid.Rows - 1, 2) = RSlista.Fields("IDInsumo").Value
            Me.Grid.TextMatrix(Me.Grid.Rows - 1, 3) = Me.Grid.Rows - 1
            Me.Grid.TextMatrix(Me.Grid.Rows - 1, 4) = RSlista.Fields("CODIGO").Value
            Me.Grid.TextMatrix(Me.Grid.Rows - 1, 5) = RSlista.Fields("DESC").Value
            Me.Grid.TextMatrix(Me.Grid.Rows - 1, 6) = RSlista.Fields("CANTIDAD").Value
            Me.Grid.TextMatrix(Me.Grid.Rows - 1, 7) = RSlista.Fields("UNIDADES").Value
            RSlista.MoveNext
            
        Loop
    End If
       

End Sub










Function EnableEdit(lEdit As Boolean)
    lInEdit = lEdit
    
    
    
    Frame1.Enabled = lEdit
    
    
    
    
    btnAlta.Enabled = Not lEdit
    
    btnguardar.Enabled = lEdit
    
    btnCancelar.Caption = IIf(lEdit, "Cancelar", "Cerrar")


End Function


Private Sub ResetVars()

Me.lblCodprod.Caption = ""
Me.lbldesproductos.Caption = ""
Me.LblIDProd.Caption = ""

End Sub



Private Sub GuardarRegistro()

    Dim sSql As String
    Dim i As Integer
    
    sSql = " Delete INSUMOSXPROD.Id, INSUMOSXPROD.IDProducto, INSUMOSXPROD.IDInsumo, INSUMOSXPROD.CANTIDAD, INSUMOSXPROD.CANT2, INSUMOSXPROD.Existencia " & _
           " From INSUMOSXPROD WHERE  INSUMOSXPROD.IDProducto = " & LblIDProd.Caption

    conn.Execute sSql
    
    sSql = " SELECT *  FROM INSUMOSXPROD "
    rs.Open sSql, conn, adOpenDynamic, adLockOptimistic
    For i = 1 To Me.Grid.Rows - 1
        rs.AddNew
            rs.Fields("IDProducto").Value = Me.LblIDProd.Caption
            rs.Fields("IDInsumo").Value = Me.Grid.TextMatrix(i, 2)
            rs.Fields("CANTIDAD").Value = Me.Grid.TextMatrix(i, 6)
            rs.Fields("CANT2").Value = 0
            rs.Fields("Existencia").Value = 0
        rs.Update
    Next i
    rs.Close
    
    
    

End Sub








Private Function ConfGrid()

Dim s As Integer

    With Grid
        .Clear
        .Cols = 8
        .Rows = 1
        
        .TextMatrix(0, 0) = ""
        .TextMatrix(0, 1) = "" 'idproducto
        .TextMatrix(0, 2) = "" 'idinsumo
        .TextMatrix(0, 3) = "##"
        .TextMatrix(0, 4) = "Cod. de Insumo"
        .TextMatrix(0, 5) = "Descripción"
        .TextMatrix(0, 6) = "Cant."
        .TextMatrix(0, 7) = "Unidad"
        
        .ColWidth(0) = 0
        .ColWidth(1) = 0
        .ColWidth(2) = 0
        .ColWidth(3) = 400
        .ColWidth(4) = 1500
        .ColWidth(5) = 5000
        .ColWidth(6) = 600
        .ColWidth(7) = 1000
        
        For s = 0 To 7
            .Row = 0
            .Col = s
            .CellFontBold = True
            .CellBackColor = vbCyan
        Next s

        
        .ColAlignment(4) = 1
        
        
        
    End With
End Function







