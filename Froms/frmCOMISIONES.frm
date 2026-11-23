VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmCOMISIONES 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Comisiones"
   ClientHeight    =   5280
   ClientLeft      =   2640
   ClientTop       =   2970
   ClientWidth     =   8220
   Icon            =   "frmCOMISIONES.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5280
   ScaleWidth      =   8220
   Begin VB.CommandButton Command4 
      Caption         =   "&Quitar clientes"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   2760
      TabIndex        =   9
      Top             =   4920
      Width           =   1815
   End
   Begin VB.CommandButton Command3 
      Caption         =   "&Agregar clientes"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   960
      TabIndex        =   8
      Top             =   4920
      Width           =   1815
   End
   Begin VB.CommandButton Command2 
      Caption         =   "&Guardar cambios"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   4560
      TabIndex        =   7
      Top             =   4920
      Width           =   1815
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Salir"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   6360
      TabIndex        =   6
      Top             =   4920
      Width           =   1815
   End
   Begin MSFlexGridLib.MSFlexGrid MSFlexGrid1 
      Height          =   4095
      Left            =   120
      TabIndex        =   5
      Top             =   840
      Width           =   8055
      _ExtentX        =   14208
      _ExtentY        =   7223
      _Version        =   393216
   End
   Begin VB.CommandButton btnaddcliente 
      Caption         =   "...."
      Height          =   315
      Left            =   5040
      TabIndex        =   3
      Top             =   480
      Width           =   375
   End
   Begin VB.CommandButton btnquitarnombre 
      Height          =   315
      Left            =   5400
      Picture         =   "frmCOMISIONES.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   480
      Width           =   375
   End
   Begin VB.TextBox txtcodprov 
      Alignment       =   1  'Right Justify
      Height          =   315
      Left            =   120
      Locked          =   -1  'True
      TabIndex        =   1
      Top             =   480
      Width           =   975
   End
   Begin VB.TextBox txtBusNombre 
      Height          =   315
      Left            =   1080
      Locked          =   -1  'True
      TabIndex        =   0
      Top             =   480
      Width           =   3975
   End
   Begin VB.Label Label21 
      BackStyle       =   0  'Transparent
      Caption         =   "Vendedor:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   120
      TabIndex        =   4
      Top             =   120
      Width           =   1335
   End
End
Attribute VB_Name = "frmCOMISIONES"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Dim conn As New ADODB.Connection




Private Sub btnaddcliente_Click()


OPBusqueda = "VENXCLIECOMI"
frmABMVENDEDORES.Show vbModal
OPBusqueda = ""

If IsNumeric(Me.txtcodprov.Text) Then
    Call cargaclie
End If


End Sub


Private Sub btnquitarnombre_Click()
    txtcodprov.Text = ""
    txtBusNombre.Text = ""
    Call InitGrid
End Sub

Private Sub Command1_Click()

Unload Me


End Sub

Private Sub Command2_Click()

Dim i As Integer
Dim sql  As String

If MsgBox("¿Confirma actualizar datos?", vbYesNo + vbQuestion, kATENCION) = vbYes Then
    For i = 1 To Me.MSFlexGrid1.Rows - 1
        
        sql = " UPDATE Clientes SET Clientes.COMISION =  " & CDbl(Me.MSFlexGrid1.TextMatrix(i, 3)) & " " & _
              " WHERE (((Clientes.id)=  " & CLng(Me.MSFlexGrid1.TextMatrix(i, 0)) & "))"
        
        conn.Execute sql
    
    Next i

    
    MsgBox "Datos actualizados, correctamente", vbInformation, "Sistema"
    
    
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



Call CenterWin(Me)


Call InitGrid








    Call PieDeFormulario(Me)
End Sub

Private Sub Form_Unload(Cancel As Integer)

    On Error Resume Next
    conn.Close

End Sub













Private Sub InitGrid()
Dim nDesp As Long

    With Me.MSFlexGrid1
        .Clear
        .Cols = 7
        .Rows = 1
        
        .TextMatrix(0, 0) = ""
        .TextMatrix(0, 1) = "Código"
        .TextMatrix(0, 2) = "Nombre"
        .TextMatrix(0, 3) = "Comision"
        .TextMatrix(0, 4) = "Unitario"
        .TextMatrix(0, 5) = "Sub Total"
        .TextMatrix(0, 6) = "IdLinea"
        
        .ColWidth(0) = 0
        .ColWidth(1) = 1000
        .ColWidth(2) = 4500
        .ColWidth(3) = 1200
        .ColWidth(4) = 0
        .ColWidth(5) = 0
        .ColWidth(6) = 0
        
        'For nDesp = 1 To .Rows - 1
        '    .TextMatrix(nDesp, 0) = nDesp
        'Next
         
        .ColAlignment(3) = 7
         
    End With
End Sub











Private Function cargaclie()
    Dim sql As String
    Dim rs As New ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    sql = " SELECT Clientes.id, Clientes.CodCli, Clientes.RazonSoc, Clientes.Vendedor, Clientes.COMISION, Clientes.Activo " & _
          " From clientes Where (((clientes.Vendedor) =  " & CLng(Me.txtcodprov.Text) & " ) And ((clientes.Activo) = True)) " & _
          " ORDER BY Clientes.RazonSoc "
    
    rs.Open sql, conn, adLockOptimistic
    If (rs.BOF And rs.EOF) = False Then
        rs.MoveFirst
        Do While Not rs.EOF
            With Me.MSFlexGrid1
                .AddItem "" & vbTab & ""
                .TextMatrix(.Rows - 1, 0) = rs!id
                .TextMatrix(.Rows - 1, 1) = rs!CodCli
                .TextMatrix(.Rows - 1, 2) = rs!RazonSoc
                .TextMatrix(.Rows - 1, 3) = rs!COMISION
            End With
            rs.MoveNext
        Loop
    End If
    rs.Close
End Function





Private Sub MSFlexGrid1_DblClick()

frmINGCOMI.txtingcomi.Text = Me.MSFlexGrid1.TextMatrix(Me.MSFlexGrid1.RowSel, 3)
frmINGCOMI.Show vbModal


End Sub
