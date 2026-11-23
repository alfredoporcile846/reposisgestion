VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form FormCLIXDIASVEND 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Clientes por vendedor por dia"
   ClientHeight    =   7950
   ClientLeft      =   4080
   ClientTop       =   2235
   ClientWidth     =   9180
   Icon            =   "FormCLIXDIASVEND.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7950
   ScaleWidth      =   9180
   Begin VB.CommandButton Command1 
      Caption         =   "..."
      Height          =   315
      Left            =   4680
      TabIndex        =   16
      Top             =   6720
      Width           =   375
   End
   Begin VB.Frame Frame2 
      Height          =   735
      Left            =   0
      TabIndex        =   12
      Top             =   7080
      Width           =   9135
      Begin VB.CommandButton btnAlta 
         Caption         =   "&Nuevo"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   600
         Left            =   5520
         Picture         =   "FormCLIXDIASVEND.frx":0442
         Style           =   1  'Graphical
         TabIndex        =   15
         Top             =   120
         Width           =   1170
      End
      Begin VB.CommandButton btnquit 
         Cancel          =   -1  'True
         Caption         =   "Cerrar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   600
         Left            =   7890
         Picture         =   "FormCLIXDIASVEND.frx":09CC
         Style           =   1  'Graphical
         TabIndex        =   14
         Top             =   120
         Width           =   1170
      End
      Begin VB.CommandButton btnguardar 
         Caption         =   "Guardar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   600
         Left            =   6720
         Picture         =   "FormCLIXDIASVEND.frx":0B16
         Style           =   1  'Graphical
         TabIndex        =   13
         Top             =   120
         Width           =   1170
      End
   End
   Begin VB.CommandButton Command5 
      Caption         =   "Quitar"
      Height          =   495
      Left            =   1200
      TabIndex        =   11
      Top             =   6600
      Width           =   1215
   End
   Begin VB.CommandButton Command4 
      Caption         =   "&Agregar"
      Height          =   495
      Left            =   0
      TabIndex        =   10
      Top             =   6600
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Height          =   1335
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   9135
      Begin VB.CommandButton Command3 
         Caption         =   "Mostrar"
         Height          =   735
         Left            =   7800
         TabIndex        =   9
         Top             =   360
         Width           =   1095
      End
      Begin VB.CommandButton Command2 
         Height          =   315
         Left            =   840
         Picture         =   "FormCLIXDIASVEND.frx":10A0
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   840
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.CommandButton btnquitarvendedor 
         Height          =   315
         Left            =   1200
         Picture         =   "FormCLIXDIASVEND.frx":162A
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   840
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.CommandButton btnaddvendedor 
         Caption         =   "..."
         Height          =   315
         Left            =   4200
         TabIndex        =   2
         Top             =   360
         Width           =   375
      End
      Begin VB.Label Label11 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Vendedor:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   120
         TabIndex        =   8
         Top             =   120
         Width           =   1095
      End
      Begin VB.Label lbliddia 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   120
         TabIndex        =   7
         Top             =   840
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.Label lblvendedornombre 
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   720
         TabIndex        =   5
         Top             =   360
         Width           =   3495
      End
      Begin VB.Label lblvendedor 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   120
         TabIndex        =   4
         Top             =   360
         Width           =   615
      End
   End
   Begin MSFlexGridLib.MSFlexGrid gridDetalle 
      Height          =   4935
      Left            =   0
      TabIndex        =   0
      Top             =   1560
      Width           =   9135
      _ExtentX        =   16113
      _ExtentY        =   8705
      _Version        =   393216
      Rows            =   37
      Cols            =   25
      FixedCols       =   2
      RowHeightMin    =   315
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label lbldianombre 
      BackColor       =   &H00C0E0FF&
      BorderStyle     =   1  'Fixed Single
      Height          =   315
      Left            =   2760
      TabIndex        =   18
      Top             =   6720
      Width           =   1935
   End
   Begin VB.Label Label3 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      Caption         =   "Dia"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   2760
      TabIndex        =   17
      Top             =   6480
      Width           =   375
   End
End
Attribute VB_Name = "FormCLIXDIASVEND"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Dim Msg As String
Dim lInEdit As Boolean

Dim modif As Boolean
Dim idcomprobante As Long

Dim conn As New ADODB.Connection
Const fmtNro = "####,##0.00"











Private Sub btnaddvendedor_Click()



OPIMPRIMIR = "vdorxctexdia"
frmBUS_Vendedores.Show vbModal
OPIMPRIMIR = ""




End Sub

Private Sub btnAlta_Click()


Call LimpioPantalla

modif = False

Call EnableEdit(True)



End Sub

Private Sub btnquit_Click()


If lInEdit Then
    Call LimpioPantalla
    Call InitGrid
    
    EnableEdit False
    
    'fccliente = False
    
    'SSTab1.Tab = 0
    'btnAlta.SetFocus


    
Else
    OPIMPRIMIR = ""
    Unload Me
End If




End Sub

Private Sub Command1_Click()



OPIMPRIMIR = "diasvdoxctexdia"
frmBUS_Dias.Show vbModal
OPIMPRIMIR = ""


End Sub

Private Sub Command3_Click()



Me.Frame1.Enabled = False




End Sub

Private Sub Form_Load()









Call CenterWin(Me)




If Principal.lblflato.BorderStyle = 0 Then
    
    Me.BackColor = &H8000000F
    
    conn.ConnectionString = Connect
Else
    Me.BackColor = &H80&
    
    conn.ConnectionString = ConnectPRUEBA
End If


conn.Open


'Call LimpioPantalla


'Call EnableEdit(False)



Call InitGrid












    Call PieDeFormulario(Me)
End Sub

Private Sub Form_Unload(Cancel As Integer)

    On Error Resume Next
    conn.Close


End Sub




Private Sub InitGrid()
    Dim nDesp As Long
    Dim s As Integer
    
    With gridDetalle
        .Clear
        .Cols = 18
        .Rows = 30
        .Font.Size = 8
        
        .TextMatrix(0, 0) = ""
        .TextMatrix(0, 1) = "Fila"
        .TextMatrix(0, 2) = "Código"
        .TextMatrix(0, 3) = "Nombre"
        .TextMatrix(0, 4) = "Dia"
        .TextMatrix(0, 5) = "Cant"
        
        .TextMatrix(0, 6) = ""
        .TextMatrix(0, 7) = ""
        .TextMatrix(0, 8) = ""
        .TextMatrix(0, 9) = ""
        .TextMatrix(0, 10) = ""
        .TextMatrix(0, 11) = ""
        .TextMatrix(0, 12) = ""
        .TextMatrix(0, 13) = ""
        .TextMatrix(0, 14) = ""
        .TextMatrix(0, 15) = ""
        .TextMatrix(0, 16) = ""
        .TextMatrix(0, 17) = ""
        
        .ColWidth(0) = 0
        .ColWidth(1) = 400
        .ColWidth(2) = 800
        .ColWidth(3) = 3500
        .ColWidth(4) = 1300
        .ColWidth(5) = 0
        .ColWidth(6) = 0
        .ColWidth(7) = 0
        .ColWidth(8) = 0
        .ColWidth(9) = 0
        .ColWidth(10) = 0
        .ColWidth(11) = 0
        .ColWidth(12) = 0
        .ColWidth(13) = 0
        .ColWidth(14) = 0
        .ColWidth(15) = 0
        .ColWidth(16) = 0
        .ColWidth(17) = 0
        
        
        
        
        '.ColAlignment(11) = 1
        '.ColAlignment(12) = 1
        '.ColAlignment(13) = 1
        '.ColAlignment(14) = 1
        '.ColAlignment(15) = 1
        '.ColAlignment(16) = 7
        '.ColAlignment(17) = 7
        
        For s = 0 To 17
            .Row = 0
            .Col = s
            .CellFontBold = True
            .CellBackColor = vbCyan
        Next s

        
    
    
    
    End With
End Sub

Private Sub LimpioPantalla()


lblvendedor.Caption = ""
lblvendedornombre.Caption = ""
lbldianombre.Caption = ""
lbliddia.Caption = ""
Call ClearGrid




End Sub











Private Sub EnableEdit(lEdit As Boolean)
    lInEdit = lEdit
    
    
    
    Frame1.Enabled = lEdit
    gridDetalle.Enabled = lEdit
    
    
    
    
    
    
    Command1.Enabled = lEdit
    Command3.Enabled = lEdit
    
    
    
    
    
    
    btnAlta.Enabled = Not lEdit
    btnGuardar.Enabled = lEdit
    btnquit.Caption = IIf(lEdit, "Cancelar", "Salir")
    
    
    
    
    
    
    
    If lEdit = True Then
        'ComboCli.SetFocus
    End If


End Sub















Private Sub ClearGrid()
Dim x As Long
Dim y As Long

    With gridDetalle
        For x = 1 To .Cols - 1
            For y = 1 To .Rows - 1
                .TextMatrix(y, x) = ""
            Next
        Next
    End With
    
End Sub







