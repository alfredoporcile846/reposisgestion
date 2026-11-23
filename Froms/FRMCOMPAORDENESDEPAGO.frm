VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form FRMCOMPAORDENESDEPAGO 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Comprobantes a pagar"
   ClientHeight    =   4320
   ClientLeft      =   3615
   ClientTop       =   3210
   ClientWidth     =   7530
   Icon            =   "FRMCOMPAORDENESDEPAGO.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4320
   ScaleWidth      =   7530
   Begin VB.CommandButton btnaceptar 
      Caption         =   "&Aceptar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   5040
      TabIndex        =   3
      Top             =   3720
      Width           =   1215
   End
   Begin VB.CommandButton btncancelar 
      Caption         =   "&Finalizar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   6240
      TabIndex        =   2
      Top             =   3720
      Width           =   1215
   End
   Begin VB.Frame Frameterceros 
      Height          =   3615
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   7455
      Begin MSComctlLib.ListView ListView1 
         Height          =   3255
         Left            =   0
         TabIndex        =   1
         Top             =   120
         Width           =   7335
         _ExtentX        =   12938
         _ExtentY        =   5741
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         FullRowSelect   =   -1  'True
         GridLines       =   -1  'True
         _Version        =   393217
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         BorderStyle     =   1
         Appearance      =   1
         NumItems        =   0
      End
   End
End
Attribute VB_Name = "FRMCOMPAORDENESDEPAGO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim filascheques As Integer
Dim Conn As New ADODB.Connection

Const fmtNro = "######0.00"










Private Sub Form_Load()

If Principal.lblflato.BorderStyle = 0 Then
    Me.BackColor = &H8000000F
    Conn.ConnectionString = Connect
Else
    Me.BackColor = &H80&
    Conn.ConnectionString = ConnectPRUEBA
End If

Conn.Open

Call CenterWin(Me)

Call configgrid




    Call PieDeFormulario(Me)
End Sub















Private Sub configgrid()

With ListView1
        ' El tipo de Listview que queremos es del tipo "reporte"
        .View = lvwReport
        ' Que muestre las líneas de separación entre datos
        .GridLines = True
        ' Que no se puedan modificar los datos del listview
        .LabelEdit = lvwManual
        ' Añadimos las cabeceras
        
        .Font.Size = 10
        
        .ColumnHeaders.Add , , "", 0
        .ColumnHeaders.Add , , "ID", 0
        .ColumnHeaders.Add , , "Fecha", 1400
        .ColumnHeaders.Add , , "Tipo Comp. ", 1400 ', lvwColumnLeft
        .ColumnHeaders.Add , , "Nro.", 2000 ', lvwColumnLeft
        .ColumnHeaders.Add , , "Importe", 1500, lvwColumnRight   ', lvwColumnLeft
        '.ColumnHeaders.Add , , "Importe", 1200, lvwColumnRight
    
    End With

End Sub


Private Sub Detalleimputable()



End Sub

















Private Sub Form_Unload(Cancel As Integer)

    On Error Resume Next
    Conn.Close


End Sub
