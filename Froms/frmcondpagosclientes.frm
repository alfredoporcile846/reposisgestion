VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmcondpagosclientes 
   Caption         =   "Form1"
   ClientHeight    =   8115
   ClientLeft      =   2085
   ClientTop       =   2505
   ClientWidth     =   8985
   LinkTopic       =   "Form1"
   ScaleHeight     =   8115
   ScaleWidth      =   8985
   Begin VB.Frame Frameterceros 
      Height          =   3615
      Left            =   240
      TabIndex        =   0
      Top             =   0
      Width           =   7215
      Begin MSComctlLib.ListView ListView1 
         Height          =   2535
         Left            =   360
         TabIndex        =   1
         Top             =   240
         Width           =   3975
         _ExtentX        =   7011
         _ExtentY        =   4471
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
Attribute VB_Name = "frmcondpagosclientes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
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
        .ColumnHeaders.Add , , "", 0
        .ColumnHeaders.Add , , "ID", 0
        .ColumnHeaders.Add , , "Codigo", 1400
        .ColumnHeaders.Add , , "Descripcion", 1400 ', lvwColumnLeft
        
        '.ColumnHeaders.Add , , "Nro.", 1800 ', lvwColumnLeft
        '.ColumnHeaders.Add , , "Banco", 1800 ', lvwColumnLeft
        '.ColumnHeaders.Add , , "Importe", 1200, lvwColumnRight
    



End With

End Sub




