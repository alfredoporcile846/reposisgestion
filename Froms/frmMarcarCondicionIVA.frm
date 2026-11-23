VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmMarcarCondicionIVA 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "  Seleccionar condiccion de IVA"
   ClientHeight    =   3630
   ClientLeft      =   4890
   ClientTop       =   3750
   ClientWidth     =   6150
   Icon            =   "frmMarcarCondicionIVA.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3630
   ScaleWidth      =   6150
   Begin VB.Frame Frame3 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3615
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   6135
      Begin VB.CommandButton Command6 
         Caption         =   "Quitar marcas"
         Height          =   735
         Left            =   5160
         TabIndex        =   3
         Top             =   960
         Width           =   850
      End
      Begin VB.CommandButton Command5 
         Caption         =   "Marca todos"
         Height          =   735
         Left            =   5160
         TabIndex        =   2
         Top             =   240
         Width           =   850
      End
      Begin VB.CommandButton Btnsalir 
         Cancel          =   -1  'True
         Caption         =   "salir"
         Height          =   855
         Left            =   5160
         Picture         =   "frmMarcarCondicionIVA.frx":0442
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   2280
         Width           =   850
      End
      Begin MSComctlLib.ListView Listcompbte 
         Height          =   2895
         Left            =   120
         TabIndex        =   4
         Top             =   240
         Width           =   4935
         _ExtentX        =   8705
         _ExtentY        =   5106
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         Checkboxes      =   -1  'True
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
   Begin VB.Label lbldestinofrom 
      BorderStyle     =   1  'Fixed Single
      Height          =   255
      Left            =   9840
      TabIndex        =   6
      Top             =   960
      Width           =   1695
   End
   Begin VB.Label lbldetallee 
      BorderStyle     =   1  'Fixed Single
      Height          =   255
      Left            =   9840
      TabIndex        =   5
      Top             =   1320
      Width           =   2265
   End
End
Attribute VB_Name = "frmMarcarCondicionIVA"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Option Explicit




Dim lFirstActivate As Boolean


Dim f As String
Dim i As Integer





Private Sub BtnSalir_Click()



'.lbldestinofrom.Caption = "LISTClientes"
    'frmLISTADOClientesPropeg



If Me.lbldestinofrom.Caption = "LISTClientes" Then
    
    With frmLISTADOClientesPropeg
        
        If Me.lbldetallee.Caption <> "" Then
            .lblfiltroIVA.Caption = "((IVA) In (" & Me.lbldetallee.Caption & "))"
        Else
            .lblfiltroIVA.Caption = ""
        End If
        
    
    End With



ElseIf lbldestinofrom.Caption = "LISTProv" Then
    With frmLISTADOProveepropeg
        
        If Me.lbldetallee.Caption <> "" Then
            .lblfiltroIVA.Caption = "((IVA) In (" & Me.lbldetallee.Caption & "))"
        Else
            .lblfiltroIVA.Caption = ""
        End If
        
    
    End With





ElseIf Me.lbldestinofrom.Caption = "LIST_Empresas" Then
    
    'With frmLISTADOEmpresasMAC
    '    .lblfiltroIVA.Caption = "((Empresas.IVA) In (" & Me.lbldetallee.Caption & "))"
    'End With

End If



Me.Visible = False

End Sub

Private Sub Command5_Click()

For i = 1 To Me.Listcompbte.ListItems.Count
    Me.Listcompbte.ListItems(i).Checked = True
    
Next i


Call sumosaldogriil



End Sub

Private Sub Command6_Click()

For i = 1 To Me.Listcompbte.ListItems.Count
    Me.Listcompbte.ListItems(i).Checked = False
    
Next i


Call sumosaldogriil



End Sub

Private Sub Form_Load()

Call CenterWin(Me)
lFirstActivate = True

Call ConfListcompbte
Call Cargarlist
    
    
For i = 1 To Me.Listcompbte.ListItems.Count
    Me.Listcompbte.ListItems(i).Checked = True
    
Next i


Call sumosaldogriil



    Call PieDeFormulario(Me)
End Sub














Private Sub ConfListcompbte()

    With Me.Listcompbte
        
        
        
        
        
        '.ListItems.Clear
        
        
        ' El tipo de Listview que queremos es del tipo "reporte"
        .View = lvwReport
        ' Que muestre las líneas de separación entre datos
        .Gridlines = True
        ' Que no se puedan modificar los datos del listview
        .LabelEdit = lvwManual
        ' Añadimos las cabeceras
        .ColumnHeaders.Add , , "", 400
        .ColumnHeaders.Add , , "ID", 0
        .ColumnHeaders.Add , , "Descripcion", 3000, lvwColumnLeft
        
        '.ColumnHeaders.Add , , "Tipo", 800, lvwColumnLeft
        '.ColumnHeaders.Add , , "Nro", 1500, lvwColumnLeft
        '.ColumnHeaders.Add , , "Nombre", 2400, lvwColumnLeft
        '.ColumnHeaders.Add , , "IVA", 1200, lvwColumnLeft
        '.ColumnHeaders.Add , , "CUIT", 1400, lvwColumnLeft
        '.ColumnHeaders.Add , , "Importe", 1200, lvwColumnRight
        '.ColumnHeaders.Add , , "CAE", 1500, lvwColumnLeft
        '.ColumnHeaders.Add , , "Nro_FE ", 1200, lvwColumnLeft
        '.ColumnHeaders.Add , , "Vto_CAE", 1000, lvwColumnLeft
        '.ColumnHeaders.Add , , "", 500, lvwColumnLeft
        '.ColumnHeaders.Add , , "", 0, lvwColumnLeft
        
    End With

End Sub


Private Sub Form_Unload(Cancel As Integer)

    'On Error Resume Next
    'conn.Close
    


End Sub



Private Sub Cargarlist()
    
Dim indice As Integer

Dim condicionx(6) As String


condicionx(0) = "0 - Consumidor final"
condicionx(1) = "1 - Inscripto"
condicionx(2) = "2 - No Inscripto"
condicionx(3) = "3 - Exento"
condicionx(4) = "4 - Resp. Monotributo"
condicionx(5) = "5 - Liberado"
condicionx(6) = "0"


indice = 0



Listcompbte.ListItems.Clear
        
For indice = 0 To 6
    
    Listcompbte.ListItems.Add , , ""
    
    Listcompbte.ListItems(indice + 1).SubItems(1) = ""
    Listcompbte.ListItems(indice + 1).SubItems(2) = condicionx(indice)

Next indice

Listcompbte.Refresh


End Sub

Private Sub sumosaldogriil()



Me.lbldetallee.Caption = ""

For i = 1 To Me.Listcompbte.ListItems.Count
    If Me.Listcompbte.ListItems(i).Checked = True Then
       Me.lbldetallee.Caption = Me.lbldetallee.Caption & "'" & Me.Listcompbte.ListItems(i).SubItems(2) & "'" & ","
    End If
Next i



End Sub





Private Sub Listcompbte_ItemCheck(ByVal Item As MSComctlLib.ListItem)

    
    
    
    'If Item.Checked = True Then
    '    Item.Selected = True
    'Else
    '    Item.Selected = False
    'End If
    
    Call sumosaldogriil


End Sub




