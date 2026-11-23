VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmlistivaventas 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Listado de I.V.A. Ventas"
   ClientHeight    =   8265
   ClientLeft      =   1965
   ClientTop       =   2220
   ClientWidth     =   15495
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
   Icon            =   "Listivav.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   8265
   ScaleWidth      =   15495
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton btnquitarnombre 
      Height          =   315
      Left            =   9600
      Picture         =   "Listivav.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   32
      Top             =   840
      Width           =   375
   End
   Begin VB.CommandButton Command2 
      Caption         =   "..."
      Height          =   315
      Left            =   9240
      TabIndex        =   31
      Top             =   840
      Width           =   375
   End
   Begin VB.ComboBox Combo1 
      Height          =   315
      Left            =   16920
      Style           =   2  'Dropdown List
      TabIndex        =   30
      Top             =   2880
      Width           =   735
   End
   Begin VB.ComboBox Cmbvendedor 
      Height          =   315
      Left            =   120
      Style           =   2  'Dropdown List
      TabIndex        =   29
      Top             =   840
      Width           =   3015
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      Height          =   495
      Left            =   7080
      TabIndex        =   28
      Top             =   8760
      Width           =   1215
   End
   Begin VB.CommandButton Btnexportarexcel 
      Caption         =   "&Exportar Excel"
      Height          =   375
      Left            =   12000
      TabIndex        =   27
      Top             =   7440
      Width           =   1575
   End
   Begin VB.ComboBox cmborder 
      Height          =   315
      Left            =   13320
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   840
      Width           =   1935
   End
   Begin MSFlexGridLib.MSFlexGrid GridIva 
      Height          =   5415
      Left            =   120
      TabIndex        =   22
      Top             =   1320
      Width           =   15135
      _ExtentX        =   26696
      _ExtentY        =   9551
      _Version        =   393216
      Rows            =   1000
      Cols            =   12
      BackColorFixed  =   12632256
      BackColorSel    =   -2147483625
      BackColorBkg    =   16777215
      HighLight       =   2
      SelectionMode   =   1
      AllowUserResizing=   1
      Appearance      =   0
   End
   Begin VB.CommandButton btnVer 
      Caption         =   "&Ver Consulta"
      Height          =   375
      Left            =   13680
      TabIndex        =   6
      Top             =   6960
      Width           =   1575
   End
   Begin VB.CommandButton btnCancel 
      Cancel          =   -1  'True
      Caption         =   "&Cerrar"
      Height          =   375
      Left            =   13680
      TabIndex        =   7
      Top             =   7440
      Width           =   1575
   End
   Begin VB.CommandButton btnImprimir 
      Caption         =   "&Imprimir"
      Height          =   375
      Left            =   12000
      TabIndex        =   5
      Top             =   6960
      Width           =   1575
   End
   Begin VB.ComboBox cmbTipo 
      Height          =   315
      Left            =   4200
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   360
      Width           =   1935
   End
   Begin VB.ComboBox cmbPcias 
      Enabled         =   0   'False
      Height          =   315
      ItemData        =   "Listivav.frx":09CC
      Left            =   6600
      List            =   "Listivav.frx":09CE
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   360
      Width           =   3375
   End
   Begin VB.TextBox txtHasta 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   1800
      TabIndex        =   1
      Top             =   360
      Width           =   1335
   End
   Begin VB.TextBox txtDesde 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   120
      TabIndex        =   0
      Top             =   360
      Width           =   1335
   End
   Begin MSComDlg.CommonDialog Controles 
      Left            =   6840
      Top             =   7920
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Label lblnombrecliente 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   315
      Left            =   5040
      TabIndex        =   34
      Top             =   840
      Width           =   4215
   End
   Begin VB.Label lblcodigocliente 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   315
      Left            =   4200
      TabIndex        =   33
      Top             =   840
      Width           =   855
   End
   Begin VB.Label lblflato 
      Height          =   375
      Left            =   7800
      TabIndex        =   26
      Top             =   7560
      Width           =   1335
   End
   Begin VB.Label lblexento 
      Alignment       =   1  'Right Justify
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Height          =   315
      Left            =   5040
      TabIndex        =   25
      Top             =   6840
      Width           =   1695
   End
   Begin VB.Label Label9 
      BackStyle       =   0  'Transparent
      Caption         =   "No Grav./Exento"
      Height          =   255
      Left            =   3480
      TabIndex        =   24
      Top             =   6840
      Width           =   1815
   End
   Begin VB.Label Label8 
      Caption         =   "Ordenamiento"
      Height          =   255
      Left            =   13320
      TabIndex        =   23
      Top             =   480
      Width           =   1575
   End
   Begin VB.Label Label11 
      BackStyle       =   0  'Transparent
      Caption         =   "Tipo de Listado"
      Height          =   315
      Left            =   4200
      TabIndex        =   21
      Top             =   120
      Width           =   1335
   End
   Begin VB.Label Título 
      BackStyle       =   0  'Transparent
      Caption         =   "Provincia"
      Height          =   315
      Left            =   6600
      TabIndex        =   20
      Top             =   120
      Width           =   975
   End
   Begin VB.Label EtiTot 
      Alignment       =   1  'Right Justify
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Height          =   315
      Left            =   5040
      TabIndex        =   19
      Top             =   7560
      Width           =   1695
   End
   Begin VB.Label EtiNoInsc 
      Alignment       =   1  'Right Justify
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Height          =   315
      Left            =   1560
      TabIndex        =   18
      Top             =   7560
      Width           =   1695
   End
   Begin VB.Label txtretenciones 
      Alignment       =   1  'Right Justify
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Height          =   315
      Left            =   5040
      TabIndex        =   17
      Top             =   7200
      Width           =   1695
   End
   Begin VB.Label EtiIvaInsc 
      Alignment       =   1  'Right Justify
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Height          =   315
      Left            =   1560
      TabIndex        =   16
      Top             =   7200
      Width           =   1695
   End
   Begin VB.Label EtiNetGrav 
      Alignment       =   1  'Right Justify
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Height          =   315
      Left            =   1560
      TabIndex        =   15
      Top             =   6840
      Width           =   1695
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Total:"
      Height          =   255
      Left            =   3480
      TabIndex        =   14
      Top             =   7560
      Width           =   1095
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "IVA 10.5%"
      Height          =   255
      Left            =   180
      TabIndex        =   13
      Top             =   7560
      Width           =   1245
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Retenciones.:"
      Height          =   255
      Left            =   3480
      TabIndex        =   12
      Top             =   7200
      Width           =   1335
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "I.V.A. 21%:"
      Height          =   255
      Left            =   180
      TabIndex        =   11
      Top             =   7200
      Width           =   1245
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   " Neto Gravado:"
      Height          =   255
      Left            =   180
      TabIndex        =   10
      Top             =   6840
      Width           =   1365
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Hasta"
      Height          =   315
      Left            =   1800
      TabIndex        =   8
      Top             =   120
      Width           =   1335
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Desde"
      Height          =   315
      Left            =   120
      TabIndex        =   9
      Top             =   120
      Width           =   1335
   End
End
Attribute VB_Name = "frmlistivaventas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Const cm = 1
Dim Renglón  As Long
Dim lFirstActivate As Boolean
Const fmtNUMERO = "#########0.00"
Const sfmtNUMBER = "#########0.00"
Dim conn As New ADODB.Connection
Dim Idclientess As Long
Dim Idvendedor As Long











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
If Exportar_Excel(NombreArchivo, Me.GridIva) Then
    MsgBox " Datos exportados en " & NombreArchivo, vbInformation
End If



cancelar:
Exit Sub



End Sub

Private Sub btnquitarnombre_Click()

Idclientess = 0

lblcodigocliente.Caption = ""
lblnombrecliente.Caption = ""




End Sub

Private Sub cmbtipo_LostFocus()
  If CmbTipo.ListIndex = 1 Then
     cmbPcias.Visible = True
  End If
End Sub

Private Sub btnCancel_Click()
    Unload Me
End Sub

Private Sub BtnImprimir_Click()
If CmbTipo.ListIndex <> 2 Then
    ImprimirListado
Else
    ImprimirListadoRetenciones
End If
End Sub

Private Sub btnVer_Click()
    
    Call calculoVentasnuevo
    
    'Call calculoVentas

End Sub

Private Sub cmbtipo_Click()
  cmbPcias.Enabled = IIf(CmbTipo.ListIndex = 1 Or CmbTipo.ListIndex = 2, True, False)
End Sub


Private Sub Cmbvendedor_Click()


If Cmbvendedor.Text <> "Todos" Then
    Idvendedor = Cmbvendedor.ItemData(Cmbvendedor.ListIndex)
Else
    Idvendedor = 0
End If


End Sub

Private Sub Command1_Click()

Dim s As Integer

With Me.GridIva
    For s = 2 To 11
        .Row = 0
        .Col = s
        MsgBox .ColWidth(s)
    Next s
End With



End Sub

Private Sub Command2_Click()

OPIMPRIMIR = ""
OPIMPRIMIR = "LTDOVentas"
frmBUSCLIENTES.Show vbModal
OPIMPRIMIR = ""

If Len(Trim$(lblnombrecliente.Caption)) > 0 Then
End If



End Sub

Private Sub Form_Activate()
    If lFirstActivate Then
        lFirstActivate = False
        Call InitGrid
        Call LoadComboTipo
        Call LoadComboPcia
        
        Call Loadvendeor(Cmbvendedor)
        
        cmborder.AddItem "Fecha"
        cmborder.AddItem "Ingreso"
        txtDesde.SetFocus
        cmborder.ListIndex = 0
    End If
End Sub

Private Sub Form_Load()

    'If lblflato.BorderStyle = 0 Then
        
        
        Me.BackColor = &H8000000F
        conn.ConnectionString = Connect
    
    
    'Else
    '    Me.BackColor = &H80&
    '    conn.ConnectionString = ConnectPRUEBA
    'End If
    
    
    conn.Open

    
    
    
    Call CenterWin(Me)

    
    
    lFirstActivate = True
    Call InitGrid
    
    
    
    'Me.Caption = Me.Caption & " - " & "E M P R E S A   C A N D E L A  P E R E Y R A -"

    
    
    Call PieDeFormulario(Me)
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
lblflato.Caption = ""
End Sub

Private Sub Form_Unload(Cancel As Integer)
    'On Error Resume Next
    'rsPcias.Close
    'db.Close


    On Error Resume Next
    conn.Close



End Sub

Private Sub InitGrid()
    With GridIva
        .Clear
        .Cols = 17
        .Rows = 1
        
        .ColWidth(0) = 50
        .ColWidth(1) = 1300
        .ColWidth(2) = 4400
        .ColWidth(3) = 1500
        .ColWidth(4) = 555
        .ColWidth(5) = 1440
        .ColWidth(6) = 0
        .ColWidth(7) = 1200
        .ColWidth(8) = 900
        .ColWidth(9) = 990
        .ColWidth(10) = 900
        .ColWidth(11) = 0 ' 1500
        .ColWidth(12) = 0 ' 1700
        .ColWidth(13) = 0 ' 1700
        .ColWidth(14) = 0 ' 1700
        
        
        .ColWidth(15) = 1200 ' 1700
        
        
        .ColWidth(16) = 0
        
        
        
        
        
        .TextMatrix(0, 1) = "Fecha"
        .TextMatrix(0, 2) = "Cliente"
        .TextMatrix(0, 3) = "CUIT"
        .TextMatrix(0, 4) = "Cpte"
        .TextMatrix(0, 5) = "Nro"
        .TextMatrix(0, 6) = "Tipo"
        .TextMatrix(0, 7) = "Neto Grav"
        .TextMatrix(0, 8) = "IVA 21%"
        .TextMatrix(0, 9) = "IVA 10.5%"
        .TextMatrix(0, 10) = "No Grav."
        .TextMatrix(0, 11) = "Ret IVA"
        .TextMatrix(0, 12) = "Ret Gana"
        .TextMatrix(0, 13) = "Ret IIBB"
        .TextMatrix(0, 14) = "Ret SUSS"
        .TextMatrix(0, 15) = "Total"
    
    
        
        
        
        .ColAlignment(2) = 1
    
    End With
End Sub

Private Sub LoadComboTipo()
    CmbTipo.Clear
    CmbTipo.AddItem "General"
    CmbTipo.AddItem "Provincial"
    'cmbTipo.AddItem "Cert. Retención"
    'cmbTipo.ListIndex = 0
End Sub
    
Private Sub LoadComboPcia()
Dim sql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset
    
cmbPcias.Clear

sql = " SELECT Provincias.Id, Provincias.Codigo, Provincias.Descripcion From Provincias ORDER BY Provincias.Descripcion "
rs.Open sql, conn, adOpenDynamic, adLockOptimistic

If Not (rs.BOF And rs.EOF) Then
    rs.MoveFirst
    While Not rs.EOF
        cmbPcias.AddItem rs!Descripcion
        rs.MoveNext
    Wend
End If
rs.Close






End Sub




Private Sub lblflato_Click()

'If lblflato.BorderStyle = 0 Then
'    lblflato.BorderStyle = 1
'Else
'    lblflato.BorderStyle = 0
'End If



    If lblflato.BorderStyle = 1 Then
        lblflato.BorderStyle = 0
        BackColor = &H8000000F
    Else
        lblflato.BorderStyle = 1
        BackColor = &H80&
    End If
    




End Sub

Private Sub lblflato_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
lblflato.Caption = "*"
End Sub

Private Sub txtDesde_KeyPress(KeyAscii As Integer)
    KeyAscii = fmtFecha(txtDesde, KeyAscii)
End Sub

Private Sub txtHasta_KeyPress(KeyAscii As Integer)
    KeyAscii = fmtFecha(txtHasta, KeyAscii)
End Sub

Private Sub PrintHead(Optional lPorProvincia As Boolean = False)
Dim sTitulo As String
    
    
    
    Printer.PaperSize = vbPRPSA4
    Printer.ScaleMode = vbCentimeters

    
    'Printer.FontName = "Times New Roman"
    'Printer.FontSize = 12
    'Printer.CurrentX = 1
    'Printer.CurrentY = 1
    'Printer.Print "Proton"
    
    Printer.FontName = "Times New Roman"
    Printer.FontSize = 12
    
    
    sTitulo = IIf(lPorProvincia, _
              "Listado de IVA ventas por provincia", _
              "Listado de IVA ventas")
    
    Printer.FontName = "Times New Roman"
    Printer.FontSize = 12
    Printer.FontBold = True
    Printer.CurrentX = 0 '(Printer.Width - Printer.TextWidth(sTitulo)) / 2
    'Printer.CurrentY = 1
    Printer.Print sTitulo
    
    Printer.CurrentX = 0
    Printer.Print "Desde: " & txtDesde.Text & " hasta el: " & txtHasta.Text;
    
    Printer.CurrentX = 19 - Printer.TextWidth("Pagina Nº: " & Printer.Page)
    
    Printer.Print "Pagina Nº: " & Printer.Page
    
    Printer.Print ""
    

    If lPorProvincia Then
        Printer.FontSize = 10
        Printer.FontBold = False
        Printer.CurrentX = 0
        Printer.Print "Provincia:  " & frmlistivaventas.cmbPcias.Text
    End If


    'Encabezado del Listado
    Printer.FontBold = True
    Printer.FontName = "Times New Roman"
    
    Printer.FontSize = 8
    Printer.CurrentX = 0
    Printer.Print "Fecha";

    Printer.CurrentX = 1.6
    Printer.Print "Cliente";

    Printer.CurrentX = 3.8
    Printer.Print "C.U.I.T.";

    Printer.CurrentX = 5.8
    Printer.Print "Cbte";

    Printer.CurrentX = 6.7
    Printer.Print "Nro";

    'Printer.CurrentX = 8.8
    'Printer.Print "Tipo";
    
    'Printer.CurrentX = 14.5 - Printer.TextWidth(currTransporte(3))
    Printer.CurrentX = 11.1 - Printer.TextWidth("Gravado")
    Printer.Print "Gravado";

    Printer.CurrentX = 12.7 - Printer.TextWidth("IVA " & "21" & "%")
    Printer.Print "IVA21%";

    Printer.CurrentX = 14.2 - Printer.TextWidth("IVA " & "10.5" & "%")
    Printer.Print "IVA10.5%";

    
    Printer.CurrentX = 15.9 - Printer.TextWidth("No Gravado")
    Printer.Print "No Gravado";
    
    
    'Printer.CurrentX = 17.2 - Printer.TextWidth("Ret. IIBB")
    'Printer.Print "Ret. IIBB";
    
    
    Printer.CurrentX = 19 - Printer.TextWidth("Total")
    Printer.Print "Total"
    
    
    Printer.Print
    Printer.FontBold = False
    Printer.FontSize = 9
    
End Sub

Private Sub PrintHeadReten(Optional lPorProvincia As Boolean = False)
Dim sTitulo As String
    
    Printer.FontName = "Times New Roman"
    Printer.FontSize = 12
    Printer.CurrentX = 1
    Printer.CurrentY = 200
    'Printer.Print "Impalntes S.B."
    
    Printer.FontName = "Times New Roman"
    Printer.FontSize = 12
    
    sTitulo = "Certificados de Retención"
    
    Printer.FontName = "Times New Roman"
    Printer.FontSize = 12
    Printer.FontBold = True
    Printer.CurrentX = (Printer.Width - Printer.TextWidth(sTitulo)) / 2
    Printer.CurrentY = cm * 1
    Printer.Print sTitulo
    
    Printer.CurrentX = 5.5 * cm
    Printer.CurrentY = 2 * cm
    Printer.Print "Desde: " & txtDesde.Text & " hasta el: " & txtHasta.Text
    
    Printer.CurrentX = cm * 16
    Printer.CurrentY = cm * 1
    Printer.Print "Pagina Nº: " & Printer.Page
    
    

    If lPorProvincia Then
        Printer.FontSize = 10
        Printer.FontBold = False
        Printer.CurrentX = cm * 0
        Printer.CurrentY = cm * 2.2
        Printer.Print "Provincia:  " & frmlistivaventas.cmbPcias.Text
    End If


    'Encabezado del Listado
    Printer.FontBold = True
    Printer.FontName = "Times New Roman"
    
    Printer.FontSize = 10
    Printer.CurrentY = cm * 3
    Printer.CurrentX = 0
    Printer.Print "F";

    Printer.CurrentX = cm * 0.7
    Printer.Print "Cliente";

    Printer.CurrentX = cm * 5.1
    Printer.Print "C.U.I.T.";

    Printer.CurrentX = cm * 7.6
    Printer.Print "Cbte";

    Printer.CurrentX = cm * 8.7 '9
    Printer.Print "Nº Compbte.";

    'Printer.CurrentX = cm * 10.9    '10
    'Printer.Print "Tipo";

    Printer.CurrentX = cm * 11.9 '11
    Printer.Print "Ret IVA.";

    Printer.CurrentX = cm * 13.6 '12.6
    Printer.Print "Ret. Gan.";

    Printer.CurrentX = cm * 15.6 '14.4
    Printer.Print "Ret. IIBB ";

    'Printer.CurrentX = cm * 17.4 '16.3
    'Printer.Print "Rentenciones";

    'Printer.CurrentX = cm * 17.4 '18.4
    'Printer.Print "Ret. SUSS";
    
    Printer.CurrentX = cm * 19.2 '18.4
    Printer.Print "TOTAL"
    Printer.Print
    Printer.FontBold = False
    Printer.FontSize = 9
    
End Sub

Private Sub ImprimirListado()

Dim nLinea As Long
Dim nMax As Long
Dim lHeadPrinted As Boolean
Dim sData As String
Dim nCar As Long
Dim lTrasportado  As Boolean

Dim currTransporte(6) As Double
Dim currTotal(6) As Double

Printer.PaperSize = vbPRPSA4
Printer.ScaleMode = vbCentimeters


currTotal(0) = 0
currTotal(1) = 0
currTotal(2) = 0
currTotal(3) = 0
currTotal(4) = 0
currTotal(5) = 0
   
currTransporte(0) = 0
currTransporte(1) = 0
currTransporte(2) = 0
currTransporte(3) = 0
currTransporte(4) = 0
currTransporte(5) = 0
    
lHeadPrinted = False
nMax = GridIva.Rows - 1
nLinea = 1

Printer.FontSize = 8

While nLinea <= nMax
    
    If Not lHeadPrinted Then
        'Inmicializo el trasnporte
        PrintHead (CmbTipo.ListIndex = 1)
        lHeadPrinted = True
        If currTransporte(3) > 0 Then
            lTrasportado = True
            Printer.CurrentX = 0
            Printer.Print "Transporte";
            Printer.CurrentX = 11.1 - Printer.TextWidth(currTransporte(0))
            Printer.Print currTransporte(0);
            Printer.CurrentX = 12.7 - Printer.TextWidth(currTransporte(1))
            Printer.Print currTransporte(1);
            Printer.CurrentX = 14.2 - Printer.TextWidth(currTransporte(2))
            Printer.Print currTransporte(2);
            Printer.CurrentX = 15.9 - Printer.TextWidth(currTransporte(3))
            Printer.Print currTransporte(3);
            
            'Printer.CurrentX = 17.2 - Printer.TextWidth(currTransporte(4))
            'Printer.Print currTransporte(4);
            
            Printer.CurrentX = 19 - Printer.TextWidth(currTransporte(5))
            Printer.Print currTransporte(5)
        End If
    End If
        
    '.TextMatrix(0, 1) = "Fecha"
    '.TextMatrix(0, 2) = "Cliente"
    '.TextMatrix(0, 3) = "C.U.I.T."
    '.TextMatrix(0, 4) = "CBTE."
    '.TextMatrix(0, 5) = "Nro."
    '.TextMatrix(0, 6) = "Tipo"
    '.TextMatrix(0, 7) = "Neto Gravado"
    '.TextMatrix(0, 8) = "I.V.A. " & "21%"
    '.TextMatrix(0, 9) = "I.V.A. " & "10.5%"
    '.TextMatrix(0, 10) = "No Grav."
    '.TextMatrix(0, 11) = "Ret. IVA"
    '.TextMatrix(0, 12) = "Ret. Ganancias"
    '.TextMatrix(0, 13) = "Ret. IIBB"
    '.TextMatrix(0, 14) = "Ret. SUSS"
    '.TextMatrix(0, 15) = "Total"
    
    'Imprimo hasta que falten 3 cm del borde de la hoja
    If CDbl(Printer.CurrentY) < 25 Then
        Printer.CurrentX = 0
        Printer.Print GridIva.TextMatrix(nLinea, 1);
        Printer.CurrentX = 1.6
        Printer.Print Left(GridIva.TextMatrix(nLinea, 2), 24);
        
        
        Printer.CurrentX = 6.2
        Printer.Print GridIva.TextMatrix(nLinea, 3);
        
        Printer.CurrentX = 8.4
        Printer.Print GridIva.TextMatrix(nLinea, 4);
        
        Printer.CurrentX = 9.2
        Printer.Print GridIva.TextMatrix(nLinea, 5);
        
        'Printer.CurrentX = 9
        'Printer.Print GridIva.TextMatrix(nLinea, 6);
        
        
        
        Printer.CurrentX = 13 - Printer.TextWidth(GridIva.TextMatrix(nLinea, 7))
        Printer.Print GridIva.TextMatrix(nLinea, 7);
        
        Printer.CurrentX = 14.5 - Printer.TextWidth(GridIva.TextMatrix(nLinea, 8))
        Printer.Print GridIva.TextMatrix(nLinea, 8);
        
        Printer.CurrentX = 15.9 - Printer.TextWidth(GridIva.TextMatrix(nLinea, 9))  '15.4
        Printer.Print GridIva.TextMatrix(nLinea, 9);
        
        Printer.CurrentX = 17.3 - Printer.TextWidth(GridIva.TextMatrix(nLinea, 10)) '17.3
        Printer.Print GridIva.TextMatrix(nLinea, 10);
        
        'Printer.CurrentX = 17.2 - Printer.TextWidth(GridIva.TextMatrix(nLinea, 13)) '17.3
        'Printer.Print GridIva.TextMatrix(nLinea, 13);
        
        Printer.CurrentX = 19 - Printer.TextWidth(GridIva.TextMatrix(nLinea, 15))  '19.4
        Printer.Print GridIva.TextMatrix(nLinea, 15)
        
        currTransporte(0) = Format(currTransporte(0) + CDbl(GridIva.TextMatrix(nLinea, 7)), sfmtNUMBER)
        currTransporte(1) = Format(currTransporte(1) + CDbl(GridIva.TextMatrix(nLinea, 8)), sfmtNUMBER)
        currTransporte(2) = Format(currTransporte(2) + CDbl(GridIva.TextMatrix(nLinea, 9)), sfmtNUMBER)
        currTransporte(3) = Format(currTransporte(3) + CDbl(GridIva.TextMatrix(nLinea, 10)), sfmtNUMBER)
        currTransporte(4) = Format(currTransporte(4) + CDbl(GridIva.TextMatrix(nLinea, 13)), sfmtNUMBER)
        currTransporte(5) = Format(currTransporte(5) + CDbl(GridIva.TextMatrix(nLinea, 15)), sfmtNUMBER)
        nLinea = nLinea + 1
    Else
        'Si sobrepase el limite del pie einferior de la impresion
        'Paso a la siguiente hoja
        'TRANSPORTE DE HOJAS
        Printer.Print
        Printer.FontBold = True
        Printer.CurrentX = 11.1 - Printer.TextWidth(currTransporte(0))
        Printer.Print currTransporte(0);
        Printer.CurrentX = 12.7 - Printer.TextWidth(currTransporte(1))
        Printer.Print currTransporte(1);
        Printer.CurrentX = 14.2 - Printer.TextWidth(currTransporte(2))
        Printer.Print currTransporte(2);
        Printer.CurrentX = 15.9 - Printer.TextWidth(currTransporte(3))
        Printer.Print currTransporte(3);
        
        
        'Printer.CurrentX = 17.2 - Printer.TextWidth(currTransporte(4))
        'Printer.Print currTransporte(4);
        
        
        Printer.CurrentX = 19 - Printer.TextWidth(currTransporte(5))
        Printer.Print currTransporte(5)
        Printer.FontBold = False
        Printer.NewPage
        lHeadPrinted = False
        lTrasportado = False
    End If
Wend
    

'TOTALES
Printer.Print
Printer.FontBold = True
Printer.CurrentX = 0
Printer.Print "TOTAL";

Printer.CurrentX = 11.1 - Printer.TextWidth(currTransporte(0))
Printer.Print currTransporte(0);

Printer.CurrentX = 12.7 - Printer.TextWidth(currTransporte(1))
Printer.Print currTransporte(1);

Printer.CurrentX = 14.2 - Printer.TextWidth(currTransporte(2))
Printer.Print currTransporte(2);

Printer.CurrentX = 15.9 - Printer.TextWidth(currTransporte(3))
Printer.Print currTransporte(3);

'Printer.CurrentX = 17.2 - Printer.TextWidth(currTransporte(4))
'Printer.Print currTransporte(4);

Printer.CurrentX = 19 - Printer.TextWidth(currTransporte(5))
Printer.Print currTransporte(5)

Printer.FontBold = False

Printer.EndDoc

End Sub

Private Sub ImprimirListadoRetenciones()
Dim nLinea As Long
Dim nMax As Long
Dim lHeadPrinted As Boolean
Dim sData As String
Dim nCar As Long
Dim lTrasportado  As Boolean
Dim currTransporte(4) As Double
Dim currTotal(5) As Double

    currTotal(0) = 0
    currTotal(1) = 0
    currTotal(2) = 0
    currTotal(3) = 0
    currTotal(4) = 0
    
    currTransporte(0) = 0
    currTransporte(1) = 0
    currTransporte(2) = 0
    currTransporte(3) = 0
    currTransporte(4) = 0
 
    lHeadPrinted = False
    nMax = GridIva.Rows - 1
    nLinea = 1
    While nLinea <= nMax
    
        If Not lHeadPrinted Then
            'Inmicializo el trasnporte
            PrintHeadReten (CmbTipo.ListIndex = 1)
            
            lHeadPrinted = True
            
            If currTransporte(4) > 0 Then
                lTrasportado = True
                Printer.CurrentX = cm * 0
                Printer.Print "Transporte";
                Printer.CurrentX = cm * 13.2 - Printer.TextWidth(currTransporte(0))
                Printer.Print currTransporte(0);
                Printer.CurrentX = cm * 14.8 - Printer.TextWidth(currTransporte(1))
                Printer.Print currTransporte(1);
                Printer.CurrentX = cm * 16.8 - Printer.TextWidth(currTransporte(2))
                Printer.Print currTransporte(2);
                Printer.CurrentX = cm * 18.8 - Printer.TextWidth(currTransporte(3))
                Printer.Print currTransporte(3);
                Printer.CurrentX = cm * 20.1 - Printer.TextWidth(currTransporte(4))
                Printer.Print currTransporte(4)

            End If
            
        End If
    
        'Imprimo hasta que falten 3 cm del borde de la hoja
        If (Printer.Height - Printer.CurrentY) > (cm * 5) Then
            Printer.CurrentX = 0
            Printer.Print Day(GridIva.TextMatrix(nLinea, 1));
            Printer.CurrentX = cm * 0.7
            Printer.Print GridIva.TextMatrix(nLinea, 2);
            Printer.CurrentX = cm * 5.1
            Printer.Print GridIva.TextMatrix(nLinea, 3);
            Printer.CurrentX = cm * 7.6
            Printer.Print GridIva.TextMatrix(nLinea, 4);
            Printer.CurrentX = cm * 8.7
            Printer.Print GridIva.TextMatrix(nLinea, 5);
            Printer.CurrentX = cm * 11.1
            Printer.Print GridIva.TextMatrix(nLinea, 6);
            Printer.CurrentX = cm * 13.2 - Printer.TextWidth(GridIva.TextMatrix(nLinea, 11))
            Printer.Print GridIva.TextMatrix(nLinea, 11);
            Printer.CurrentX = cm * 14.8 - Printer.TextWidth(GridIva.TextMatrix(nLinea, 12)) '13.6
            Printer.Print GridIva.TextMatrix(nLinea, 12);
            Printer.CurrentX = cm * 16.8 - Printer.TextWidth(GridIva.TextMatrix(nLinea, 13)) '15.4
            Printer.Print GridIva.TextMatrix(nLinea, 13);
            Printer.CurrentX = cm * 18.8 - Printer.TextWidth(GridIva.TextMatrix(nLinea, 14)) '17.3
            Printer.Print GridIva.TextMatrix(nLinea, 14);
            Printer.CurrentX = cm * 20.1 - Printer.TextWidth(GridIva.TextMatrix(nLinea, 15)) '19.4
            Printer.Print GridIva.TextMatrix(nLinea, 15)
            
            currTransporte(0) = Format(currTransporte(0) + CDbl(GridIva.TextMatrix(nLinea, 11)), sfmtNUMBER)
            currTransporte(1) = Format(currTransporte(1) + CDbl(GridIva.TextMatrix(nLinea, 12)), sfmtNUMBER)
            currTransporte(2) = Format(currTransporte(2) + CDbl(GridIva.TextMatrix(nLinea, 13)), sfmtNUMBER)
            currTransporte(3) = Format(currTransporte(3) + CDbl(GridIva.TextMatrix(nLinea, 14)), sfmtNUMBER)
            currTransporte(4) = Format(currTransporte(4) + CDbl(GridIva.TextMatrix(nLinea, 15)), sfmtNUMBER)
            
            nLinea = nLinea + 1
        Else
            'Si sobrepase el limite del pie einferior de la impresion
            'Paso a la siguiente hoja
            
            'TRANSPORTE DE HOJAS
            Printer.Print
            Printer.FontBold = True
            Printer.CurrentX = cm * 13.2 - Printer.TextWidth(currTransporte(0))
            Printer.Print currTransporte(0);
            Printer.CurrentX = cm * 14.8 - Printer.TextWidth(currTransporte(1))
            Printer.Print currTransporte(1);
            Printer.CurrentX = cm * 16.8 - Printer.TextWidth(currTransporte(2))
            Printer.Print currTransporte(2);
            Printer.CurrentX = cm * 18.8 - Printer.TextWidth(currTransporte(3))
            Printer.Print currTransporte(3);
            Printer.CurrentX = cm * 20.1 - Printer.TextWidth(currTransporte(4))
            Printer.Print currTransporte(4)
            Printer.FontBold = False
            
            
            Printer.NewPage
            lHeadPrinted = False
            lTrasportado = False
        End If
        
    Wend
    
    'TOTALES
    Printer.Print
    Printer.FontBold = True
    Printer.CurrentX = cm * 1.6
    Printer.Print "TOTAL"
    Printer.CurrentX = cm * 13.2 - Printer.TextWidth(currTransporte(0))
    Printer.Print currTransporte(0);
    Printer.CurrentX = cm * 14.8 - Printer.TextWidth(currTransporte(1))
    Printer.Print currTransporte(1);
    Printer.CurrentX = cm * 16.8 - Printer.TextWidth(currTransporte(2))
    Printer.Print currTransporte(2);
    Printer.CurrentX = cm * 18.8 - Printer.TextWidth(currTransporte(3))
    Printer.Print currTransporte(3);
    Printer.CurrentX = cm * 20.1 - Printer.TextWidth(currTransporte(4))
    Printer.Print currTransporte(4);
    Printer.FontBold = False
    Printer.EndDoc

End Sub
















Private Sub calculoVentas()




Dim sSql As String

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset


Dim TipoComp, ri, ci As Integer
Dim Fecha As String
Dim NetGrav As Double
Dim iva21 As Double

Dim iva105 As Double
Dim rsuss As Double
Dim rgan As Double
Dim riibb As Double
Dim riva As Double
Dim Tot As Double
Dim tneto As Double
Dim texento As Double
Dim nLinea As Long
Static Tipo(1 To 7) As String

    Tipo(1) = "FC"
    Tipo(2) = "ND"
    Tipo(3) = "NC."
    Tipo(4) = "CR"
    Tipo(7) = "RC"
    
    NetGrav = 0
    iva21 = 0
    
    iva105 = 0
    Tot = 0
    rgan = 0
    rsuss = 0
    riibb = 0
    riva = 0
    tneto = 0
    texento = 0
    nLinea = 1
    sSql = ""
    'Verifica si hay fechas limites
    
    If Len(txtDesde.Text) < 8 And Len(txtHasta.Text) < 8 Then
        Exit Sub
    End If
     
    GridIva.Rows = 1
    
    MousePointer = vbHourglass
    DoEvents
    
    If CmbTipo.Text = "General" Then
        sSql = sSql & " and tipo<>4"
    ElseIf CmbTipo.ListIndex = 1 Then
        sSql = sSql & " and provincia='" & cmbPcias.Text & "' and tipo<>4"
    ElseIf CmbTipo.ListIndex = 2 Then
        sSql = sSql & " and provincia='" & cmbPcias.Text & "' and tipo=4"
    Else
        sSql = sSql & " and tipo=4"
    End If
    
    sSql = "select * from ctacte where tipo<>7 and tipo<>5 and tipo<>24 and tipo<>0  and  fecha between #" & Format(txtDesde.Text, "mm/dd/yyyy") & "# and #" & _
           Format(txtHasta.Text, "mm/dd/yyyy") & "#" & IIf(sSql = "", "", sSql) & "  and flato= " & lblflato.BorderStyle & " " & _
          IIf(cmborder.Text = "Ingreso", " order by id,fecha,nrocompbte", " order by fecha , nrocompbte , id ")
    
    
    rs.Open sSql, conn, adLockOptimistic
    
    DoEvents
    
    If (rs.BOF And rs.BOF) Then
        GoTo totales
    End If
    
    With rs
        .MoveFirst
        While Not .EOF
            If nLinea >= GridIva.Rows Then
                GridIva.Rows = GridIva.Rows + 100
                DoEvents
            End If
            
            GridIva.TextMatrix(nLinea, 1) = Format(!Fecha, "dd/mm/yyyy")
            GridIva.TextMatrix(nLinea, 2) = IIf(IsNull(!Nombre), "", !Nombre)
            GridIva.TextMatrix(nLinea, 3) = IIf(IsNull(!NroCuit), "", !NroCuit)
            GridIva.TextMatrix(nLinea, 4) = Tipo(!Tipo)
            GridIva.TextMatrix(nLinea, 5) = Format(!Nrosuc, "0000") & "-" & Format(!NroCompbte, "00000000")                   '   !NroSuc & " - " & !nrocompbte
            GridIva.TextMatrix(nLinea, 6) = IIf(IsNull(!letra), "", !letra)
        
            TipoComp = !Tipo
        
            If !Anulado = True Then
                GridIva.TextMatrix(nLinea, 7) = Format(0, fmtNUMERO)
                GridIva.TextMatrix(nLinea, 8) = Format(0, fmtNUMERO)
                GridIva.TextMatrix(nLinea, 9) = Format(0, fmtNUMERO)
                GridIva.TextMatrix(nLinea, 10) = Format(0, fmtNUMERO)
                GridIva.TextMatrix(nLinea, 11) = Format(0, fmtNUMERO)
                GridIva.TextMatrix(nLinea, 12) = Format(0, fmtNUMERO)
                GridIva.TextMatrix(nLinea, 13) = Format(0, fmtNUMERO)
                GridIva.TextMatrix(nLinea, 14) = Format(0, fmtNUMERO)
                GridIva.TextMatrix(nLinea, 15) = Format(0, fmtNUMERO)
            Else
                '*************
                'Importe Neto.
                '*************
                
                '.TextMatrix(0, 1) = "Fecha"
                '.TextMatrix(0, 2) = "Cliente"
                '.TextMatrix(0, 3) = "C.U.I.T."
                '.TextMatrix(0, 4) = "CBTE."
                '.TextMatrix(0, 5) = "Nro."
                '.TextMatrix(0, 6) = "Tipo"
                
                '.TextMatrix(0, 7) = "Neto Gravado"
                '.TextMatrix(0, 8) = "I.V.A. " & "21%"
                '.TextMatrix(0, 9) = "I.V.A. " & "10.5%"
                '.TextMatrix(0, 10) = "No Grav."
                '.TextMatrix(0, 11) = "Ret. IVA"
                '.TextMatrix(0, 12) = "Ret. Ganancias"
                '.TextMatrix(0, 13) = "Ret. IIBB"
                '.TextMatrix(0, 14) = "Ret. SUSS"
                '.TextMatrix(0, 15) = "Total"
                
                
                If Not IsNull(!neto) Then 'And Not IsNull(!neto2) Then
                    
                    
                    
                    If TipoComp = 3 Or TipoComp = 2 Then
                        tneto = !neto '+ !neto2
                    ElseIf TipoComp = 1 Then
                        tneto = !neto     ' Neto2desc
                    End If

                    
                    
                    If TipoComp = 3 Then
                        If .Fields("Letra").Value = "B" Then
                            
                            GridIva.TextMatrix(nLinea, 7) = Format(((tneto / 1.21) * -1), fmtNUMERO)
                        Else
                            GridIva.TextMatrix(nLinea, 7) = Format(tneto * -1, fmtNUMERO)
                        End If
                    ElseIf TipoComp = 1 Or TipoComp = 2 Then
                        
                        
                        If .Fields("Letra").Value = "B" Then
                            GridIva.TextMatrix(nLinea, 7) = Format(tneto / 1.21, fmtNUMERO)
                        Else
                            GridIva.TextMatrix(nLinea, 7) = Format(tneto, fmtNUMERO)
                        End If
                    End If
                
                    
                    If TipoComp = 1 Or TipoComp = 2 Then
                        If .Fields("Letra").Value = "B" Then
                            If lblflato.BorderStyle = 0 Then
                                NetGrav = NetGrav + (tneto / 1.21)
                            Else
                                NetGrav = NetGrav + tneto
                            End If
                        
                        Else
                            NetGrav = NetGrav + tneto
                        End If
                    ElseIf TipoComp = 3 Then
                        If .Fields("Letra").Value = "B" Then
                            'NetGrav = NetGrav - (tneto / 1.21)
                            If lblflato.BorderStyle = 0 Then
                                NetGrav = NetGrav - (tneto / 1.21)
                            Else
                                NetGrav = NetGrav - tneto
                            End If
                        Else
                            NetGrav = NetGrav - tneto
                        End If
                    End If
                
                End If
                                                    
            
            
            
            '********
            'IVA 21%.
            '********
                If Not IsNull(iva21) Then
                    If TipoComp = 3 Then
                        If .Fields("Letra").Value = "B" Then
                            GridIva.TextMatrix(nLinea, 8) = Format(((.Fields("total") - .Fields!retenibr - .Fields!NetoNoGrav - (tneto / 1.21)) * -1), fmtNUMERO)
                        Else
                            GridIva.TextMatrix(nLinea, 8) = Format(!iva21 * -1, fmtNUMERO)
                        End If
                    
                    ElseIf TipoComp = 1 Then
                        If .Fields("Letra").Value = "B" Then
                            GridIva.TextMatrix(nLinea, 8) = Format((.Fields("total") - .Fields!retenibr - .Fields!NetoNoGrav - (tneto / 1.21)), fmtNUMERO)
                        Else
                            GridIva.TextMatrix(nLinea, 8) = Format(!iva21, fmtNUMERO)
                        End If
                    
                    ElseIf TipoComp = 2 Then
                        If .Fields("Letra").Value = "B" Then
                            GridIva.TextMatrix(nLinea, 8) = Format((tneto - (tneto / 1.21)), fmtNUMERO)
                            'GridIva.TextMatrix(nlinea, 8) = Format((.Fields("total") - (tneto / 1.21)), fmtNUMERO)
                        Else
                            GridIva.TextMatrix(nLinea, 8) = Format(!iva21, fmtNUMERO)
                        End If
                    End If
                    
                            
                    If TipoComp = 1 Or TipoComp = 4 Then
                        If .Fields("Letra").Value = "B" Then
                            iva21 = iva21 + (.Fields("total") - .Fields!retenibr - (tneto / 1.21))
                        Else
                            iva21 = iva21 + !iva21
                        End If
                    Else
                        If TipoComp = 3 Then   ' NC
                            If .Fields("Letra").Value = "B" Then
                                 iva21 = iva21 - (.Fields("total") - .Fields!retenibr - (tneto / 1.21))
                            Else
                                iva21 = iva21 - !iva21
                            End If
                        End If
                         
                        If TipoComp = 2 Then   ' ND
                            If .Fields("Letra").Value = "B" Then
                                iva21 = iva21 + (tneto - (tneto / 1.21))
                            Else
                                iva21 = iva21 + !iva21
                            End If
                        End If
                    End If
                
                    If lblflato.BorderStyle = 1 Then
                        iva21 = 0
                    End If
                    
                End If
       
           '**********
           'IVA 10.5%.
           '**********
                If Not IsNull(.Fields("IVA10,5")) Then
                    If TipoComp = 3 Then
                        'If .Fields("Letra").Value = "B" Then
                        '    GridIva.TextMatrix(nlinea, 8) = Format(((.Fields("total") - (tneto / 1.21)) * -1), fmtNUMERO)
                        'Else
                        '    GridIva.TextMatrix(nlinea, 8) = Format(!iva21 * -1, fmtNUMERO)
                        'End If
                        GridIva.TextMatrix(nLinea, 9) = Format(.Fields("IVA10,5") * -1, fmtNUMERO)
                    Else
                        GridIva.TextMatrix(nLinea, 9) = Format(.Fields("IVA10,5"), fmtNUMERO)
                    End If
                        
                    If TipoComp = 1 Or TipoComp = 2 Or TipoComp = 4 Then
                        iva105 = iva105 + .Fields("IVA10,5")
                    Else
                        iva105 = iva105 - .Fields("IVA10,5")
                    End If
                End If
            
            
           '**********
           'NO gravado/Exento
           '**********
           'If Not IsNull(!Exento) Then
           '     If TipoComp = 3 Then
            '        GridIva.TextMatrix(nLinea, 10) = Format(!Exento * -1, fmtNUMERO)
            '    Else
            '        GridIva.TextMatrix(nLinea, 10) = Format(!Exento, fmtNUMERO)
            '    End If
           
            '    If TipoComp = 1 Or TipoComp = 2 Or TipoComp = 4 Then
           '         texento = texento + !Exento
           '     Else
           '         texento = texento - !Exento
           '     End If
           ' End If
            
           
           
           
           
           If Not IsNull(.Fields("NetoNoGrav").Value) Then
                If TipoComp = 3 Then
                    GridIva.TextMatrix(nLinea, 10) = Format(!NetoNoGrav * -1, fmtNUMERO)
                Else
                    GridIva.TextMatrix(nLinea, 10) = Format(!NetoNoGrav, fmtNUMERO)
                End If
           
                If TipoComp = 1 Or TipoComp = 2 Or TipoComp = 4 Then
                    texento = texento + !NetoNoGrav
                Else
                    texento = texento - !NetoNoGrav
                End If
           Else
                GridIva.TextMatrix(nLinea, 10) = Format(0, fmtNUMERO)
           End If
           
           
           
           
           
           
           
           
           
           
           
           
           
           
           '**********
           'Ret. IVA
           '**********
                If Not IsNull(!reteniva) Then
                    If TipoComp = 3 Then
                        GridIva.TextMatrix(nLinea, 11) = Format(!reteniva * -1, fmtNUMERO)
                    Else
                        GridIva.TextMatrix(nLinea, 11) = Format(!reteniva, fmtNUMERO)
                    End If
                        
                    If TipoComp = 1 Or TipoComp = 2 Or TipoComp = 4 Then
                        riva = riva + !reteniva
                    Else
                        riva = riva - !reteniva
                    End If
                End If
            
            
           '**********
           'Ret. Gan.
           '**********
                If Not IsNull(!Retengan) Then
                    If TipoComp = 3 Then
                        GridIva.TextMatrix(nLinea, 12) = Format(!Retengan * -1, fmtNUMERO)
                    Else
                        GridIva.TextMatrix(nLinea, 12) = Format(!Retengan, fmtNUMERO)
                    End If
                        
                    If TipoComp = 1 Or TipoComp = 2 Or TipoComp = 4 Then
                        rgan = rgan + !Retengan
                    Else
                        rgan = rgan - !Retengan
                    End If
                End If
            
            
           '**********
           'Ret. IIBB
           '**********
           If Not IsNull(!retenibr) Then
                If TipoComp = 3 Then
                    GridIva.TextMatrix(nLinea, 13) = Format(!retenibr * -1, fmtNUMERO)
                Else
                    GridIva.TextMatrix(nLinea, 13) = Format(!retenibr, fmtNUMERO)
                End If
                        
                If TipoComp = 1 Or TipoComp = 2 Or TipoComp = 4 Then
                    riibb = riibb + !retenibr
                Else
                    riibb = riibb - !retenibr
                End If
            End If
            
            
           '**********
           'Ret. SUSS
           '**********
           If Not IsNull(!retensuss) Then
                If TipoComp = 3 Then
                    GridIva.TextMatrix(nLinea, 14) = Format(!retensuss * -1, fmtNUMERO)
                Else
                    GridIva.TextMatrix(nLinea, 14) = Format(!retensuss, fmtNUMERO)
                End If
                        
                If TipoComp = 1 Or TipoComp = 2 Or TipoComp = 4 Then
                    rsuss = rsuss + !retensuss
                Else
                    rsuss = rsuss - !retensuss
                End If
            End If
        
            '**************
            'Importe Total.
            '**************
            If Not IsNull(!total) Then
                If TipoComp = 3 Then
                    GridIva.TextMatrix(nLinea, 15) = Format(!total * -1, fmtNUMERO)
                Else
                    GridIva.TextMatrix(nLinea, 15) = Format(!total, fmtNUMERO)
                End If
                        
                If TipoComp = 1 Or TipoComp = 2 Or TipoComp = 4 Then
                    Tot = Tot + !total
                Else
                    Tot = Tot - !total
                End If
            End If
         End If
            
        If lblflato.BorderStyle = 1 Then
            GridIva.TextMatrix(nLinea, 7) = Format(GridIva.TextMatrix(nLinea, 15), fmtNUMERO)
            GridIva.TextMatrix(nLinea, 8) = Format(0, fmtNUMERO)
            GridIva.TextMatrix(nLinea, 9) = Format(0, fmtNUMERO)
            GridIva.TextMatrix(nLinea, 10) = Format(0, fmtNUMERO)
            GridIva.TextMatrix(nLinea, 11) = Format(0, fmtNUMERO)
            GridIva.TextMatrix(nLinea, 12) = Format(0, fmtNUMERO)
            GridIva.TextMatrix(nLinea, 13) = Format(0, fmtNUMERO)
            GridIva.TextMatrix(nLinea, 14) = Format(0, fmtNUMERO)
        End If
    
        nLinea = nLinea + 1
                'End If
        .MoveNext
    
        Wend
    End With
    GridIva.Rows = nLinea

totales:
    EtiNetGrav = Format(NetGrav, fmtNUMERO)
    EtiIvaInsc = Format(iva21, fmtNUMERO)
    txtretenciones = Format(riibb + rsuss + rgan + riva, fmtNUMERO)
    EtiNoInsc = Format(iva105, fmtNUMERO)
    EtiTot = Format(Tot, fmtNUMERO)
    lblexento.Caption = Format(texento, fmtNUMERO)
    MousePointer = vbNormal




End Sub




Private Sub calculoVentasnuevo()


Dim BL As String


Dim sSql As String

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset


Dim TipoComp, ri, ci As Integer

Dim Fecha As String

Dim cscodigo As String * 5

Dim NetGrav As Double
Dim iva21 As Double

Dim Totiva21 As Double


Dim iva105 As Double

Dim Totiva105 As Double


Dim rsuss As Double
Dim rgan As Double
Dim riibb As Double
Dim riva As Double
Dim Tot As Double

Dim tneto As Double
Dim texento As Double

Dim nLinea As Long
Static Tipo(1 To 7) As String

Tipo(1) = "FC"
Tipo(2) = "ND"
Tipo(3) = "NC"
Tipo(4) = "CR"
Tipo(7) = "RC"
    
NetGrav = 0
iva21 = 0
iva105 = 0
Tot = 0
rgan = 0
rsuss = 0
riibb = 0
riva = 0
tneto = 0
texento = 0
Totiva21 = 0
Totiva105 = 0


nLinea = 1

sSql = ""

'Verifica si hay fechas limites

If Len(txtDesde.Text) < 8 And Len(txtHasta.Text) < 8 Then
    Exit Sub
End If

GridIva.Rows = 1
MousePointer = vbHourglass
DoEvents
    

If CmbTipo.Text = "General" Then
    sSql = sSql & " and tipo<>4"
ElseIf CmbTipo.ListIndex = 1 Then
    sSql = sSql & " and provincia='" & cmbPcias.Text & "' and tipo<>4"
ElseIf CmbTipo.ListIndex = 2 Then
    sSql = sSql & " and provincia='" & cmbPcias.Text & "' and tipo=4"
Else
    sSql = sSql & " and tipo=4"
End If
    
If Me.lblflato.BorderStyle = 0 Then
    sSql = sSql & " and  flato = 0    "
End If

If Idclientess <> 0 Then
    sSql = sSql & " and  IDcliente = " & Idclientess
End If

If Idvendedor <> 0 Then
    sSql = sSql & " and  VendFact = " & Idvendedor
End If









sSql = " select * from ctacte where tipo<>7 and tipo<>5 and tipo<>24 and tipo<>0   AND  (((ctacte.Autorizado)=True ) OR ((ctacte.NroSuc)= '0001' ))   AND  fecha between #" & Format(txtDesde.Text, "mm/dd/yyyy") & "# and #" & Format(txtHasta.Text, "mm/dd/yyyy") & "#" & _
         IIf(sSql = "", "", sSql) & _
         IIf(cmborder.Text = "Ingreso", " order by id,fecha,nrocompbte", " order by fecha , nrocompbte , id ")
    
rs.Open sSql, conn, adLockOptimistic
DoEvents

If (rs.BOF And rs.BOF) Then
    GoTo totales
End If

With rs
    .MoveFirst
    While Not .EOF
        
        BL = "                                                                               "
        
        If nLinea >= GridIva.Rows Then
            GridIva.Rows = GridIva.Rows + 100
            DoEvents
        End If
        
        
        'If Not Me.txtcuitcheq.Text = "0" Then
        'txtcuitcheq.Text = Format(txtcuitcheq.Text, "##-########-#")
        'End If
        
        
        'cscodigo = Left$(CStr(!Codigo) & BL, 5)
        
        
        'Print #1, Spc(6); "Pcia de " & Left(UCase(TextProvin.Text) & "" + BL$, 20)         '16
        
        
        GridIva.TextMatrix(nLinea, 1) = Format(!Fecha, "dd/mm/yyyy")
        
        
        GridIva.TextMatrix(nLinea, 16) = !Provincia
        
        
        
        
        iva105 = 0
        
        iva105 = .Fields("IVA10,5")
        
        
        
        
        
        If !Codigo < 100 Then
            GridIva.TextMatrix(nLinea, 2) = Left$(CStr(!Codigo) & BL$, 7) & " " & IIf(IsNull(!Nombre), "", !Nombre)
        Else
            GridIva.TextMatrix(nLinea, 2) = Left$(CStr(!Codigo) & BL$, 5) & " " & IIf(IsNull(!Nombre), "", !Nombre)
        End If
        
        
        
        
        GridIva.TextMatrix(nLinea, 3) = IIf(IsNull(!NroCuit), "", Format(!NroCuit, "##-########-#"))
        
        
        
        If !flato = 1 Then
            GridIva.TextMatrix(nLinea, 4) = "PRE"
        Else
            GridIva.TextMatrix(nLinea, 4) = Tipo(!Tipo) & !letra
        End If
        
        GridIva.TextMatrix(nLinea, 5) = Format(!Nrosuc, "0000") & "-" & Format(!NroCompbte, "00000000")                   '   !NroSuc & " - " & !nrocompbte
        GridIva.TextMatrix(nLinea, 6) = IIf(IsNull(!letra), "", !letra)
        TipoComp = !Tipo
        
        
        If !Anulado = True Then
            GridIva.TextMatrix(nLinea, 7) = Format(0, fmtNUMERO)
            GridIva.TextMatrix(nLinea, 8) = Format(0, fmtNUMERO)
            GridIva.TextMatrix(nLinea, 9) = Format(0, fmtNUMERO)
            GridIva.TextMatrix(nLinea, 10) = Format(0, fmtNUMERO)
            GridIva.TextMatrix(nLinea, 11) = Format(0, fmtNUMERO)
            GridIva.TextMatrix(nLinea, 12) = Format(0, fmtNUMERO)
            GridIva.TextMatrix(nLinea, 13) = Format(0, fmtNUMERO)
            GridIva.TextMatrix(nLinea, 14) = Format(0, fmtNUMERO)
            GridIva.TextMatrix(nLinea, 15) = Format(0, fmtNUMERO)
        Else
            '*************
            'Importe Neto.
            '*************
            '.TextMatrix(0, 1) = "Fecha"
            '.TextMatrix(0, 2) = "Cliente"
            '.TextMatrix(0, 3) = "C.U.I.T."
            '.TextMatrix(0, 4) = "CBTE."
            '.TextMatrix(0, 5) = "Nro."
            '.TextMatrix(0, 6) = "Tipo"
            
            '.TextMatrix(0, 7) = "Neto Gravado"
            '.TextMatrix(0, 8) = "I.V.A. " & "21%"
            '.TextMatrix(0, 9) = "I.V.A. " & "10.5%"
            '.TextMatrix(0, 10) = "No Grav."
            '.TextMatrix(0, 11) = "Ret. IVA"
            '.TextMatrix(0, 12) = "Ret. Ganancias"
            '.TextMatrix(0, 13) = "Ret. IIBB"
            '.TextMatrix(0, 14) = "Ret. SUSS"
            '.TextMatrix(0, 15) = "Total"
            
            If Not IsNull(!neto) Then 'And Not IsNull(!neto2) Then
                'If TipoComp = 3 Or TipoComp = 2 Then
                '    tneto = !neto '+ !neto2
                'ElseIf TipoComp = 1 Then
                '    tneto = !neto     ' Neto2desc
                'End If
                
                If rs.Fields!flato = 0 Then
                    tneto = .Fields!total - .Fields!retenibr - .Fields!NetoNoGrav
                    
                    If iva105 > 0 Then
                        tneto = tneto / 1.105
                    Else
                    
                        tneto = tneto / 1.21
                
                    End If
                    
                    
                Else
                    tneto = 0
                End If
                
                
                
                
                If TipoComp = 3 Then
                    GridIva.TextMatrix(nLinea, 7) = tneto * -1
                ElseIf TipoComp = 1 Or TipoComp = 2 Then
                    GridIva.TextMatrix(nLinea, 7) = tneto
                End If
                
                GridIva.TextMatrix(nLinea, 7) = Format(GridIva.TextMatrix(nLinea, 7), fmtNUMERO)
                
                
                'tneto = Format(tneto, fmtIMPORTE2)
                
                
                If TipoComp = 1 Or TipoComp = 2 Then
                    NetGrav = NetGrav + tneto
                ElseIf TipoComp = 3 Then
                    NetGrav = NetGrav - tneto
                End If
            End If
            
            '********
            'IVA 21%.
            '********
            
            If iva105 = 0 Then
                
                If rs.Fields!flato = 0 Then
                    iva21 = tneto * 0.21
                Else
                    iva21 = 0
                End If
                
                If TipoComp = 3 Then
                    GridIva.TextMatrix(nLinea, 8) = iva21 * -1
                Else
                    GridIva.TextMatrix(nLinea, 8) = iva21
                End If
                
                GridIva.TextMatrix(nLinea, 8) = Format(GridIva.TextMatrix(nLinea, 8), fmtNUMERO)
                
                If TipoComp = 3 Then
                    Totiva21 = Totiva21 - iva21
                Else
                    Totiva21 = Totiva21 + iva21
                End If
                    
            End If
                    
           
            '**********
            'IVA 10.5%.
            '**********
                
                
            If iva105 > 0 Then
                If rs.Fields!flato = 0 Then
                    iva105 = tneto * 0.105
                Else
                    iva105 = 0
                End If
                
                'iva105 = 0  ' Este cliente no factura al 10.5
            
                If TipoComp = 3 Then
                    GridIva.TextMatrix(nLinea, 9) = iva105 * -1
                Else
                    GridIva.TextMatrix(nLinea, 9) = iva105
                End If
                
                
                
                GridIva.TextMatrix(nLinea, 9) = Format(GridIva.TextMatrix(nLinea, 9), fmtNUMERO)
            
            
            
                
                
                
            
                If TipoComp = 3 Then
                    Totiva105 = Totiva105 - iva105
                Else
                    Totiva105 = Totiva105 + iva105
                End If
            
            
            
            
            
            End If
            
            
            
            '**********
            'NO gravado/Exento
            '**********
           
           
            'If Not IsNull(!Exento) Then
            '     If TipoComp = 3 Then
            '        GridIva.TextMatrix(nLinea, 10) = Format(!Exento * -1, fmtNUMERO)
            '    Else
            '        GridIva.TextMatrix(nLinea, 10) = Format(!Exento, fmtNUMERO)
            '    End If
           
            '    If TipoComp = 1 Or TipoComp = 2 Or TipoComp = 4 Then
            '         texento = texento + !Exento
            '     Else
            '         texento = texento - !Exento
            '     End If
            ' End If
            
           
           
           
           
            If Not IsNull(.Fields("NetoNoGrav").Value) Then
                If TipoComp = 3 Then
                    GridIva.TextMatrix(nLinea, 10) = Format(!NetoNoGrav * -1, fmtNUMERO)
                Else
                    GridIva.TextMatrix(nLinea, 10) = Format(!NetoNoGrav, fmtNUMERO)
                End If
           
                
                
                
                If TipoComp = 1 Or TipoComp = 2 Or TipoComp = 4 Then
                    texento = texento + !NetoNoGrav
                Else
                    texento = texento - !NetoNoGrav
                End If
           Else
                GridIva.TextMatrix(nLinea, 10) = Format(0, fmtNUMERO)
           End If
           
           
           '**********
           'Ret. IVA
           '**********
                If Not IsNull(!reteniva) Then
                    If TipoComp = 3 Then
                        GridIva.TextMatrix(nLinea, 11) = Format(!reteniva * -1, fmtNUMERO)
                    Else
                        GridIva.TextMatrix(nLinea, 11) = Format(!reteniva, fmtNUMERO)
                    End If
                        
                    If TipoComp = 1 Or TipoComp = 2 Or TipoComp = 4 Then
                        riva = riva + !reteniva
                    Else
                        riva = riva - !reteniva
                    End If
                End If
            
            
           '**********
           'Ret. Gan.
           '**********
                If Not IsNull(!Retengan) Then
                    If TipoComp = 3 Then
                        GridIva.TextMatrix(nLinea, 12) = Format(!Retengan * -1, fmtNUMERO)
                    Else
                        GridIva.TextMatrix(nLinea, 12) = Format(!Retengan, fmtNUMERO)
                    End If
                        
                    If TipoComp = 1 Or TipoComp = 2 Or TipoComp = 4 Then
                        rgan = rgan + !Retengan
                    Else
                        rgan = rgan - !Retengan
                    End If
                End If
            
            
           '**********
           'Ret. IIBB
           '**********
           If Not IsNull(!retenibr) Then
                If TipoComp = 3 Then
                    GridIva.TextMatrix(nLinea, 13) = Format(!retenibr * -1, fmtNUMERO)
                Else
                    GridIva.TextMatrix(nLinea, 13) = Format(!retenibr, fmtNUMERO)
                End If
                        
                If TipoComp = 1 Or TipoComp = 2 Or TipoComp = 4 Then
                    riibb = riibb + !retenibr
                Else
                    riibb = riibb - !retenibr
                End If
            End If
            
            
           '**********
           'Ret. SUSS
           '**********
           If Not IsNull(!retensuss) Then
                If TipoComp = 3 Then
                    GridIva.TextMatrix(nLinea, 14) = Format(!retensuss * -1, fmtNUMERO)
                Else
                    GridIva.TextMatrix(nLinea, 14) = Format(!retensuss, fmtNUMERO)
                End If
                        
                If TipoComp = 1 Or TipoComp = 2 Or TipoComp = 4 Then
                    rsuss = rsuss + !retensuss
                Else
                    rsuss = rsuss - !retensuss
                End If
            End If
        
            '**************
            'Importe Total.
            '**************
            If Not IsNull(!total) Then
                If TipoComp = 3 Then
                    GridIva.TextMatrix(nLinea, 15) = Format(!total * -1, fmtNUMERO)
                Else
                    GridIva.TextMatrix(nLinea, 15) = Format(!total, fmtNUMERO)
                End If
                        
                If TipoComp = 1 Or TipoComp = 2 Or TipoComp = 4 Then
                    Tot = Tot + !total
                Else
                    Tot = Tot - !total
                End If
            End If
         End If
            
        
        
        If rs.Fields!flato = 1 Then
            GridIva.TextMatrix(nLinea, 7) = Format(GridIva.TextMatrix(nLinea, 15), fmtNUMERO)
            GridIva.TextMatrix(nLinea, 8) = Format(0, fmtNUMERO)
            GridIva.TextMatrix(nLinea, 9) = Format(0, fmtNUMERO)
            GridIva.TextMatrix(nLinea, 10) = Format(0, fmtNUMERO)
            GridIva.TextMatrix(nLinea, 11) = Format(0, fmtNUMERO)
            GridIva.TextMatrix(nLinea, 12) = Format(0, fmtNUMERO)
            GridIva.TextMatrix(nLinea, 13) = Format(0, fmtNUMERO)
            GridIva.TextMatrix(nLinea, 14) = Format(0, fmtNUMERO)
        End If
    
        nLinea = nLinea + 1
                'End If
        .MoveNext
    
        Wend
    End With
    GridIva.Rows = nLinea

totales:
    
    EtiNetGrav.Caption = Format(NetGrav, fmtIMPORTE2)
    
    EtiIvaInsc.Caption = Format(Totiva21, fmtIMPORTE2)
    
    txtretenciones.Caption = Format(riibb + rsuss + rgan + riva, fmtIMPORTE2)
    
    EtiNoInsc.Caption = Format(Totiva105, fmtIMPORTE2)
    
    EtiTot.Caption = Format(Tot, fmtIMPORTE2)
    
    lblexento.Caption = Format(texento, fmtIMPORTE2)
    
    
    MousePointer = vbNormal



End Sub















Private Function Exportar_Excel(sOutputPath As String, FlexGrid As Object) As Boolean
      
        On Error GoTo Error_Handler
      
        Dim o_Excel     As Object
        Dim o_Libro     As Object
        Dim o_Hoja      As Object
        Dim Fila        As Long
        Dim Columna     As Long
          
        ' -- Crea el objeto Excel, el objeto workBook y el objeto sheet
        Set o_Excel = CreateObject("Excel.Application")
        Set o_Libro = o_Excel.Workbooks.Add
        Set o_Hoja = o_Libro.Worksheets.Add
          
          
        
        
        
        'para formatear a fecha:
        'objXL.Columns(x).Select
        'objXL.Selection.NumberFormat = "dd/MM/yyyy"

        'x es el numero de columna que quereis formatear y objXL el objeto Excel que habeis creado.
        
        
        
          
          
        ' -- Bucle para Exportar los datos
        With FlexGrid
            For Fila = 0 To .Rows - 1
                For Columna = 0 To .Cols - 1
                    
                    'o_Hoja.
                    
                    If Columna = 1 And Fila >= 1 Then
                        
                        
                        'o_Hoja.Cells(Fila + 1, Columna + 1).Value = .TextMatrix(Fila, Columna) & "."
                        'o_Excel.Columns(Columna).Select
                        'o_Excel.Selection.NumberFormat = "DD/MM/AAAA"

                        
                        o_Excel.Columns(Columna + 1).Select
                        o_Excel.Selection.NumberFormat = "@"
                    
                        o_Hoja.Cells(Fila + 1, Columna + 1).Value = .TextMatrix(Fila, Columna)

                        
                        
                        
                    
                    Else
                        o_Hoja.Cells(Fila + 1, Columna + 1).Value = .TextMatrix(Fila, Columna)
                    End If
                    'MsgBox o_Hoja.Cells(Fila + 1, Columna + 1).Value
                
                Next Columna
            Next
        End With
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
    
    







Public Function CLIENTEPARABUSQ(nrocliente As Long)
    Dim sql As String
    Dim rs As New ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    'rs.Open sql, Conn, adLockOptimistic
    'rs.Close
    
    
    sql = " SELECT  *  From Clientes WHERE  Clientes.id = " & nrocliente
    
    
    
    
    rs.Open sql, conn, adLockOptimistic
    
    If (rs.BOF And rs.EOF) = False Then
        If Not IsNull(rs.Fields("RazonSoc").Value) Then
            Idclientess = rs!Id
            Me.lblcodigocliente.Caption = rs.Fields("CodCli").Value
            Me.lblnombrecliente.Caption = rs.Fields("RazonSoc").Value
        End If
    End If
    
    rs.Close

End Function






Private Sub Loadvendeor(Cmb As ComboBox)

Dim sql As String

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset
    



sql = " SELECT Vendedor.Id, Vendedor.Nombre " & _
      " From Vendedor " & _
      " ORDER BY Vendedor.Nombre "




rs.Open sql, conn, adLockOptimistic

With rs
    Cmb.Clear
    Cmb.AddItem "Todos"
    If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
            Cmb.AddItem !Nombre & " - " & !Id
            Cmb.ItemData(Cmb.ListCount - 1) = !Id
            .MoveNext
        Wend
    End If
End With
rs.Close

Cmb.ListIndex = 0




End Sub



