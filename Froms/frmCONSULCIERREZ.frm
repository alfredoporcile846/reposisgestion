VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmCONSULCIERREZ 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Consulta de Cierre Z"
   ClientHeight    =   5265
   ClientLeft      =   4125
   ClientTop       =   2955
   ClientWidth     =   6885
   Icon            =   "frmCONSULCIERREZ.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5265
   ScaleWidth      =   6885
   Begin VB.CommandButton btnsalir 
      Caption         =   "Salir"
      Height          =   375
      Left            =   5160
      TabIndex        =   9
      Top             =   4200
      Width           =   1455
   End
   Begin VB.ComboBox CmbMeshasta 
      Height          =   315
      Left            =   1560
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   960
      Width           =   1335
   End
   Begin VB.CommandButton btnimprimir 
      Caption         =   "Imprimir"
      Height          =   375
      Left            =   3720
      TabIndex        =   4
      Top             =   4200
      Width           =   1455
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Mostrar"
      Height          =   615
      Left            =   5640
      TabIndex        =   3
      Top             =   360
      Width           =   1095
   End
   Begin VB.ComboBox CmbMes 
      Height          =   315
      Left            =   120
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   960
      Width           =   1335
   End
   Begin VB.ComboBox CmbAno 
      Height          =   315
      Left            =   120
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   360
      Width           =   1335
   End
   Begin MSFlexGridLib.MSFlexGrid MSFlexGrid1 
      Height          =   2535
      Left            =   120
      TabIndex        =   0
      Top             =   1560
      Width           =   6615
      _ExtentX        =   11668
      _ExtentY        =   4471
      _Version        =   393216
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Mes hasta"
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
      Left            =   1560
      TabIndex        =   8
      Top             =   720
      Width           =   1080
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Mes desde"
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
      TabIndex        =   6
      Top             =   720
      Width           =   1170
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Anio:"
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
      TabIndex        =   5
      Top             =   120
      Width           =   480
   End
End
Attribute VB_Name = "frmCONSULCIERREZ"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Conn As New ADODB.Connection

Const fmtNro = "######0.00"





Private Sub llenocomb()
    
    Dim i As Integer
    For i = 1 To 12
        Me.CmbMes.AddItem Format(i, "00")
        Me.CmbMeshasta.AddItem Format(i, "00")
    Next i
    
    
    
    
    For i = 1990 To 2050
        CmbAno.AddItem i
    Next i

    
    
    CmbAno.Text = Year(Date)
    i = Format(Now, "mm")
    Me.CmbMes.Text = Format(i, "00")
    CmbMeshasta.Text = Format(i, "00")
    
    
    

End Sub

Private Sub btnimprimir_Click()

Call IMPRIMIR

End Sub

Private Sub btnsalir_Click()

Unload Me

End Sub


Private Sub Command1_Click()

Call aplicaremitos

End Sub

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

Call SeteoGrilla
Call llenocomb

    Call PieDeFormulario(Me)
End Sub











Private Sub SeteoGrilla()
With MSFlexGrid1
    .Cols = 6
    .Rows = 1
    .ColWidth(0) = 30
    .ColWidth(1) = 1500
    .ColWidth(2) = 1500
    .ColWidth(3) = 1500
    .ColWidth(4) = 0
    .ColWidth(5) = 0
    

    '.ColAlignment(1) = 0
    '.ColAlignment(2) = 1
    .ColAlignment(3) = 7
    '.ColAlignment(4) = 1
    '.ColAlignment(5) = 1

    .Row = 0
    .Col = 1
    .Text = "Año"
    
    .Col = 2
    .Text = "Mes"

    .Col = 3
    .Text = "Total"
    


End With
End Sub




Private Sub Form_Unload(Cancel As Integer)

    On Error Resume Next
    Conn.Close


End Sub








Private Function aplicaremitos()

Dim sql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset


Dim fdesde As String
Dim fhasta As String



fdesde = Me.CmbAno.Text & "/" & Me.CmbMes.Text

fhasta = Me.CmbAno.Text & "/" & Me.CmbMeshasta.Text


'MesAnio: Formato(Ctacte.Fecha,'aaaa/mm')

sql = " SELECT Format(Ctacte.Fecha,'yyyy/mm') AS MesAnio, Ctacte.Codigo, Ctacte.Nombre, Sum(Ctacte.Total) AS SumaDeTotal, Ctacte.Anulado " & _
      " From Ctacte " & _
      " GROUP BY Format(Ctacte.Fecha,'yyyy/mm'), Ctacte.Codigo, Ctacte.Nombre, Ctacte.Anulado " & _
      " HAVING ( ((Format(Ctacte.Fecha,'yyyy/mm')) Between '" & fdesde & "' And  '" & fhasta & "' ) AND ((Ctacte.Codigo)=0) AND ((Ctacte.Nombre)='Cierre Z') AND ((Ctacte.Anulado)=False) ) " & _
      " ORDER BY Format(Ctacte.Fecha,'yyyy/mm')"

rs.Open sql, Conn, adLockOptimistic

If (rs.EOF And rs.BOF) = False Then
    rs.MoveFirst
    Do While Not rs.EOF
        Me.MSFlexGrid1.AddItem ""
        Me.MSFlexGrid1.TextMatrix(Me.MSFlexGrid1.Rows - 1, 1) = Format(rs!MesAnio, "yyyy")
        Me.MSFlexGrid1.TextMatrix(Me.MSFlexGrid1.Rows - 1, 2) = Format(rs!MesAnio, "mm")
        Me.MSFlexGrid1.TextMatrix(Me.MSFlexGrid1.Rows - 1, 3) = Format(rs!SumaDeTotal, fmtNro)
        rs.MoveNext
    Loop
End If

rs.Close


End Function


















Private Sub IMPRIMIR()

Dim nDesp As Long
Dim sTemp As String
Dim lPrintHeader As Boolean

Printer.PaperSize = vbPRPSA4
Printer.ScaleMode = vbCentimeters


Printer.Font.Bold = False
Printer.FontName = "Times New Roman"
Printer.FontSize = 12

lPrintHeader = True

'.Row = 0
'.Col = 1
'.Text = "Año"
'.Col = 2
'.Text = "Mes"
'.Col = 3
'.Text = "Total"

For nDesp = 1 To Me.MSFlexGrid1.Rows - 1
    If lPrintHeader Then
        Encabpendiente
        lPrintHeader = False
    End If
    Printer.FontBold = False
    
    
    sTemp = MSFlexGrid1.TextMatrix(nDesp, 1)
    Printer.CurrentX = 1
    Printer.Print sTemp;
        
    sTemp = MSFlexGrid1.TextMatrix(nDesp, 2)
    Printer.CurrentX = 3
    Printer.Print sTemp;
    
    sTemp = MSFlexGrid1.TextMatrix(nDesp, 3)
    Printer.CurrentX = 5
    Printer.Print sTemp
    
    If (Printer.Height - Printer.CurrentY) <= (4) Then
        Printer.Print
        Printer.Print
        lPrintHeader = True
        Printer.NewPage
    End If
    
Next

Printer.Print

Printer.CurrentX = 1
Printer.Print Repite("=", 80)



Printer.EndDoc


End Sub




Private Sub Encabpendiente()

    Dim sTemp As String

    Printer.PaperSize = vbPRPSA4
    Printer.ScaleMode = vbCentimeters
    Printer.Font.Underline = False
    


    Printer.FontName = "Times New Roman"
    Printer.FontSize = 12

    Printer.CurrentX = 17
    Printer.CurrentY = 0
    Printer.Print "Página Nº " & Printer.Page

    Printer.FontSize = 16
    Printer.FontBold = True

    Printer.CurrentX = 1  '(Printer.Width - Printer.TextWidth("LISTADO DE CIERREZ")) / 2
    Printer.CurrentY = 2
    Printer.Print "LISTADO DE CIERREZ"

    Printer.FontSize = 11
    Printer.FontBold = False

    Printer.CurrentY = 3
    Printer.CurrentX = 1
    'Printer.Print FormInsumo.LabCodigo.Caption & " - " & FormInsumo.LabDesc.Caption

    
    Printer.FontBold = False
    
    Printer.CurrentY = 4.5
    Printer.CurrentX = 1
    Printer.Print "Anio";
    
    Printer.CurrentX = 3
    Printer.Print "MES";

    Printer.CurrentX = 5
    Printer.Print "TOTAL"

    
    Printer.CurrentX = 1
    Printer.Print Repite("=", 80)

End Sub









Function Repite(Cad, Cant)
'Repite un caracter tantas veces como se especifique

    Dim a As Integer
    Dim Línea As String

    For a = 1 To Cant
        Línea = Línea + Cad
    Next a
    Repite = Línea

End Function





