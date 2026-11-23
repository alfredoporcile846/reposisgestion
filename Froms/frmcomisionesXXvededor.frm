VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmcomisionesXXvededor 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Comisiones por vendedor (Cobranzas)"
   ClientHeight    =   7995
   ClientLeft      =   645
   ClientTop       =   3120
   ClientWidth     =   12315
   Icon            =   "frmcomisionesXXvededor.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7995
   ScaleWidth      =   12315
   Begin VB.Frame Frame1 
      Height          =   1095
      Left            =   6480
      TabIndex        =   6
      Top             =   6120
      Width           =   5775
      Begin VB.CommandButton btnSalir 
         Cancel          =   -1  'True
         Caption         =   "Salir"
         Height          =   735
         Left            =   4560
         Picture         =   "frmcomisionesXXvededor.frx":0442
         Style           =   1  'Graphical
         TabIndex        =   9
         ToolTipText     =   "Sale de la consulta de Stock"
         Top             =   240
         Width           =   855
      End
      Begin VB.CommandButton btnImprimir 
         Caption         =   "&Imprimir"
         Height          =   735
         Left            =   3600
         Picture         =   "frmcomisionesXXvededor.frx":0884
         Style           =   1  'Graphical
         TabIndex        =   8
         ToolTipText     =   "Imprime el Listado de estado de stock mostrado en pantalla"
         Top             =   240
         Width           =   855
      End
      Begin VB.CommandButton BtnexpExcel 
         Caption         =   "&Excel"
         Height          =   735
         Left            =   2760
         Picture         =   "frmcomisionesXXvededor.frx":0CC6
         Style           =   1  'Graphical
         TabIndex        =   7
         ToolTipText     =   "Exporta el listado a un archivo de Excel"
         Top             =   240
         Width           =   855
      End
      Begin VB.Label Label10 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Saldo total:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   8160
         TabIndex        =   13
         Top             =   4200
         Visible         =   0   'False
         Width           =   990
      End
      Begin VB.Label lblcanttotal 
         AutoSize        =   -1  'True
         Caption         =   "0.00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   10800
         TabIndex        =   12
         Top             =   3600
         Visible         =   0   'False
         Width           =   390
      End
      Begin VB.Label Label11 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Saldo total neto:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   2040
         TabIndex        =   11
         Top             =   3600
         Visible         =   0   'False
         Width           =   1500
      End
      Begin VB.Label lbltotalNETO 
         AutoSize        =   -1  'True
         Caption         =   "0.00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   4920
         TabIndex        =   10
         Top             =   3720
         Visible         =   0   'False
         Width           =   390
      End
   End
   Begin VB.Frame Frame3 
      Height          =   1215
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   12255
      Begin VB.ComboBox Cmbvendedor 
         Height          =   315
         Left            =   2880
         Style           =   2  'Dropdown List
         TabIndex        =   17
         Top             =   720
         Width           =   3495
      End
      Begin VB.CommandButton cmdConsultar 
         Caption         =   "&Consultar"
         Default         =   -1  'True
         Height          =   735
         Left            =   10560
         Picture         =   "frmcomisionesXXvededor.frx":1108
         Style           =   1  'Graphical
         TabIndex        =   16
         ToolTipText     =   "Realiza la consulta de estado de stock"
         Top             =   240
         Width           =   855
      End
      Begin VB.CommandButton btnLimpiar 
         Caption         =   "&Limpiar"
         Height          =   735
         Left            =   9720
         Picture         =   "frmcomisionesXXvededor.frx":242E
         Style           =   1  'Graphical
         TabIndex        =   15
         ToolTipText     =   "Limpia los combos para filtrar datos"
         Top             =   240
         Width           =   855
      End
      Begin MSComCtl2.DTPicker DTPicker2 
         Height          =   300
         Left            =   960
         TabIndex        =   2
         Top             =   720
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   529
         _Version        =   393216
         Format          =   120324097
         CurrentDate     =   38836
      End
      Begin MSComCtl2.DTPicker DTPicker1 
         Height          =   300
         Left            =   960
         TabIndex        =   3
         Top             =   240
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   529
         _Version        =   393216
         Format          =   120324097
         CurrentDate     =   38836
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Vendedor:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   2880
         TabIndex        =   18
         Top             =   480
         Width           =   1455
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Hasta"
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
         Left            =   240
         TabIndex        =   5
         Top             =   720
         Width           =   630
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Desde"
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
         Left            =   240
         TabIndex        =   4
         Top             =   240
         Width           =   705
      End
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Odenar por...."
      Height          =   315
      Left            =   13200
      TabIndex        =   0
      Top             =   3000
      Width           =   1095
   End
   Begin MSComDlg.CommonDialog Controles 
      Left            =   12360
      Top             =   8520
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MSFlexGridLib.MSFlexGrid Grd 
      Height          =   4815
      Left            =   0
      TabIndex        =   14
      Top             =   1200
      Width           =   12240
      _ExtentX        =   21590
      _ExtentY        =   8493
      _Version        =   393216
      FixedCols       =   0
      BackColorBkg    =   16777215
      AllowBigSelection=   0   'False
      GridLines       =   0
      GridLinesFixed  =   1
      AllowUserResizing=   1
   End
   Begin VB.Label lblflato 
      BorderStyle     =   1  'Fixed Single
      Height          =   495
      Left            =   480
      TabIndex        =   19
      Top             =   6120
      Width           =   2055
   End
End
Attribute VB_Name = "frmcomisionesXXvededor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim aux As String
Dim sqlord As String
Dim BL As String
Dim xordensql As String
Dim conn As New ADODB.Connection

Dim NombreArchivo As String

Dim BLSTR As String


Dim Idvendedor As Long



Private Sub BtnexpExcel_Click()

On Error GoTo cancelar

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
If Exportar_Excel(NombreArchivo, Grd) Then
    MsgBox " Datos exportados en " & NombreArchivo, vbInformation
End If


cancelar:
Exit Sub





End Sub

Private Sub BtnImprimir_Click()


Call ImprimirListado




End Sub

Private Sub btnLimpiar_Click()

Call Loadvendeor(Cmbvendedor)
Call ConfGrilla



End Sub

Private Sub btnSalir_Click()

Call Unload(Me)



End Sub

Private Sub Cmbvendedor_Click()

If Cmbvendedor.Text <> "Todos" Then
    Idvendedor = Cmbvendedor.ItemData(Cmbvendedor.ListIndex)
Else
    Idvendedor = 0
End If




End Sub

Private Sub cmdConsultar_Click()

Call ConfGrilla
Call loadbus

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
Call ConfGrilla

Call Loadvendeor(Me.Cmbvendedor)




Me.DTPicker1.Value = Date - 40

Me.DTPicker2.Value = Date



    Call PieDeFormulario(Me)
End Sub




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










Private Sub Form_Unload(Cancel As Integer)

    On Error Resume Next
    conn.Close


End Sub












Private Function ConfGrilla()
    Dim s As Integer
    With Me.Grd
        
        '.FixedCols = 0
        '.FixedCols = 1
        
        .CellFontSize = 8
        .Clear
        .Cols = 12
        
        '.FixedCols = 2

        .Rows = 1
        
        .ColWidth(0) = 0
        .ColWidth(1) = 0
        .ColWidth(2) = 1050
        .ColWidth(3) = 1100
        .ColWidth(4) = 1400
        .ColWidth(5) = 750
        .ColWidth(6) = 3450
        .ColWidth(7) = 1050
        .ColWidth(8) = 1020
        .ColWidth(9) = 0
        .ColWidth(10) = 0
        .ColWidth(11) = 0
        
        .TextMatrix(0, 0) = ""
        .TextMatrix(0, 1) = ""
        .TextMatrix(0, 2) = "Fecha"
        .TextMatrix(0, 3) = "Tipo"
        .TextMatrix(0, 4) = "Nro."
        .TextMatrix(0, 5) = "Cod Cli"
        .TextMatrix(0, 6) = "Cliente"
        .TextMatrix(0, 7) = "Total(RC)"
        .TextMatrix(0, 8) = "Arancel"
        
        .TextMatrix(0, 9) = ""
        .TextMatrix(0, 10) = ""
        .TextMatrix(0, 11) = ""
        
        '.TextMatrix(0, 12) = ""
        
        
        For s = 2 To 11
            .Row = 0
            .Col = s
            .CellFontBold = True
            .CellBackColor = vbCyan
        
        Next s
        
        
        .ColAlignment(7) = 7
        .ColAlignment(8) = 7
        
        .ColAlignment(9) = 7
        .ColAlignment(10) = 7
        .ColAlignment(11) = 7
        
        
        
        
        '.MergeCol(2) = True
        '.MergeCol(3) = True
        '.MergeCol(4) = True
        '.MergeCol(5) = True
        
        '.MergeRow(0) = True

        
        
    End With
    
End Function













Private Sub loadbus()
        
    
    Dim rs As New ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    Dim sql1 As String
    Dim sql As String
    Dim i0 As Integer
    
    sql = ""
    
    'lblcanttotal.Caption = 0
    'lbltotalNETO.Caption = 0
    
    
    Dim sumtotal As Double
    Dim sumcancelado As Double
    Dim sumiva As Double
    Dim sumsaldoss As Double
    
    
    
    
    sumtotal = 0
    sumcancelado = 0
    sumiva = 0
    sumsaldoss = 0

    
    
    
    
    
  If Me.lblflato.BorderStyle = 1 Then
    
    
    
    
  sql = " SELECT Ctacte.id, Ctacte.Fecha, Ctacte.Tipo, Ctacte.flato, Ctacte.Nrosuc, Ctacte.NroCompbte, Ctacte.Codigo, Ctacte.Nombre, Ctacte.VendFact, Ctacte.Total, Vendedor.comisionvta, [ctacte].[total]*([vendedor].[comisionvta]/100) AS Arancel " & _
        " FROM Ctacte INNER JOIN Vendedor ON Ctacte.VendFact = Vendedor.Id " & _
        " WHERE (((Ctacte.Fecha) Between     #" & Format(Me.DTPicker1.Value, "mm/dd/yyyy") & "#" & " and # " & Format(Me.DTPicker2.Value, "mm/dd/yyyy") & "# ) AND ((Ctacte.Tipo)=7)  AND ((Ctacte.Nrosuc)<>'0002')    AND ((Ctacte.VendFact)= " & Idvendedor & " )) " & _
        " ORDER BY Ctacte.Fecha, Ctacte.NroCompbte "

    
    
    
  Else
    
    
    
    
    
  sql = " SELECT Ctacte.id, Ctacte.Fecha, Ctacte.Tipo, Ctacte.flato, Ctacte.Nrosuc, Ctacte.NroCompbte, Ctacte.Codigo, Ctacte.Nombre, Ctacte.VendFact, Ctacte.Total, Vendedor.comisionvta, [ctacte].[total]*([vendedor].[comisionvta]/100) AS Arancel " & _
        " FROM Ctacte INNER JOIN Vendedor ON Ctacte.VendFact = Vendedor.Id " & _
        " WHERE (((Ctacte.Fecha) Between     #" & Format(Me.DTPicker1.Value, "mm/dd/yyyy") & "#" & " and # " & Format(Me.DTPicker2.Value, "mm/dd/yyyy") & "# )  AND ((Ctacte.flato) = 0) AND ((Ctacte.Tipo)=7)  AND ((Ctacte.Nrosuc)<>'0002')  AND ((Ctacte.VendFact)= " & Idvendedor & " )) " & _
        " ORDER BY Ctacte.Fecha, Ctacte.NroCompbte "

    
    
    
    
  End If
    
    
    
    
    
    rs.Open sql, conn, adLockOptimistic
    
    If (rs.BOF And rs.EOF) = False Then
        rs.MoveFirst
        Do While Not rs.EOF
            Me.Grd.AddItem ""
            i0 = i0 + 1
            
            Grd.TextMatrix(Grd.Rows - 1, 1) = "" 'i0
            Grd.TextMatrix(Grd.Rows - 1, 2) = rs.Fields!fecha
            Grd.TextMatrix(Grd.Rows - 1, 3) = "Recibo"
            Grd.TextMatrix(Grd.Rows - 1, 4) = rs.Fields!NroSuc & "-" & rs.Fields!nrocompbte
            Grd.TextMatrix(Grd.Rows - 1, 5) = rs.Fields!Codigo
            Grd.TextMatrix(Grd.Rows - 1, 6) = rs.Fields("Nombre")
            Grd.TextMatrix(Grd.Rows - 1, 7) = Format(rs.Fields!total, fmtIMPORTE2)
            Grd.TextMatrix(Grd.Rows - 1, 8) = Format(rs.Fields!Arancel, fmtIMPORTE2)
            
            
            sumtotal = sumtotal + CDbl(Grd.TextMatrix(Grd.Rows - 1, 7))
            sumsaldoss = sumsaldoss + CDbl(Grd.TextMatrix(Grd.Rows - 1, 8))
            
            rs.MoveNext
        Loop
    End If
    rs.Close
    
    
    
    Me.Grd.AddItem ""
    
    Grd.TextMatrix(Grd.Rows - 1, 7) = Format(sumtotal, fmtIMPORTE2)
    Grd.TextMatrix(Grd.Rows - 1, 8) = Format(sumsaldoss, fmtIMPORTE2)
    
    
    
    
                
                    

End Sub


















Private Sub ImprimirListado()

Dim nDesp As Long
Dim gcol As Long
Dim Printcol As Double

Dim sTemp As String
Dim lPrintHeader As Boolean


Dim aux As String



'If printerpdfsn = False Then
'    printerqueuso = printeractual
'Else
'    printerqueuso = "MagicPDF"
'End If
    
'Dim Prt As Printer
'' Establece la impresora que se utilizará para imprimir
'For Each Prt In Printers
'    If Prt.DeviceName = printerqueuso Then
'        Set Printer = Prt
'    End If
'Next


Printer.Orientation = 1
Printer.PaperSize = vbPRPSA4
Printer.ScaleMode = vbCentimeters


BLSTR = "                                                                                            "

lPrintHeader = True
    
If lPrintHeader Then
    Call PrintHeadMAC
    lPrintHeader = False
End If
    

With Me.Grd
    For nDesp = 1 To .Rows - 1
        
        If lPrintHeader Then
            Call PrintHeadMAC
            lPrintHeader = False
        End If
        
        Printer.FontBold = False
        Printer.Font.Bold = False
        Printer.Font.Size = 8
        Printer.Font.Name = "Tahoma"
        
        
        
        
        
                'aux = Right("00,000.00", Len(Format(gridDetalle.TextMatrix(nDesp, 10), "#,##0.00")))
                'Printer.CurrentX = 17.5 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
                'Printer.Print Format(gridDetalle.TextMatrix(nDesp, 10), "#,##0.00")

        
       ' If nDesp = .Rows - 1 Then
        
       '     Printer.Line (0, Printer.CurrentY + 0.2)-(Printer.ScaleWidth, Printer.CurrentY + 0.2)
       '     Printer.CurrentY = Printer.CurrentY + 0.2
       '     Printer.Font.Bold = True
       ' End If
        
        
        
        For gcol = 2 To .Cols - 1
            
            If gcol = 2 Then
                Printer.CurrentX = 0
                Printer.Print .TextMatrix(nDesp, gcol);
                
                'Printer.Print Left$(.TextMatrix(nDesp, gcol) & "" & BL$, 25);
            
            'ElseIf gcol = 6 Then
            '    Printer.CurrentX = Printcol
            '    Printer.Print Left$(.TextMatrix(nDesp, gcol) & "" & BL$, 25);
            
            
            ElseIf gcol > 6 And gcol < .Cols - 1 Then
            
                
                aux = Right("00,000.00", Len(Format(.TextMatrix(nDesp, gcol), "#,##0.00")))
                Printer.CurrentX = Printcol + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
                Printer.Print Format(.TextMatrix(nDesp, gcol), "#,##0.00");
                
            
            
            ElseIf gcol = .Cols - 1 Then
                
                'Printer.CurrentX = Printcol
                'Printer.Print  .TextMatrix(nDesp, gcol)
                
                aux = Right("00,000.00", Len(Format(.TextMatrix(nDesp, gcol), "#,##0.00")))
                Printer.CurrentX = Printcol + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
                Printer.Print Format(.TextMatrix(nDesp, gcol), "#,##0.00")
                
            
            
            
            
            
            
            Else
                Printer.CurrentX = Printcol
                Printer.Print .TextMatrix(nDesp, gcol);
            End If
            
            Printcol = Printcol + (.ColWidth(gcol) / 620)
        
        Next gcol
        
        Printcol = 0
        
        If (Printer.Height - Printer.CurrentY) <= (16810) Then
            lPrintHeader = True
            Printer.NewPage
        End If
    
    Next nDesp

End With




'Printer.Line (0, Printer.CurrentY + 0.2)-(Printer.ScaleWidth, Printer.CurrentY + 0.2)
'Printer.CurrentY = Printer.CurrentY + 0.2



'Printer.Font.Bold = True
'Printer.Font.Size = 8
'Printer.Font.Name = "Tahoma"



'Printer.CurrentX = 13
'Printer.Print "Neto negocio:";
'Printer.CurrentX = 16
'Printer.Print Me.lblNegocio.Caption


'Printer.CurrentX = 13
'Printer.Print "Neto exterior:";
'Printer.CurrentX = 16
'Printer.Print Me.lblExterior.Caption


'Printer.CurrentX = 13
'Printer.Print "Total:";
'Printer.CurrentX = 16
'Printer.Print Me.lbltotal



'Printer.Line (0, Printer.CurrentY + 0.2)-(Printer.ScaleWidth, Printer.CurrentY + 0.2)
'Printer.CurrentY = Printer.CurrentY + 0.2



Printer.EndDoc



End Sub









Private Sub PrintHeadMAC()


Dim sTitulo As String
    
Dim nDesp As Long
Dim gcol As Long
Dim Printcol As Double


Printer.PaperSize = vbPRPSA4
Printer.ScaleMode = vbCentimeters
Printer.Orientation = 1


Printer.FontName = "MS Sans Serif"
Printer.FontSize = 10
Printer.FontBold = True
    

Dim aux As String


'Printer.PaintPicture Picture1.Picture, 0, Printer.CurrentY, 1700, 700, , , 1500, 1000










Printer.CurrentY = Printer.CurrentY + 0.5

sTitulo = ""

Printer.CurrentX = (Printer.ScaleWidth - Printer.TextWidth(sTitulo)) / 2
Printer.FontUnderline = True
Printer.Print sTitulo;
    
Printer.FontUnderline = False


Printer.CurrentX = 17.5
Printer.Print "Pagina: " & Printer.Page





Printer.Print "Informe de Ventas y cobranzas"
Printer.Print "Fecha desde:  " & Me.DTPicker1.Value & "  " & " Hasta  " & Me.DTPicker2.Value



If Idvendedor > 0 Then
    Printer.CurrentX = 0
    Printer.Print "Vendedor: " & Me.Cmbvendedor.Text
End If





Printer.FontSize = 8
Printer.CurrentY = Printer.CurrentY + 0.4
Printer.Line (0, Printer.CurrentY)-(Printer.ScaleWidth, Printer.CurrentY)

    
Printer.CurrentY = Printer.CurrentY + 0.2

With Me.Grd
    For nDesp = 0 To 0
        Printer.FontBold = False
        Printer.Font.Bold = False
        Printer.Font.Size = 8
        Printer.Font.Name = "Tahoma"
        
        
        
        
        
        
        
        
        
        
        For gcol = 2 To .Cols - 1
            
            If gcol = 2 Then
                Printer.CurrentX = 0
                Printer.Print UCase(.TextMatrix(nDesp, gcol));
                'Printer.Print Left$(.TextMatrix(nDesp, gcol) & "" & BL$, 25);
            
            
            
            ElseIf gcol > 7 And gcol < .Cols - 1 Then
                
                'Printer.CurrentX = Printcol
                'Printer.Print UCase(.TextMatrix(nDesp, gcol))
                
                
                
                aux = Right("00000000", Len(Format(.TextMatrix(nDesp, gcol), "########")))
                Printer.CurrentX = Printcol + Printer.TextWidth("00000000") - Printer.TextWidth(aux)
                Printer.Print Format(.TextMatrix(nDesp, gcol), "########");

            
            
            
            
            ElseIf gcol = .Cols - 1 Then
                
                'Printer.CurrentX = Printcol
                'Printer.Print UCase(.TextMatrix(nDesp, gcol))
                
                
                aux = Right("000000000", Len(Format(.TextMatrix(nDesp, gcol), "#########")))
                Printer.CurrentX = Printcol + Printer.TextWidth("000000000") - Printer.TextWidth(aux)
                Printer.Print Format(.TextMatrix(nDesp, gcol), "#########")

            
            
            
            
            
            Else
                Printer.CurrentX = Printcol
                Printer.Print UCase(.TextMatrix(nDesp, gcol));
            End If
            
            Printcol = Printcol + (.ColWidth(gcol) / 620)
        
        Next gcol
        
        Printcol = 0
    
    Next nDesp
End With

Printer.FontSize = 8
Printer.CurrentY = Printer.CurrentY + 0.2
Printer.Line (0, Printer.CurrentY)-(Printer.ScaleWidth, Printer.CurrentY)

Printer.CurrentY = Printer.CurrentY + 0.2


    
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
          
        ' -- Bucle para Exportar los datos
        With FlexGrid
            For Fila = 1 To .Rows - 1
                For Columna = 0 To .Cols - 1
                    
                   
                    
                    o_Excel.Columns(Columna + 1).Select
                    o_Excel.Selection.NumberFormat = "@"
                    
                    o_Hoja.Cells(Fila, Columna + 1).Value = .TextMatrix(Fila, Columna)
                
                
                
                Next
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













