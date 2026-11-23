VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form FormCTACTECLIENTESProgpeg 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cuenta Corriente"
   ClientHeight    =   8235
   ClientLeft      =   1110
   ClientTop       =   2670
   ClientWidth     =   15645
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8235
   ScaleWidth      =   15645
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      Height          =   495
      Left            =   16800
      TabIndex        =   16
      Top             =   2760
      Width           =   2535
   End
   Begin VB.Frame Frame2 
      Height          =   5895
      Left            =   0
      TabIndex        =   13
      Top             =   1440
      Width           =   15255
      Begin MSFlexGridLib.MSFlexGrid gridCtaCte 
         Height          =   5355
         Left            =   120
         TabIndex        =   14
         Top             =   240
         Width           =   14895
         _ExtentX        =   26273
         _ExtentY        =   9446
         _Version        =   393216
         Rows            =   100
         Cols            =   7
         BackColorBkg    =   16777215
         GridLines       =   0
         MergeCells      =   3
         AllowUserResizing=   1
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
   End
   Begin VB.Frame Frame1 
      Height          =   1455
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   15255
      Begin VB.CommandButton btnOk 
         Caption         =   "Buscar"
         Height          =   795
         Left            =   10800
         Picture         =   "FormCTACTECLIENTESProgpeg.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   360
         Width           =   1035
      End
      Begin VB.CommandButton btnImprimir 
         Caption         =   "Imprimir"
         Height          =   795
         Left            =   11880
         Picture         =   "FormCTACTECLIENTESProgpeg.frx":05FD
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   360
         Width           =   1035
      End
      Begin VB.CommandButton btnCancelar 
         Cancel          =   -1  'True
         Caption         =   "Cerrar"
         Height          =   795
         Left            =   12960
         Picture         =   "FormCTACTECLIENTESProgpeg.frx":22F7
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   360
         Width           =   1050
      End
      Begin VB.TextBox TextFechaDesde 
         Height          =   285
         Left            =   120
         TabIndex        =   4
         Top             =   420
         Width           =   1275
      End
      Begin VB.TextBox TextFechaHasta 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   1560
         TabIndex        =   3
         Top             =   420
         Width           =   1275
      End
      Begin VB.CommandButton btnquitarnombre 
         Height          =   315
         Left            =   6240
         Picture         =   "FormCTACTECLIENTESProgpeg.frx":2441
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   1080
         Width           =   375
      End
      Begin VB.CommandButton btnaddcliente 
         Caption         =   "...."
         Height          =   315
         Left            =   5880
         TabIndex        =   1
         Top             =   1080
         Width           =   375
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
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
         Height          =   255
         Left            =   120
         TabIndex        =   12
         Top             =   180
         Width           =   1455
      End
      Begin VB.Label Label2 
         Appearance      =   0  'Flat
         BackColor       =   &H00808080&
         BackStyle       =   0  'Transparent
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
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   1620
         TabIndex        =   11
         Top             =   180
         Width           =   1455
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Cliente"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   10
         Top             =   780
         Width           =   1575
      End
      Begin VB.Label lblnombrecliente 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   960
         TabIndex        =   9
         Top             =   1080
         Width           =   4935
      End
      Begin VB.Label lblcodcliente 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   120
         TabIndex        =   8
         Top             =   1080
         Width           =   855
      End
   End
   Begin VB.Image Image1 
      Height          =   480
      Left            =   8880
      Picture         =   "FormCTACTECLIENTESProgpeg.frx":29CB
      Top             =   8040
      Width           =   480
   End
   Begin VB.Label lblflato 
      BorderStyle     =   1  'Fixed Single
      Height          =   735
      Left            =   17280
      TabIndex        =   15
      Top             =   840
      Width           =   1575
   End
   Begin VB.Menu fc 
      Caption         =   "Facturas"
   End
   Begin VB.Menu NC 
      Caption         =   "NCredito"
   End
   Begin VB.Menu ND 
      Caption         =   "NDebito"
   End
   Begin VB.Menu RC 
      Caption         =   "Recibos"
   End
   Begin VB.Menu compensado 
      Caption         =   "Compensación"
   End
End
Attribute VB_Name = "FormCTACTECLIENTESProgpeg"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Option Explicit


Dim Y As Single
Dim nLinea As Long
Const cColorBarra = &H8000000F
Dim conn As New ADODB.Connection


Dim IDDcte As Long


Dim BLSTR As String


Dim s As Integer






Private Sub Header()

Y = 0
With Printer
    'encabezado
    .Font.Size = 14
    .CurrentX = 0.5
    .CurrentY = Y
    
    .FontBold = True
    'Printer.Print "Proton"
    Y = Y + 1
    .CurrentX = 17.5
    .CurrentY = Y
    .Font.Size = 8
    Printer.Print "Página: " & Printer.Page
    Y = Y + 1
    .Font.Size = 10
    .CurrentX = 0.5
    .CurrentY = Y
    .FontBold = True
    Printer.Print "Cuenta Corriente desde: " & TextFechaDesde.Text & " hasta " & TextFechaHasta.Text
    Y = Y + 1
    .CurrentX = 0.5
    .CurrentY = Y
    Printer.Print "Cliente: " & Me.lblnombrecliente.Caption & " - " & Me.lblcodcliente.Caption
    Y = Y + 1
    .CurrentX = 0.5
    .CurrentY = Y
    .FontBold = True
   Printer.Line (0, Y)-(.ScaleWidth, Y)
    Y = Y + 0.5
    'cuerpo
    .CurrentX = 2
    .CurrentY = Y
    Printer.Print "Fecha"
    .CurrentX = 4
    .CurrentY = Y
    Printer.Print "Comprobante"
    .CurrentX = 6.7
    .CurrentY = Y
    Printer.Print "Nº Comprobante"
    .CurrentX = 11
    .CurrentY = Y
    Printer.Print "Debe"
    .CurrentX = 14
    .CurrentY = Y
    Printer.Print "Haber"
    .CurrentX = 17
    .CurrentY = Y
    Printer.Print "Saldo"
    Y = Y + 0.5
    Printer.Line (0, Y)-(.ScaleWidth, Y)
    Y = Y + 0.3
End With

End Sub
Private Sub Ejecutar()

Dim Saldo As Double
Dim sql As String
Dim mpagado As Double

Dim IDx As Long
Dim cuenta As Long


'Dim rs As New ADODB.Recordset
'Set rs = New ADODB.Recordset


Dim rs As New ADODB.Recordset
Dim cmd As New ADODB.Command
Set cmd = New ADODB.Command

Dim comprobante As String
gridCtaCte.Rows = 1

Saldo = 0
mpagado = 0
IDx = 0
cuenta = 0


If IsDate(TextFechaDesde.Text) And IsDate(TextFechaHasta.Text) Then
    With cmd
        .ActiveConnection = conn
        .CommandType = adCmdStoredProc
        .CommandText = "sp_CtaCte_Consultar"

        .Parameters.Append .CreateParameter("@FechaDesde", adVarChar, adParamInput, 8, FToAAAAmmddSP(TextFechaDesde.Text))
        .Parameters.Append .CreateParameter("@FechaHasta", adVarChar, adParamInput, 8, FToAAAAmmddSP(TextFechaHasta.Text))
        .Parameters.Append .CreateParameter("@IDCliente", adInteger, adParamInput, , IDDcte)
    End With
    rs.Open cmd
    
    If (rs.BOF And rs.EOF) = False Then
        Do While Not rs.EOF
            With gridCtaCte
                If IDx = rs.Fields!Id Then
                    .ColWidth(cuenta) = 1470
                    .ColWidth(cuenta + 1) = 1080
                    
                    If IsNull(rs.Fields!rcFechaRecibo) Then
                        .TextMatrix(.Rows - 1, cuenta) = IIf(IsNull(rs.Fields!rcNroSuc) = False, rs.Fields!rcNroSuc & " - " & rs.Fields!rcNroCompbte, "")
                    Else
                        .TextMatrix(.Rows - 1, cuenta) = IIf(IsNull(rs.Fields!rcNroSuc) = False, rs.Fields!rcNroSuc & " - " & rs.Fields!rcNroCompbte & "  " & rs.Fields!rcFechaRecibo & " (" & DateDiff("d", Format(rs.Fields!fecha, "DD/MM/YYYY"), Format(rs.Fields!rcFechaRecibo, "DD/MM/YYYY")) & ")", "")
                    End If
                    
                    .TextMatrix(.Rows - 1, cuenta + 1) = Format(IIf(IsNull(rs!rcpagado), 0, rs!rcpagado), fmtIMPORTE2)
                    .TextMatrix(.Rows - 1, 18) = Format(CDbl(.TextMatrix(.Rows - 1, 18)) - CDbl(.TextMatrix(.Rows - 1, cuenta + 1)), fmtIMPORTE2)
                    
                    
                    
                    cuenta = cuenta + 2
                
                Else
                    
                    
                    
                    
                     cuenta = 7
                    
                    .Rows = .Rows + 1
                    
                    
                    .TextMatrix(.Rows - 1, 0) = rs!Id
                    .TextMatrix(.Rows - 1, 1) = IIf(IsNull(rs!Idcompbte), 0, rs!Idcompbte)
                    .TextMatrix(.Rows - 1, 2) = rs.Fields("Fecha")
                    .TextMatrix(.Rows - 1, 3) = rs!Nombre
                    .TextMatrix(.Rows - 1, 4) = IIf(rs!nTipo = "PRE", "PRE", rs!nTipo & rs!letra) & " " & rs!NroSuc & " - " & rs!nrocompbte
                    .TextMatrix(.Rows - 1, 5) = Format(rs!total, fmtIMPORTE2)
                    '.TextMatrix(.Rows - 1, 6) = IIf(IsNull(rs.Fields("Factxreci.NroSuc")) = False, "RC" & " " & rs.Fields("Factxreci.NroSuc") & " - " & rs.Fields("Factxreci.NroCompbte"), "")
                    '.TextMatrix(.Rows - 1, 6) = IIf(IsNull(rs.Fields("Factxreci.NroSuc")) = False, rs.Fields("Factxreci.NroSuc") & " - " & rs.Fields("Factxreci.NroCompbte"), "")
                    
                    If IsNull(rs!rcNroSuc) And IsNull(rs!rcFechaRecibo) Then
                        .TextMatrix(.Rows - 1, 6) = ""
                    
                    ElseIf IsNull(rs!rcFechaRecibo) Then
                         
                         .TextMatrix(.Rows - 1, 6) = IIf(IsNull(rs!rcNroSuc) = False, rs!rcNroSuc & " - " & rs!rcNroCompbte, "")
                    
                    Else
                        .TextMatrix(.Rows - 1, 6) = IIf(IsNull(rs!rcNroSuc) = False, rs!rcNroSuc & " - " & rs!rcNroCompbte & "  " & rs!rcFechaRecibo & " (" & DateDiff("d", Format(rs.Fields("Fecha"), "DD/MM/YYYY"), Format(rs!rcFechaRecibo, "DD/MM/YYYY")) & ")", "")
                    End If
                    
                    .TextMatrix(.Rows - 1, 7) = Format(IIf(IsNull(rs!rcpagado), "", rs!rcpagado), fmtIMPORTE2)
                    If IsNumeric(.TextMatrix(.Rows - 1, 7)) Then
                        .TextMatrix(.Rows - 1, 18) = Format(CDbl(.TextMatrix(.Rows - 1, 5)) - CDbl(.TextMatrix(.Rows - 1, 7)), fmtIMPORTE2)
                    Else
                        .TextMatrix(.Rows - 1, 18) = Format(CDbl(.TextMatrix(.Rows - 1, 5)), fmtIMPORTE2)
                    End If
                    
                    
                    cuenta = cuenta + 1
                    
                    
                    
                    
                End If
            End With
            IDx = rs.Fields!Id
            
            rs.MoveNext
        
        Loop
        
        'gridCtaCte.Rows = gridCtaCte.Rows + 1
        'gridCtaCte.TextMatrix(gridCtaCte.Rows - 1, 18) = Format(saldo, fmtIMPORTE2)
    
    End If
    rs.Close
End If






cuenta = 0
Saldo = 0

s = 0

With gridCtaCte
    For cuenta = 1 To .Rows - 1
        If IsNumeric(.TextMatrix(cuenta, 18)) Then
            If CDbl(.TextMatrix(cuenta, 18)) > 0 Then
                For s = 0 To 18
                    .Row = cuenta
                    .Col = s
                    .CellFontBold = True
                    
                    
                    .CellForeColor = &HFF&
                    
                    '.CellForeColor = &H8080FF
                    
                    '.CellBackColor = vbCyan
                    
                    '&H000000FF&
                    
                    
                Next s
            End If
        End If
    Next cuenta
End With







cuenta = 0
Saldo = 0
With gridCtaCte
    For cuenta = 1 To .Rows - 1
        If IsNumeric(.TextMatrix(cuenta, 18)) Then
            Saldo = Saldo + CDbl(.TextMatrix(cuenta, 18))
        End If
    Next cuenta
End With


With gridCtaCte
    gridCtaCte.Rows = gridCtaCte.Rows + 1
    gridCtaCte.TextMatrix(gridCtaCte.Rows - 1, 18) = Format(Saldo, fmtIMPORTE2)

    .Row = gridCtaCte.Rows - 1
    .Col = 18
    .CellFontBold = True
    '.CellForeColor = &HFF&
    '.CellForeColor = &H8080FF
    .CellBackColor = vbCyan
    '&H000000FF&
    
    
End With


End Sub

Private Sub btnaddcliente_Click()

OPIMPRIMIR = ""
OPIMPRIMIR = "CONSCLICTACTEPG"
frmBUSCLIENTES.Show vbModal
OPIMPRIMIR = ""


End Sub

Private Sub btnCancelar_Click()
Unload Me
End Sub

Private Sub BtnImprimir_Click()

Call ImprimirListado


End Sub

Private Sub btnOk_Click()
If Not Me.lblcodcliente.Caption = "" Then
    MousePointer = vbHourglass
    
    Call InitGrid
    Call Ejecutar
    MousePointer = vbNormal
    BtnImprimir.Enabled = True
End If
End Sub


Private Sub btnquitarnombre_Click()

lblcodcliente.Caption = ""
lblnombrecliente.Caption = ""

IDDcte = 0

TextFechaDesde.Text = Format(Date - 60, "dd/mm/yyyy")
TextFechaHasta.Text = Format(Date, "dd/mm/yyyy")
Call InitGrid

End Sub

Private Sub Command1_Click()

s = 0


With Me.gridCtaCte
    For s = 0 To 11
        .Row = 0
        .Col = s
        MsgBox .ColWidth(s)
    Next s
End With

End Sub

Private Sub compensado_Click()


On Error Resume Next

frmimputacionesCLIENTES.Show vbModal



End Sub

Private Sub fc_Click()

On Error Resume Next


FormFac.Show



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

Call InitGrid


TextFechaDesde.Text = "01/09/2014"       'Format(Date - 60, "dd/mm/yyyy")
TextFechaHasta.Text = Format(Date, "dd/mm/yyyy")
Call CenterWin(Me)




    Call PieDeFormulario(Me)
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)
lblflato.Caption = ""
End Sub


Private Sub Form_Unload(Cancel As Integer)

    On Error Resume Next
    conn.Close


End Sub

Private Sub gridCtaCte_DblClick()



If Me.gridCtaCte.TextMatrix(Me.gridCtaCte.RowSel, 3) = "Factura" Then
    
    FormFac.lblidbusctacte.Caption = gridCtaCte.TextMatrix(Me.gridCtaCte.RowSel, 0)
    FormFac.lblOrigen.Caption = "cta_cte"
    FormFac.Show vbModal

ElseIf Me.gridCtaCte.TextMatrix(Me.gridCtaCte.RowSel, 3) = "Recibo" Then
    
    FormRECIBOS.lblidbusctacte.Caption = gridCtaCte.TextMatrix(Me.gridCtaCte.RowSel, 0)
    FormRECIBOS.lblOrigen.Caption = "cta_cte"
    FormRECIBOS.Show vbModal
    

ElseIf Me.gridCtaCte.TextMatrix(Me.gridCtaCte.RowSel, 3) = "Nota de Débito" Then



ElseIf Me.gridCtaCte.TextMatrix(Me.gridCtaCte.RowSel, 3) = "Nota de Crédito" Then



End If




End Sub

Private Sub lblflato_Click()
    
    'lblflato.BorderStyle = IIf(lblflato.BorderStyle = 0, 1, 0)
    
    
    If lblflato.BorderStyle = 1 Then
        lblflato.BorderStyle = 0
        BackColor = &H8000000F
    Else
        lblflato.BorderStyle = 1
        BackColor = &H80&
    End If

    
    
End Sub

Private Sub lblflato_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)
    lblflato.Caption = "*"
End Sub

Private Sub NC_Click()


On Error Resume Next

FormNOTASDECREDITOS.Show



End Sub

Private Sub RC_Click()

On Error Resume Next

FormRECIBOS.Show

End Sub

Private Sub TextFechaDesde_KeyPress(KeyAscii As Integer)
    KeyAscii = fmtFecha(TextFechaDesde, KeyAscii)
End Sub

Private Sub TextFechaHasta_KeyPress(KeyAscii As Integer)
    KeyAscii = fmtFecha(TextFechaHasta, KeyAscii)
End Sub

Private Sub InitGrid()

s = 0
    
    
    With gridCtaCte
        .Rows = 1
        .Cols = 19
        
        
        '.MergeCol(2) = True
        .MergeCol(3) = True
        .MergeCol(4) = True
        .MergeCol(5) = True
        .MergeRow(0) = True

        
        
        
        
        
        .ColWidth(0) = 0   'pongo ID
        .ColWidth(1) = 0
        .ColWidth(2) = 1150
        .ColWidth(3) = 0
        .ColWidth(4) = 2000
        .ColWidth(5) = 1080
        .ColWidth(6) = 1470
        .ColWidth(7) = 1080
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
        
        
        .ColWidth(18) = 1400
        
        
        
        
        
        .TextMatrix(0, 1) = ""
        .TextMatrix(0, 2) = "Fecha"
        .TextMatrix(0, 3) = "Cliente"
        .TextMatrix(0, 4) = "Comprobante"
        .TextMatrix(0, 5) = "Importe"
        
        .TextMatrix(0, 6) = "Recibo"
        .TextMatrix(0, 7) = "Pagado"
        
        .TextMatrix(0, 8) = "Recibo"
        .TextMatrix(0, 9) = "Pagado"
        
        .TextMatrix(0, 10) = "Recibo"
        .TextMatrix(0, 11) = "Pagado"
        
        
        .TextMatrix(0, 12) = "Recibo"
        .TextMatrix(0, 13) = "Pagado"
        
        .TextMatrix(0, 14) = "Recibo"
        .TextMatrix(0, 15) = "Pagado"
        
        .TextMatrix(0, 16) = "Recibo"
        .TextMatrix(0, 17) = "Pagado"
        
        
        
        
        
        
        .TextMatrix(0, 18) = "Saldo"
        
        
        
        
        .ColAlignment(5) = 7
        .ColAlignment(6) = 1
        .ColAlignment(7) = 7
        .ColAlignment(8) = 1
        .ColAlignment(9) = 7
        .ColAlignment(10) = 1
        .ColAlignment(11) = 7
        .ColAlignment(12) = 1
        .ColAlignment(13) = 7
        .ColAlignment(14) = 1
        .ColAlignment(15) = 7
        .ColAlignment(16) = 1
        .ColAlignment(17) = 7
        
        .ColAlignment(18) = 7
        
    
    
        For s = 0 To 18
            .Row = 0
            .Col = s
            .CellFontBold = True
            .CellBackColor = vbCyan
        Next s

    
    
    
    
    
    
    
    End With


        '.TextMatrix(0, 0) = ""
        '.TextMatrix(0, 1) = "Fecha"
        '.TextMatrix(0, 2) = "Tipo"
        '.TextMatrix(0, 3) = "Nro. "
        '.TextMatrix(0, 4) = "Vto"
        '.TextMatrix(0, 5) = "Importe"
        '.TextMatrix(0, 6) = "A cobrar"
        '.TextMatrix(0, 7) = "Des.Pto.P."
        '.TextMatrix(0, 8) = "C/Desc"
        '.TextMatrix(0, 9) = "Cobrado"
        '.TextMatrix(0, 10) = "% Vend."
        '.TextMatrix(0, 11) = "Imp. Vend."
        '.TextMatrix(0, 12) = "Cod Vend" ' no visible


End Sub

Private Function GetLeftName(SS As String) As String
Dim nDesp As Integer
    GetLeftName = SS
    For nDesp = Len(SS) To 1 Step -1
        If InStr(SS, "-") > 0 Then
            GetLeftName = RTrim(Left(SS, InStr(SS, "-") - 1))
            Exit For
        End If
    Next
End Function


Public Function CLIENTEPARABUSQ(nrocliente As Long)
    Dim sql As String
    Dim rs As New ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    'rs.Open sql, Conn, adLockOptimistic
    'rs.Close
    
    
    IDDcte = 0
    
    sql = " SELECT  *  From Clientes WHERE  Clientes.id = " & nrocliente
    rs.Open sql, conn, adLockOptimistic
    
    If (rs.BOF And rs.EOF) = False Then
        If Not IsNull(rs.Fields("RazonSoc").Value) Then
            Me.lblcodcliente.Caption = rs.Fields("CodCli").Value
            Me.lblnombrecliente.Caption = rs.Fields("RazonSoc").Value
            
            IDDcte = nrocliente
            
        End If
    End If
    
    rs.Close
End Function






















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


Printer.Orientation = 2
Printer.PaperSize = vbPRPSA4
Printer.ScaleMode = vbCentimeters


BLSTR = "                                                                                            "

lPrintHeader = True
    
If lPrintHeader Then
    Call PrintHeadMAC
    lPrintHeader = False
End If
    

With Me.gridCtaCte
    For nDesp = 1 To .Rows - 1
        
        If lPrintHeader Then
            Call PrintHeadMAC
            lPrintHeader = False
        End If
        
        Printer.FontBold = False
        Printer.Font.Bold = False
        Printer.Font.Size = 8
        Printer.Font.Name = "Tahoma"
        
        For gcol = 2 To .Cols - 1
            If .ColWidth(gcol) / 620 > 0 Then
                If gcol = 2 Then
                    Printer.CurrentX = 0
                    Printer.Print .TextMatrix(nDesp, gcol);
                ElseIf gcol = 5 Or gcol = 7 Or gcol = 9 Or gcol = 11 Or gcol = 13 Or gcol = 15 Or gcol = 17 Then
                    aux = Right("00,000.00", Len(Format(.TextMatrix(nDesp, gcol), "#,##0.00")))
                    Printer.CurrentX = Printcol + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
                    Printer.Print Format(.TextMatrix(nDesp, gcol), "#,##0.00");
                ElseIf gcol = .Cols - 1 Then
                    aux = Right("00,000.00", Len(Format(.TextMatrix(nDesp, gcol), "#,##0.00")))
                    Printer.CurrentX = Printcol + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
                    Printer.Print Format(.TextMatrix(nDesp, gcol), "#,##0.00")
                Else
                    Printer.CurrentX = Printcol
                    Printer.Print .TextMatrix(nDesp, gcol);
                End If
            End If
            Printcol = Printcol + (.ColWidth(gcol) / 620)
        Next gcol
        Printcol = 0
        
        'If (Printer.Height - Printer.CurrentY) <= (16810) Then
        
        If (Printer.Height - Printer.CurrentY) <= (11886) Then
        
        
            lPrintHeader = True
            Printer.NewPage
        End If
    
    Next nDesp

End With




Printer.EndDoc



End Sub









Private Sub PrintHeadMAC()


Dim sTitulo As String
    
Dim nDesp As Long
Dim gcol As Long
Dim Printcol As Double


Printer.PaperSize = vbPRPSA4
Printer.ScaleMode = vbCentimeters
Printer.Orientation = 2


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





Printer.Print "Informe de cuenta corriente"
Printer.Print Me.lblcodcliente.Caption & " - " & Me.lblnombrecliente.Caption

Printer.Print "Fecha desde:  " & TextFechaDesde.Text & "  " & " Hasta  " & TextFechaHasta.Text

Printer.FontSize = 8
Printer.CurrentY = Printer.CurrentY + 0.4
Printer.Line (0, Printer.CurrentY)-(Printer.ScaleWidth, Printer.CurrentY)

    
Printer.CurrentY = Printer.CurrentY + 0.2

With gridCtaCte
    For nDesp = 0 To 0
        Printer.FontBold = False
        Printer.Font.Bold = False
        Printer.Font.Size = 8
        Printer.Font.Name = "Tahoma"
        
        
        For gcol = 2 To .Cols - 1
            If .ColWidth(gcol) / 620 > 0 Then
                If gcol = 2 Then
                    Printer.CurrentX = 0
                    Printer.Print UCase(.TextMatrix(nDesp, gcol));
                ElseIf gcol = 5 Or gcol = 7 Or gcol = 9 Or gcol = 11 Or gcol = 13 Or gcol = 15 Or gcol = 17 Then
                    aux = Right("00000000", Len(Format(.TextMatrix(nDesp, gcol), "########")))
                    Printer.CurrentX = Printcol + Printer.TextWidth("00000000") - Printer.TextWidth(aux)
                    Printer.Print Format(.TextMatrix(nDesp, gcol), "########");
                ElseIf gcol = .Cols - 1 Then
                    aux = Right("000000000", Len(Format(.TextMatrix(nDesp, gcol), "#########")))
                    Printer.CurrentX = Printcol + Printer.TextWidth("000000000") - Printer.TextWidth(aux)
                    Printer.Print Format(.TextMatrix(nDesp, gcol), "#########")
                Else
                    Printer.CurrentX = Printcol
                    Printer.Print UCase(.TextMatrix(nDesp, gcol));
                End If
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























