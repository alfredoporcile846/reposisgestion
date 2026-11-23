VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmCheques 
   Appearance      =   0  'Flat
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Registro de cheques"
   ClientHeight    =   7590
   ClientLeft      =   1245
   ClientTop       =   1800
   ClientWidth     =   14745
   FillColor       =   &H00C0C0C0&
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
   Icon            =   "Frmchequ.frx":0000
   LinkTopic       =   "frmCheques"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   7590
   ScaleWidth      =   14745
   Begin VB.CommandButton Command3 
      BackColor       =   &H80000005&
      Caption         =   "&Pagos"
      Height          =   375
      Left            =   2400
      TabIndex        =   25
      Top             =   6600
      Width           =   1215
   End
   Begin VB.CommandButton Command2 
      BackColor       =   &H80000005&
      Caption         =   "&Depositos"
      Height          =   375
      Left            =   1200
      TabIndex        =   24
      Top             =   6600
      Width           =   1215
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H80000005&
      Caption         =   "&Recibos"
      Height          =   375
      Left            =   0
      TabIndex        =   23
      Top             =   6600
      Width           =   1215
   End
   Begin VB.TextBox txtbanco 
      Height          =   285
      Left            =   6480
      TabIndex        =   22
      Top             =   240
      Width           =   2775
   End
   Begin VB.TextBox txtimporte 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   6720
      TabIndex        =   20
      Text            =   "0.00"
      Top             =   840
      Width           =   1455
   End
   Begin VB.TextBox txtnrointerno 
      Height          =   285
      Left            =   5400
      TabIndex        =   18
      Top             =   840
      Width           =   1215
   End
   Begin VB.TextBox txtnrocuit 
      Height          =   285
      Left            =   4560
      TabIndex        =   15
      Top             =   240
      Width           =   1815
   End
   Begin VB.TextBox txtnrocheque 
      Height          =   285
      Left            =   3120
      TabIndex        =   13
      Top             =   840
      Width           =   2175
   End
   Begin VB.TextBox txtfechadiferida 
      Height          =   285
      Left            =   3120
      TabIndex        =   11
      Top             =   240
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      Caption         =   "Fecha del cheque"
      Height          =   1095
      Left            =   0
      TabIndex        =   6
      Top             =   120
      Width           =   3015
      Begin VB.TextBox txtDesde 
         Height          =   285
         Left            =   120
         TabIndex        =   8
         Top             =   720
         Width           =   1215
      End
      Begin VB.TextBox txtHasta 
         Height          =   285
         Left            =   1560
         TabIndex        =   7
         Top             =   720
         Width           =   1215
      End
      Begin VB.Label Label1 
         Appearance      =   0  'Flat
         Caption         =   "Desde"
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   120
         TabIndex        =   10
         Top             =   480
         Width           =   1215
      End
      Begin VB.Label Label2 
         Appearance      =   0  'Flat
         Caption         =   "Hasta"
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   1560
         TabIndex        =   9
         Top             =   480
         Width           =   1215
      End
   End
   Begin MSFlexGridLib.MSFlexGrid grdcheques 
      Height          =   5055
      Left            =   0
      TabIndex        =   5
      Top             =   1440
      Width           =   14655
      _ExtentX        =   25850
      _ExtentY        =   8916
      _Version        =   393216
      BackColorBkg    =   16777215
      AllowUserResizing=   1
   End
   Begin VB.CheckBox chkSoloCartera 
      Appearance      =   0  'Flat
      Caption         =   "Ver solamente los que están en cartera"
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   0
      TabIndex        =   3
      Top             =   1200
      Width           =   3735
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H80000005&
      Caption         =   "&Imprimir"
      Height          =   375
      Left            =   12120
      TabIndex        =   2
      Top             =   6600
      Width           =   1215
   End
   Begin VB.CommandButton btnCerrar 
      BackColor       =   &H80000005&
      Cancel          =   -1  'True
      Caption         =   "Cerrar"
      Height          =   375
      Left            =   13440
      TabIndex        =   1
      Top             =   6600
      Width           =   1215
   End
   Begin VB.CommandButton btnVer 
      BackColor       =   &H80000005&
      Caption         =   "&Consultar"
      Height          =   615
      Left            =   13320
      TabIndex        =   0
      Top             =   240
      Width           =   1215
   End
   Begin VB.Label Label7 
      Appearance      =   0  'Flat
      Caption         =   "Importe"
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   6720
      TabIndex        =   21
      Top             =   600
      Width           =   1695
   End
   Begin VB.Label Label6 
      Appearance      =   0  'Flat
      Caption         =   "Nro Interno"
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   5400
      TabIndex        =   19
      Top             =   600
      Width           =   1695
   End
   Begin VB.Label Label16 
      AutoSize        =   -1  'True
      Caption         =   "Banco"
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
      Left            =   6480
      TabIndex        =   17
      Top             =   0
      Width           =   675
   End
   Begin VB.Label Label5 
      Appearance      =   0  'Flat
      Caption         =   "Nro de CUIT"
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   4680
      TabIndex        =   16
      Top             =   0
      Width           =   1695
   End
   Begin VB.Label Label4 
      Appearance      =   0  'Flat
      Caption         =   "Nro de Cheque"
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   3120
      TabIndex        =   14
      Top             =   600
      Width           =   1695
   End
   Begin VB.Label Label3 
      Appearance      =   0  'Flat
      Caption         =   "Fecha Diferida:"
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   3120
      TabIndex        =   12
      Top             =   0
      Width           =   1695
   End
   Begin VB.Label lblflato 
      Height          =   375
      Left            =   0
      TabIndex        =   4
      Top             =   7080
      Width           =   1335
   End
End
Attribute VB_Name = "frmCheques"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim conn As New ADODB.Connection





Private Sub btnCerrar_Click()
    Unload Me
End Sub


Private Sub BtnImprimir_Click()

Call IMPRIMIR

End Sub

Private Sub btnVer_Click()

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim strsql As String
Dim fini, fEnd As Variant

Dim ssql As String

    'MousePointer = vbHourglass

    ssql = ""
    
    If IsDate(Me.txtDesde.Text) = False Or IsDate(Me.txtHasta.Text) = False Then
    
    Else
        fini = FechaToAAAAmmdd(Me.txtDesde.Text)
        fEnd = FechaToAAAAmmdd(Me.txtHasta.Text)
        ssql = ssql & IIf(Len(ssql) > 0, " AND ", " WHERE ")
        ssql = ssql & "ChequexReci.Fecha Between " & fini & "  And  " & fEnd
    
    End If
    
    If Me.chkSoloCartera.Value = 1 Then
        ssql = ssql & IIf(Len(ssql) > 0, " AND ", " WHERE ")
        ssql = ssql & " Utilizado = 'N' "
    End If
    
    
    If IsDate(Me.txtfechadiferida.Text) Then
        ssql = ssql & IIf(Len(ssql) > 0, " AND ", " WHERE ")
        ssql = ssql & "FechaPagDif =  '" & FechaToAAAAmmdd(txtfechadiferida.Text) & "'"
    End If
    
    
    
    If Len(Trim$(Me.txtnrocheque.Text)) > 0 Then
        ssql = ssql & IIf(Len(ssql) > 0, " AND ", " WHERE ")
        ssql = ssql & " Chequexreci.Nrocheque  LIKE '" & Trim$(txtnrocheque.Text) & "' "
    End If
    
    
    
    
    If Len(Trim$(Me.txtnrocuit.Text)) > 0 Then
        ssql = ssql & IIf(Len(ssql) > 0, " AND ", " WHERE ")
        ssql = ssql & " Chequexreci.cuit  LIKE '" & Trim$(Me.txtnrocuit.Text) & "' "
    End If
    
    
    If Len(Trim$(Me.txtbanco.Text)) > 0 Then
        ssql = ssql & IIf(Len(ssql) > 0, " AND ", " WHERE ")
        ssql = ssql & " Chequexreci.Banco LIKE '" & Trim$(txtbanco.Text) & "' "
    End If
    
    
    
    If IsNumeric(Me.txtnrointerno.Text) Then
        ssql = ssql & IIf(Len(ssql) > 0, " AND ", " WHERE ")
        ssql = ssql & " Chequexreci.NroInterno = " & CLng(Me.txtnrointerno.Text)
    End If
    
    
    
    
    If IsNumeric(Me.txtimporte.Text) Then
        If CDbl(Me.txtimporte.Text) > 0 Then
            ssql = ssql & IIf(Len(ssql) > 0, " AND ", " WHERE ")
            ssql = ssql & " Chequexreci.Importe = " & CDbl(Me.txtimporte.Text)
        End If
    End If
    
    
    
    
    
    ssql = ssql & IIf(Len(ssql) > 0, " AND ", " WHERE ")
    ssql = ssql & "  ChequexReci.flato = " & CInt(lblflato.BorderStyle)
    
    strsql = " SELECT ChequexReci.Fecha, ChequexReci.Banco, ChequexReci.NroCheque, ChequexReci.Importe, ChequexReci.FechaPagDif, ChequexReci.NroReci, ChequexReci.AQuien, ChequexReci.FechaSalida, ChequexReciProv.Banco AS BancoOut, ChequexReciProv.Proveedor, ChequexReciProv.Fecha AS FechaOut, ChequexReci.Utilizado, ChequexReci.NroInterno, ChequexReci.cuit, ChequexReci.Cliente, ChequexReci.FechaRecibo, ChequexReciProv.NroOrdPago " & _
             " FROM ChequexReci LEFT JOIN ChequexReciProv ON (ChequexReci.Banco = ChequexReciProv.Banco) AND (ChequexReci.NroCheque = ChequexReciProv.NroCheque) " & _
            IIf(Len(ssql) > 0, ssql, "") & _
             " ORDER BY ChequexReci.Fecha "

    
    rs.Open strsql, conn, adLockOptimistic

    Call FillGrid(rs)
    
    rs.Close

End Sub

Private Sub FillGrid(ByRef rs As ADODB.Recordset)
Dim Desp As Long

    '.Row = 0
    '.Col = 0: .Text = ""
    '.Col = 1: .Text = "Orden Nº"
    '.Col = 2: .Text = "Recibo Nº"
    '.Col = 3: .Text = "F.Entrada"
    '.Col = 4: .Text = "Endosante"
    '.Col = 5: .Text = "Cliente"
    '.Col = 6: .Text = "Banco"
    '.Col = 7: .Text = "Nº Cheque"
    '.Col = 8: .Text = "Nº Interno"
    '.Col = 9: .Text = "Importe"
    '.Col = 10: .Text = "F.Cheque"
    '.Col = 11: .Text = "F.Diferida"
    '.Col = 12: .Text = "Dest-F.Salida"
    '.Col = 13: .Text = "Destino"
    '.Col = 14: .Text = "Dest-Endoso A..."

    
    
    

    If (rs.BOF And rs.EOF) = False Then
        rs.MoveFirst
        MousePointer = 11
        grdcheques.Rows = 5000
        Desp = 1
        Do While Not rs.EOF
            grdcheques.Row = Desp
            grdcheques.Col = 1: grdcheques.Text = Desp
            grdcheques.Col = 2: grdcheques.Text = IIf(IsNull(rs!NroReci), "00000000", rs!NroReci)
            grdcheques.Col = 3: grdcheques.Text = IIf(IsNull(rs!FechaRecibo), "", rs!FechaRecibo)
            grdcheques.Col = 4: grdcheques.Text = ""
            grdcheques.Col = 5: grdcheques.Text = IIf(IsNull(rs!Cliente), "", Left$(rs!Cliente, 25))                   'Rs!Cliente
            grdcheques.Col = 6: grdcheques.Text = rs!Banco
            grdcheques.Col = 7: grdcheques.Text = rs!NroCheque
            grdcheques.Col = 8: grdcheques.Text = IIf(IsNull(rs!NroInterno), "", rs!NroInterno)    'Rs!NroInterno
            grdcheques.Col = 9: grdcheques.Text = Format(rs!Importe, fmtIMPORTE2)
            grdcheques.Col = 10: grdcheques.Text = IIf(IsNull(rs!Fecha), "", rs!Fecha)
            grdcheques.Col = 11: grdcheques.Text = IIf(IsNull(rs!FechaPagDif), "", rs!FechaPagDif)
            grdcheques.Col = 12: grdcheques.Text = IIf(rs!FechaSalida <> "", rs!FechaSalida, IIf(IsNull(rs!FechaOut), "", rs!FechaOut))
            
            
            grdcheques.Col = 13: grdcheques.Text = IIf(IsNull(rs!NroOrdPago), "", rs!NroOrdPago) & " " & IIf(IsNull(rs!AQuien), "", rs!AQuien)
            
            
            grdcheques.Col = 14: grdcheques.Text = IIf(IsNull(rs!Proveedor), "", rs!Proveedor)
            rs.MoveNext
            Desp = Desp + 1
        Loop
        grdcheques.Rows = Desp
        MousePointer = 1
    Else
        grdcheques.Rows = 2
        grdcheques.Row = 1
        For Desp = 0 To grdcheques.Cols - 1
            grdcheques.Col = Desp
            grdcheques.Text = ""
        Next
    End If
End Sub

Private Sub Command1_Click()

FormRECIBOS.Show vbModal


End Sub

Private Sub Command2_Click()

frmdepositos.Show vbModal



End Sub

Private Sub Command3_Click()

frmordpago.Show vbModal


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

With grdcheques
    .Rows = 5000
    .Cols = 16
    
    .Row = 0
    .Col = 0: .Text = ""
    .Col = 1: .Text = "Orden Nº"
    .Col = 2: .Text = "Recibo Nº"
    .Col = 3: .Text = "F.Entrada"
    .Col = 4: .Text = "Endosante"
    .Col = 5: .Text = "Cliente"
    .Col = 6: .Text = "Banco"
    .Col = 7: .Text = "Nro Cheque"
    .Col = 8: .Text = "Nro Interno"
    .Col = 9: .Text = "Importe"
    .Col = 10: .Text = "F.Cheque"
    .Col = 11: .Text = "F.Diferida"
    .Col = 12: .Text = "Dest-F.Salida"
    .Col = 13: .Text = "Destino"
    .Col = 14: .Text = "Dest-Endoso A..."
    
    'Alineamiento
    .ColAlignment(1) = 1
    .ColAlignment(2) = 1
    .ColAlignment(3) = 1
    .ColAlignment(4) = 1
    .ColAlignment(6) = 1
    .ColAlignment(7) = 1
    .ColAlignment(8) = 1
    .ColAlignment(9) = 7
    .ColAlignment(11) = 1
    .ColAlignment(12) = 1
    .ColAlignment(13) = 1
    
    'Ancho de las columnas
    .ColWidth(0) = 50
    .ColWidth(1) = 850
    .ColWidth(2) = 1200
    .ColWidth(3) = 1200
    .ColWidth(4) = 1
    
    .ColWidth(5) = 3000
    
    .ColWidth(6) = 2500
    .ColWidth(7) = 1600
    
    .ColWidth(8) = 0
    
    .ColWidth(9) = 1500
    .ColWidth(10) = 1200
    .ColWidth(11) = 1200
    .ColWidth(12) = 1200
    .ColWidth(13) = 6000
    .ColWidth(14) = 0
    .ColWidth(15) = 0
End With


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



Private Sub lblflato_Click()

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

Private Sub txtDesde_KeyPress(KeyAscii As Integer)
    KeyAscii = fmtFecha(txtDesde, KeyAscii)
End Sub

Private Sub txtHasta_KeyPress(KeyAscii As Integer)
    KeyAscii = fmtFecha(txtHasta, KeyAscii)
End Sub






Private Sub IMPRIMIR()

Dim nDesp As Long
Dim sTemp As String
Dim lPrintHeader As Boolean


Dim aux As String



Printer.PaperSize = vbPRPSA4
Printer.ScaleMode = vbCentimeters


Printer.Orientation = 2

Printer.Font.Bold = False
Printer.FontName = "Times New Roman"
Printer.FontSize = 8

lPrintHeader = True
    


'.Row = 0
'.Col = 0: .Text = ""
'.Col = 1: .Text = "Orden Nº"
'.Col = 2: .Text = "Recibo Nº"
'.Col = 3: .Text = "F.Entrada"
'.Col = 4: .Text = "Endosante"
'.Col = 5: .Text = "Cliente"
'.Col = 6: .Text = "Banco"
'.Col = 7: .Text = "Nº Cheque"
'.Col = 8: .Text = "Nº Interno"
'.Col = 9: .Text = "Importe"

'.Col = 10: .Text = "F.Cheque"
'.Col = 11: .Text = "F.Diferida"

'.Col = 12: .Text = "Dest-F.Salida"
'.Col = 13: .Text = "Destino"

'.Col = 14: .Text = "Dest-Endoso A..."

With Me.grdcheques
    For nDesp = 1 To .Rows - 1
        If lPrintHeader Then
            Encabpendiente
            lPrintHeader = False
        End If
        
        Printer.FontBold = False
        
        sTemp = .TextMatrix(nDesp, 1)
        Printer.CurrentX = 0
        Printer.Print sTemp;
        
        sTemp = .TextMatrix(nDesp, 2)
        Printer.CurrentX = 1.3
        Printer.Print sTemp;
        
        sTemp = .TextMatrix(nDesp, 3)
        Printer.CurrentX = 2.7
        Printer.Print sTemp;
    
        sTemp = Left$(.TextMatrix(nDesp, 5), 20)
        Printer.CurrentX = 4.2
        Printer.Print sTemp;
    
        sTemp = Left$(.TextMatrix(nDesp, 6), 15)
        Printer.CurrentX = 8
        Printer.Print sTemp;
    
        sTemp = .TextMatrix(nDesp, 7)
        Printer.CurrentX = 11
        Printer.Print sTemp;
        
        
        sTemp = .TextMatrix(nDesp, 8)
        Printer.CurrentX = 13.2
        Printer.Print sTemp;
        
        
        aux = Right("00,000.00", Len(Format(.TextMatrix(nDesp, 9), "##,##0.00")))
        Printer.CurrentX = 14.6 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
        Printer.Print Format(.TextMatrix(nDesp, 9), "#,##0.00");

        
        
        
        
        
        sTemp = .TextMatrix(nDesp, 10)
        Printer.CurrentX = 16
        Printer.Print sTemp;
        
        
        
        sTemp = .TextMatrix(nDesp, 11)
        Printer.CurrentX = 17.8
        Printer.Print sTemp;
        
        
        sTemp = Left$(.TextMatrix(nDesp, 13), 40)
        Printer.CurrentX = 19.5
        Printer.Print sTemp
        
        If Printer.CurrentY > (Printer.ScaleHeight - 2) Then
            lPrintHeader = True
            Printer.NewPage
            Encabpendiente
            lPrintHeader = False
        End If

        
    
    
        'If (Printer.Height - (Printer.CurrentY * 567)) <= 10 Then
        '    lPrintHeader = True
        '    Printer.NewPage
        '    Encabpendiente
        '    lPrintHeader = False
        'End If

    
    
    
    
    
    Next nDesp

End With

Printer.Print
Printer.CurrentX = 0
Printer.Print Repite("=", 180)

Printer.EndDoc


End Sub



Private Sub Encabpendiente()

    Dim sTemp As String

    Printer.PaperSize = vbPRPSA4
    Printer.ScaleMode = vbCentimeters
    
    
    Printer.Orientation = 2
    
    Printer.Font.Underline = False
    


    Printer.FontName = "Times New Roman"
    Printer.FontSize = 12

    

    Printer.FontSize = 12
    Printer.FontBold = True
    Printer.CurrentY = 0
    Printer.CurrentX = 0
    Printer.Print "Registro de cheques"

    
    Printer.CurrentX = 26
    Printer.CurrentY = 0
    Printer.Print "Página Nº " & Printer.Page
    
    
    'Printer.FontSize = 11
    'Printer.FontBold = False
    'Printer.CurrentY = 3
    'Printer.CurrentX = 1
    'Printer.Print FormInsumo.LabCodigo.Caption & " - " & FormInsumo.LabDesc.Caption


    
    
    '.Col = 0: .Text = ""
    '.Col = 1: .Text = "Orden Nº"
    '.Col = 2: .Text = "Recibo Nº"
    '.Col = 3: .Text = "F.Entrada"
    '.Col = 4: .Text = "Endosante"
    '.Col = 5: .Text = "Banco"
    '.Col = 6: .Text = "Nº Cheque"
    '.Col = 7: .Text = "Importe"
    '.Col = 8: .Text = "F.Cheque"
    '.Col = 9: .Text = "F.Diferida"
    '.Col = 10: .Text = "Dest-F.Salida"
    '.Col = 11: .Text = "Destino"
    
    Printer.CurrentY = Printer.CurrentY + 0.3
    
    Printer.FontBold = False
    Printer.FontSize = 8
    Printer.CurrentX = 0
    Printer.Print "Orden Nº";
    
    Printer.CurrentX = 1.7
    Printer.Print "Recibo";

    Printer.CurrentX = 2.7
    Printer.Print "F. Entrada";

    
    Printer.CurrentX = 4.2
    Printer.Print "Cliente";
    
    
    
    Printer.CurrentX = 8
    Printer.Print "Banco";

    
    Printer.CurrentX = 11
    Printer.Print "Nro de cheque";

    Printer.CurrentX = 14.5
    Printer.Print "Importe";
    
    
    
    Printer.CurrentX = 16
    Printer.Print "F. Cheque";
    
    
    Printer.CurrentX = 17.8
    Printer.Print "F. Diferida";
    
    
    Printer.CurrentX = 19.5
    Printer.Print "Destino"
    

    Printer.CurrentX = 0
    Printer.Print Repite("=", 180)

    
    
    
    Printer.CurrentY = Printer.CurrentY + 0.3
    
    
    

End Sub











Private Sub txtimporte_KeyPress(KeyAscii As Integer)

If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then

Else
    If KeyAscii = 13 Then
        KeyAscii = 0
        
        If IsNumeric(txtimporte.Text) = False Then
            MsgBox "Error de dato"
            Exit Sub
        End If
        
        Me.btnVer.SetFocus
        
    End If

End If


End Sub

Private Sub txtimporte_LostFocus()


        If IsNumeric(txtimporte.Text) = False Then
            'MsgBox "Error de dato"
            'Exit Sub
            txtimporte.Text = "0.00"
        End If



End Sub

Private Sub txtnrointerno_KeyPress(KeyAscii As Integer)
If InStr("0123456789" & Chr(8), Chr(KeyAscii)) = 0 Then KeyAscii = 0
End Sub



Private Function FechaToAAAAmmdd(Fecha) As String
    FechaToAAAAmmdd = "'" & Format(Year(Fecha), "0000") & Format(Month(Fecha), "00") & Format(Day(Fecha), "00") & "'"
End Function
