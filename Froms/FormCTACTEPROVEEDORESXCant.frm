VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form FormCTACTEPROVEEDORES 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cuenta Corriente de Proveedores"
   ClientHeight    =   8205
   ClientLeft      =   2805
   ClientTop       =   1890
   ClientWidth     =   13020
   Icon            =   "FormCTACTEPROVEEDORESXCant.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8205
   ScaleWidth      =   13020
   Begin VB.Frame Frame2 
      Height          =   5775
      Left            =   0
      TabIndex        =   13
      Top             =   1560
      Width           =   12855
      Begin MSFlexGridLib.MSFlexGrid gridCtaCte 
         Height          =   5115
         Left            =   120
         TabIndex        =   14
         Top             =   240
         Width           =   12495
         _ExtentX        =   22040
         _ExtentY        =   9022
         _Version        =   393216
         Rows            =   100
         Cols            =   7
         GridLines       =   2
         MergeCells      =   3
      End
   End
   Begin VB.Frame Frame1 
      Height          =   1575
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   12855
      Begin VB.CommandButton btnOk 
         Caption         =   "Buscar"
         Height          =   795
         Left            =   9000
         Picture         =   "FormCTACTEPROVEEDORESXCant.frx":0442
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   240
         Width           =   1035
      End
      Begin VB.CommandButton btnImprimir 
         Cancel          =   -1  'True
         Caption         =   "Imprimir"
         Height          =   795
         Left            =   10080
         Picture         =   "FormCTACTEPROVEEDORESXCant.frx":0A3F
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   240
         Width           =   1035
      End
      Begin VB.CommandButton btnCancelar 
         Caption         =   "Cerrar"
         Height          =   795
         Left            =   11160
         Picture         =   "FormCTACTEPROVEEDORESXCant.frx":2739
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   240
         Width           =   1050
      End
      Begin VB.TextBox TextFechaDesde 
         Height          =   285
         Left            =   120
         TabIndex        =   0
         Top             =   420
         Width           =   1275
      End
      Begin VB.TextBox TextFechaHasta 
         Height          =   285
         Left            =   1560
         TabIndex        =   4
         Top             =   420
         Width           =   1275
      End
      Begin VB.CommandButton btnquitarnombre 
         Height          =   315
         Left            =   6240
         Picture         =   "FormCTACTEPROVEEDORESXCant.frx":2883
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   1080
         Width           =   375
      End
      Begin VB.CommandButton btnaddcliente 
         Caption         =   "...."
         Height          =   315
         Left            =   5880
         TabIndex        =   2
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
         Caption         =   "Proveedor"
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
   Begin VB.Label lblidx 
      Alignment       =   1  'Right Justify
      BorderStyle     =   1  'Fixed Single
      Caption         =   "0"
      Height          =   255
      Left            =   1560
      TabIndex        =   16
      Top             =   8880
      Width           =   1695
   End
   Begin VB.Image Image1 
      Height          =   480
      Left            =   15000
      Picture         =   "FormCTACTEPROVEEDORESXCant.frx":2E0D
      Top             =   3840
      Width           =   480
   End
   Begin VB.Label lblflato 
      Height          =   495
      Left            =   0
      TabIndex        =   15
      Top             =   7560
      Width           =   1095
   End
End
Attribute VB_Name = "FormCTACTEPROVEEDORES"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit


Dim Y As Single
Dim nLinea As Long
Const cColorBarra = &H8000000F
Dim conn As New ADODB.Connection

Dim Idproveedor As Long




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
    Printer.Print "Proveedor: " & Me.lblnombrecliente.Caption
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
Public Sub EjecutarODDDDDK()

Dim saldo As Currency
Dim sql As String

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim comprobante As String


gridCtaCte.Rows = 1
saldo = 0




If IsDate(TextFechaDesde.Text) And IsDate(TextFechaHasta.Text) Then
    
    sql = " SELECT SaldosIni.Id, SaldosIni.CP, SaldosIni.Idcp, SaldosIni.cod, SaldosIni.tipo, SaldosIni.fechaalta, SaldosIni.fechamod, SaldosIni.saldo " & _
          " From SaldosIni WHERE (((SaldosIni.CP)='P') AND ((SaldosIni.Idcp) =  " & lblidx.Caption & " ))"

    rs.Open sql, conn, adLockOptimistic
    If (rs.EOF And rs.BOF) = False Then
        If rs.Fields!Tipo = "D" Then
            saldo = saldo + rs.Fields!saldo
        Else
            saldo = saldo - rs.Fields!saldo
        End If
    End If
    rs.Close
    
    
    'sql = " SELECT Ctacte.Fecha, Ctacte.NroCompbte, Ctacte.id, Ctacte.Codigo, Ctacte.Nombre, Ctacte.IDcliente, Ctacte.Nrosuc, Ctacte.CondVta, Ctacte.Total, Ctacte.Tipo, Ctacte.Anulado " & _
          " From Ctacte " & _
          " Where ( ((Ctacte.Fecha) < #" & Format(TextFechaDesde.Text, "mm/dd/yyyy") & "# ) And ((Ctacte.Codigo) = " & Me.lblcodcliente.Caption & " ) And ((Ctacte.CondVta) = 'Cta. cte.') And ((Ctacte.Anulado) = False)) " & _
          " ORDER BY Ctacte.Fecha, Ctacte.NroCompbte "
          
    'sql = " SELECT [Altas de Datos].ID, [Altas de Datos].FECHA, [Altas de Datos].NROSUC, [Altas de Datos].NUMERO, [Altas de Datos].Idprov, [Altas de Datos].CODIGO, [Altas de Datos].RAZONSOCIAL, [Altas de Datos].NETO, [Altas de Datos].TOTAL, [Altas de Datos].TIPO, [Altas de Datos].Anulado " & _
          " From [Altas de Datos] " & _
          " Where ((([Altas de Datos].Fecha) < #" & Format(TextFechaDesde.Text, "mm/dd/yyyy") & "# ) AND (([Altas de Datos].IDprov) =  " & Idproveedor & " ) And (([Altas de Datos].Tipo) = 1 Or ([Altas de Datos].Tipo) = 2 Or ([Altas de Datos].Tipo) = 4) And (([Altas de Datos].Anulado) = False)) " & _
          " ORDER BY [Altas de Datos].FECHA, [Altas de Datos].NUMERO "
    
    
    
    
    
    
    
    
    sql = " SELECT [Altas de Datos].ID, [Altas de Datos].FECHA, [Altas de Datos].NROSUC, [Altas de Datos].NUMERO, [Altas de Datos].Idprov, [Altas de Datos].CODIGO, [Altas de Datos].RAZONSOCIAL, [Altas de Datos].NETO, [Altas de Datos].TOTAL, [Altas de Datos].TIPO, [Altas de Datos].Anulado " & _
          " From [Altas de Datos] " & _
          " Where ((([Altas de Datos].Fecha) < #" & Format(TextFechaDesde.Text, "mm/dd/yyyy") & "# ) AND (([Altas de Datos].IDprov) =  " & lblidx.Caption & " )  And (([Altas de Datos].Anulado) = False)) " & _
          " ORDER BY [Altas de Datos].FECHA, [Altas de Datos].NUMERO "
    
    
    
    
    
    rs.Open sql, conn, adLockOptimistic
    If (rs.EOF And rs.BOF) = False Then
        rs.MoveFirst
        Do While Not rs.EOF
            Select Case rs!Tipo
                Case 1, 4, 5:
                    saldo = saldo + rs!total
                Case 2:
                    saldo = saldo + rs!total
                Case 3, 7:
                    saldo = saldo - rs!total
            End Select
            rs.MoveNext
        Loop
    End If
    rs.Close
    
    gridCtaCte.Rows = gridCtaCte.Rows + 1
    gridCtaCte.TextMatrix(1, 1) = ""
    gridCtaCte.TextMatrix(1, 2) = Left$(lblnombrecliente.Caption, 23)
    gridCtaCte.TextMatrix(1, 3) = "Saldo Anterior"
    'gridCtaCte.TextMatrix(1, 9) = Saldototals
    gridCtaCte.TextMatrix(1, 9) = saldo
    gridCtaCte.TextMatrix(1, 9) = Format(gridCtaCte.TextMatrix(1, 9), fmtIMPORTE2)
    'gridCtaCte.TextMatrix(1, 7) = Format(saldo, fmtimporte2)
    
   
    'sql = " SELECT Ctacte.Fecha, Ctacte.NroCompbte, Ctacte.id, Ctacte.Codigo, Ctacte.Nombre, Ctacte.IDcliente, Ctacte.Nrosuc, Ctacte.CondVta, Ctacte.Total, Ctacte.Tipo, Ctacte.Anulado " & _
         " From Ctacte " & _
         " WHERE ( ((Ctacte.Fecha) Between #" & Format(TextFechaDesde.Text, "mm/dd/yyyy") & "#" & " and # " & Format(TextFechaHasta.Text, "mm/dd/yyyy") & "#) AND ((Ctacte.Codigo) = " & Me.lblcodcliente.Caption & " ) AND ((Ctacte.CondVta)='Cta. cte.') AND ((Ctacte.Anulado)=False)) " & _
         " ORDER BY Ctacte.Fecha, Ctacte.NroCompbte "
    
    
    
    
    sql = " SELECT [Altas de Datos].ID, [Altas de Datos].FECHA, [Altas de Datos].NROSUC, [Altas de Datos].NUMERO, [Altas de Datos].Idprov, [Altas de Datos].CODIGO, [Altas de Datos].RAZONSOCIAL, [Altas de Datos].NETO, [Altas de Datos].TOTAL, [Altas de Datos].TIPO, [Altas de Datos].Anulado " & _
          " From [Altas de Datos] " & _
          " Where ((([Altas de Datos].Fecha) Between #" & Format(TextFechaDesde.Text, "mm/dd/yyyy") & "#" & " and # " & Format(TextFechaHasta.Text, "mm/dd/yyyy") & "#) AND (([Altas de Datos].IDprov) =  " & lblidx.Caption & " )  And (([Altas de Datos].Anulado) = False)) " & _
          " ORDER BY [Altas de Datos].FECHA,  [Altas de Datos].TIPO ,   [Altas de Datos].NUMERO "

    
    
    
    
    
    rs.Open sql, conn, adLockOptimistic
    
    If (rs.BOF And rs.EOF) = False Then
        rs.MoveFirst
        Do While Not rs.EOF
            Select Case rs!Tipo
                Case 1, 2, 4, 5:
                    gridCtaCte.Rows = gridCtaCte.Rows + 1
                    gridCtaCte.TextMatrix(gridCtaCte.Rows - 1, 1) = rs!Fecha
                    gridCtaCte.TextMatrix(gridCtaCte.Rows - 1, 2) = Left$(lblnombrecliente.Caption, 23)
                    
                    If rs!Tipo = 1 Then
                        comprobante = "Factura"
                    ElseIf rs!Tipo = 2 Then
                        comprobante = "Nota de Débito"
                    ElseIf rs!Tipo = 4 Then
                        comprobante = "Ticket"
                    ElseIf rs!Tipo = 5 Then
                        comprobante = "Lote Ticket"
                    End If
                    
                    
                    gridCtaCte.TextMatrix(gridCtaCte.Rows - 1, 3) = comprobante
                    gridCtaCte.TextMatrix(gridCtaCte.Rows - 1, 4) = Format(rs!Numero, "00000000")
                    gridCtaCte.TextMatrix(gridCtaCte.Rows - 1, 5) = Format(rs!total, fmtIMPORTE2)
                    gridCtaCte.TextMatrix(gridCtaCte.Rows - 1, 7) = rs.Fields!total
                    gridCtaCte.Col = 7
                    gridCtaCte.TextMatrix(gridCtaCte.Rows - 1, 7) = Format(gridCtaCte.TextMatrix(gridCtaCte.Rows - 1, 7), fmtIMPORTE2)
                    If Not Len(Trim$(gridCtaCte.TextMatrix(gridCtaCte.Rows - 1, 7))) = 0 Then
                        saldo = saldo + CCur(gridCtaCte.TextMatrix(gridCtaCte.Rows - 1, 7))
                        gridCtaCte.TextMatrix(gridCtaCte.Rows - 1, 9) = Format(saldo, fmtIMPORTE2)
                    End If
                    nLinea = nLinea + 1
                Case 3, 7:
                    gridCtaCte.Rows = gridCtaCte.Rows + 1
                    gridCtaCte.TextMatrix(gridCtaCte.Rows - 1, 1) = rs!Fecha
                    gridCtaCte.TextMatrix(gridCtaCte.Rows - 1, 2) = Left$(lblnombrecliente.Caption, 23)
                    If rs!Tipo = 3 Then
                        comprobante = "Nota de Crédito"
                    Else
                        comprobante = "Orden de pago"
                    End If
                    gridCtaCte.TextMatrix(gridCtaCte.Rows - 1, 3) = comprobante
                    gridCtaCte.TextMatrix(gridCtaCte.Rows - 1, 4) = Format(rs!Numero, "00000000")
                    gridCtaCte.TextMatrix(gridCtaCte.Rows - 1, 5) = Format(rs!total, fmtIMPORTE2)
                    'GridCtaCte.TextMatrix(GridCtaCte.Rows - 1, 6) = "0"
                    gridCtaCte.TextMatrix(gridCtaCte.Rows - 1, 8) = Format(rs!total, fmtIMPORTE2)
                    saldo = saldo - CCur(gridCtaCte.TextMatrix(gridCtaCte.Rows - 1, 8))
                    gridCtaCte.TextMatrix(gridCtaCte.Rows - 1, 9) = Format(saldo, fmtIMPORTE2)
            End Select
            rs.MoveNext
        Loop
    End If
    rs.Close
End If

End Sub

Private Sub btnaddcliente_Click()

OPIMPRIMIR = "CONSCLICTACTEPROVEE"
frmBUSPROVEEDORES.Show vbModal
OPIMPRIMIR = ""
Me.btnOk.SetFocus



End Sub

Private Sub btnCancelar_Click()
Unload Me
End Sub

Private Sub BtnImprimir_Click()
Dim i  As Integer
Printer.PaperSize = vbPRPSA4
Printer.ScaleMode = vbCentimeters

Call Header

For i = 1 To gridCtaCte.Rows - 1
    With Printer
    If Printer.CurrentY > (Printer.ScaleHeight - 3) Then
        Printer.NewPage
        Call Header
    End If
         Y = Y + 0.4
        .Font.Size = 10
        .CurrentX = 2
        .CurrentY = Y
        Printer.Print gridCtaCte.TextMatrix(i, 1)
        .CurrentX = 4
        .CurrentY = Y
        Printer.Print gridCtaCte.TextMatrix(i, 3)
        .CurrentX = 6.7
        .CurrentY = Y
        Printer.Print gridCtaCte.TextMatrix(i, 4)
        .CurrentX = 11
        .CurrentY = Y
        Printer.Print gridCtaCte.TextMatrix(i, 7)
        .CurrentX = 14
        .CurrentY = Y
        Printer.Print gridCtaCte.TextMatrix(i, 8)
        .CurrentX = 17
        .CurrentY = Y
        Printer.Print gridCtaCte.TextMatrix(i, 9)
    End With
Next i
Printer.EndDoc
End Sub

Private Sub btnOk_Click()
If Not Me.lblcodcliente.Caption = "" Then
    MousePointer = vbHourglass
    Call Ejecutar
    MousePointer = vbNormal
    btnImprimir.Enabled = True
End If
End Sub


Private Sub btnquitarnombre_Click()

lblcodcliente.Caption = ""
lblnombrecliente.Caption = ""
TextFechaDesde.Text = Format(Date - 60, "dd/mm/yyyy")
TextFechaHasta.Text = Format(Date, "dd/mm/yyyy")
Call InitGrid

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


TextFechaDesde.Text = "01/09/2014"    'Format(Date - 60, "dd/mm/yyyy")
TextFechaHasta.Text = Format(Date, "dd/mm/yyyy")



Call CenterWin(Me)


    Call PieDeFormulario(Me)
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
lblflato.Caption = ""
End Sub


Private Sub Form_Unload(Cancel As Integer)

    On Error Resume Next
    conn.Close


End Sub

Private Sub lblflato_Click()
    
    
    
    
    
    
    'lblflato.BorderStyle = IIf(lblflato.BorderStyle = 0, 1, 0)




If lblflato.BorderStyle = 0 Then
    lblflato.BorderStyle = 1
    Me.BackColor = &H80&
    
Else
    
    Me.BackColor = &H8000000F
    
    lblflato.BorderStyle = 0
End If






End Sub

Private Sub lblflato_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblflato.Caption = "*"
End Sub

Private Sub TextFechaDesde_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
    KeyAscii = 0
    'TextFechaDesde.Text = Date
    TextFechaHasta.SetFocus
Else
    KeyAscii = fmtFecha(TextFechaDesde, KeyAscii)
End If


End Sub

Private Sub TextFechaHasta_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
    KeyAscii = 0
    TextFechaHasta.Text = Date
    Me.btnaddcliente.SetFocus

Else
    KeyAscii = fmtFecha(TextFechaHasta, KeyAscii)
End If


End Sub

Private Sub InitGrid()
    With gridCtaCte
        .Rows = 1
        .Cols = 10
        
        .ColWidth(0) = 0
        .ColWidth(1) = 1000
        .ColWidth(2) = 2800
        .ColWidth(3) = 1500
        .ColWidth(4) = 1000
        .ColWidth(5) = 1100
        .ColWidth(6) = 0
        .ColWidth(7) = 1100
        .ColWidth(8) = 1100
        .ColWidth(9) = 1100
        
        .TextMatrix(0, 1) = "Fecha"
        .TextMatrix(0, 2) = "Cliente"
        .TextMatrix(0, 3) = "Comprobante"
        .TextMatrix(0, 4) = "Nº"
        .TextMatrix(0, 5) = "Importe"
        .TextMatrix(0, 6) = "Des P.Pago"
        
        .TextMatrix(0, 7) = "Debe"
        .TextMatrix(0, 8) = "Haber"
        .TextMatrix(0, 9) = "Saldo"
        
        .ColAlignment(5) = 7
        .ColAlignment(6) = 1
        .ColAlignment(7) = 7
        .ColAlignment(8) = 7
        .ColAlignment(9) = 7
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

Private Function GetLeftName(s As String) As String
Dim nDesp As Integer
    GetLeftName = s
    For nDesp = Len(s) To 1 Step -1
        If InStr(s, "-") > 0 Then
            GetLeftName = RTrim(Left(s, InStr(s, "-") - 1))
            Exit For
        End If
    Next
End Function

Public Function PROVPARACTACTEBUSQ(nrocliente As Long)
    Dim sql As String
    Dim rs As New ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    sql = " SELECT Proveedores.Id, Proveedores.Codigo, Proveedores.RazonSoc " & _
          " From Proveedores WHERE  Proveedores.Id = " & nrocliente
    
    rs.Open sql, conn, adLockOptimistic
    
    If (rs.BOF And rs.EOF) = False Then
        If Not IsNull(rs.Fields("RazonSoc").Value) Then
            Idproveedor = rs.Fields("Id").Value
            
            Me.lblidx.Caption = rs.Fields("Id").Value
            
            Me.lblcodcliente.Caption = rs.Fields("Codigo").Value
            Me.lblnombrecliente.Caption = rs.Fields("RazonSoc").Value
        End If
    End If
    
    rs.Close
End Function




























Public Sub Ejecutar()

Dim saldo As Currency
Dim sql As String

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim comprobante As String


gridCtaCte.Rows = 1
saldo = 0




If IsDate(TextFechaDesde.Text) And IsDate(TextFechaHasta.Text) Then


    If Me.lblflato.BorderStyle = 0 Then
    
    sql = " SELECT SaldosIni.Id, SaldosIni.CP, SaldosIni.Idcp, SaldosIni.cod, SaldosIni.tipo, SaldosIni.fechaalta, SaldosIni.fechamod, SaldosIni.saldo " & _
          " From SaldosIni WHERE (((SaldosIni.CP)='P') AND ((SaldosIni.Idcp) =  " & lblidx.Caption & " ))"

    rs.Open sql, conn, adLockOptimistic
    If (rs.EOF And rs.BOF) = False Then
        If rs.Fields!Tipo = "D" Then
            saldo = saldo + rs.Fields!saldo
        Else
            saldo = saldo - rs.Fields!saldo
        End If
    End If
    rs.Close
    
    End If
    
    
    'sql = " SELECT Ctacte.Fecha, Ctacte.NroCompbte, Ctacte.id, Ctacte.Codigo, Ctacte.Nombre, Ctacte.IDcliente, Ctacte.Nrosuc, Ctacte.CondVta, Ctacte.Total, Ctacte.Tipo, Ctacte.Anulado " & _
          " From Ctacte " & _
          " Where ( ((Ctacte.Fecha) < #" & Format(TextFechaDesde.Text, "mm/dd/yyyy") & "# ) And ((Ctacte.Codigo) = " & Me.lblcodcliente.Caption & " ) And ((Ctacte.CondVta) = 'Cta. cte.') And ((Ctacte.Anulado) = False)) " & _
          " ORDER BY Ctacte.Fecha, Ctacte.NroCompbte "
          
    'sql = " SELECT [Altas de Datos].ID, [Altas de Datos].FECHA, [Altas de Datos].NROSUC, [Altas de Datos].NUMERO, [Altas de Datos].Idprov, [Altas de Datos].CODIGO, [Altas de Datos].RAZONSOCIAL, [Altas de Datos].NETO, [Altas de Datos].TOTAL, [Altas de Datos].TIPO, [Altas de Datos].Anulado " & _
          " From [Altas de Datos] " & _
          " Where ((([Altas de Datos].Fecha) < #" & Format(TextFechaDesde.Text, "mm/dd/yyyy") & "# ) AND (([Altas de Datos].IDprov) =  " & Idproveedor & " ) And (([Altas de Datos].Tipo) = 1 Or ([Altas de Datos].Tipo) = 2 Or ([Altas de Datos].Tipo) = 4) And (([Altas de Datos].Anulado) = False)) " & _
          " ORDER BY [Altas de Datos].FECHA, [Altas de Datos].NUMERO "
    
    
    
    
    If Me.lblflato.BorderStyle = 0 Then
    
    
    
    
    
    sql = " SELECT [Altas de Datos].ID, [Altas de Datos].FECHA, [Altas de Datos].NROSUC, [Altas de Datos].NUMERO, [Altas de Datos].Idprov, [Altas de Datos].CODIGO, [Altas de Datos].RAZONSOCIAL, [Altas de Datos].NETO, [Altas de Datos].TOTAL, [Altas de Datos].TIPO, [Altas de Datos].Anulado " & _
          " From [Altas de Datos] " & _
          " Where ((([Altas de Datos].Fecha) < #" & Format(TextFechaDesde.Text, "mm/dd/yyyy") & "# ) AND (([Altas de Datos].IDprov) =  " & lblidx.Caption & " )  And (([Altas de Datos].Anulado) = False)) " & _
          " ORDER BY [Altas de Datos].FECHA, [Altas de Datos].NUMERO "
    
    
    
    
    
    rs.Open sql, conn, adLockOptimistic
    If (rs.EOF And rs.BOF) = False Then
        rs.MoveFirst
        Do While Not rs.EOF
            Select Case rs!Tipo
                Case 1, 4, 5:
                    saldo = saldo + rs!total
                Case 2:
                    saldo = saldo + rs!total
                Case 3, 7:
                    saldo = saldo - rs!total
            End Select
            rs.MoveNext
        Loop
    End If
    rs.Close
    
    gridCtaCte.Rows = gridCtaCte.Rows + 1
    gridCtaCte.TextMatrix(1, 1) = ""
    gridCtaCte.TextMatrix(1, 2) = Left$(lblnombrecliente.Caption, 23)
    gridCtaCte.TextMatrix(1, 3) = "Saldo Anterior"
    'gridCtaCte.TextMatrix(1, 9) = Saldototals
    gridCtaCte.TextMatrix(1, 9) = saldo
    gridCtaCte.TextMatrix(1, 9) = Format(gridCtaCte.TextMatrix(1, 9), fmtIMPORTE2)
    'gridCtaCte.TextMatrix(1, 7) = Format(saldo, fmtimporte2)
    
   
    'sql = " SELECT Ctacte.Fecha, Ctacte.NroCompbte, Ctacte.id, Ctacte.Codigo, Ctacte.Nombre, Ctacte.IDcliente, Ctacte.Nrosuc, Ctacte.CondVta, Ctacte.Total, Ctacte.Tipo, Ctacte.Anulado " & _
         " From Ctacte " & _
         " WHERE ( ((Ctacte.Fecha) Between #" & Format(TextFechaDesde.Text, "mm/dd/yyyy") & "#" & " and # " & Format(TextFechaHasta.Text, "mm/dd/yyyy") & "#) AND ((Ctacte.Codigo) = " & Me.lblcodcliente.Caption & " ) AND ((Ctacte.CondVta)='Cta. cte.') AND ((Ctacte.Anulado)=False)) " & _
         " ORDER BY Ctacte.Fecha, Ctacte.NroCompbte "
    
    
    
    End If
    
    
    
    sql = " SELECT [Altas de Datos].ID, [Altas de Datos].FECHA, [Altas de Datos].NROSUC, [Altas de Datos].NUMERO, [Altas de Datos].Idprov, [Altas de Datos].CODIGO, [Altas de Datos].RAZONSOCIAL, [Altas de Datos].NETO, [Altas de Datos].TOTAL, [Altas de Datos].TIPO, [Altas de Datos].Anulado    , [Altas de Datos].flato   " & _
          " From [Altas de Datos] " & _
          " Where ((([Altas de Datos].Fecha) Between #" & Format(TextFechaDesde.Text, "mm/dd/yyyy") & "#" & " and # " & Format(TextFechaHasta.Text, "mm/dd/yyyy") & "#) AND (([Altas de Datos].IDprov) =  " & lblidx.Caption & " )  AND (([Altas de Datos].flato) =  " & Me.lblflato.BorderStyle & " )    AND  (([Altas de Datos].Anulado) = False)) " & _
          " ORDER BY [Altas de Datos].FECHA,  [Altas de Datos].TIPO ,   [Altas de Datos].NUMERO "

    
    
    
    
    
    rs.Open sql, conn, adLockOptimistic
    
    If (rs.BOF And rs.EOF) = False Then
        rs.MoveFirst
        Do While Not rs.EOF
            Select Case rs!Tipo
                Case 1, 2, 4, 5:
                    gridCtaCte.Rows = gridCtaCte.Rows + 1
                    gridCtaCte.TextMatrix(gridCtaCte.Rows - 1, 1) = rs!Fecha
                    gridCtaCte.TextMatrix(gridCtaCte.Rows - 1, 2) = Left$(lblnombrecliente.Caption, 23)
                    
                    If rs!Tipo = 1 Then
                        comprobante = "Factura"
                    ElseIf rs!Tipo = 2 Then
                        comprobante = "Nota de Débito"
                    ElseIf rs!Tipo = 4 Then
                        comprobante = "Ticket"
                    ElseIf rs!Tipo = 5 Then
                        comprobante = "Lote Ticket"
                    End If
                    
                    
                    gridCtaCte.TextMatrix(gridCtaCte.Rows - 1, 3) = comprobante
                    gridCtaCte.TextMatrix(gridCtaCte.Rows - 1, 4) = Format(rs!Numero, "00000000")
                    gridCtaCte.TextMatrix(gridCtaCte.Rows - 1, 5) = Format(rs!total, fmtIMPORTE2)
                    gridCtaCte.TextMatrix(gridCtaCte.Rows - 1, 7) = rs.Fields!total
                    gridCtaCte.Col = 7
                    gridCtaCte.TextMatrix(gridCtaCte.Rows - 1, 7) = Format(gridCtaCte.TextMatrix(gridCtaCte.Rows - 1, 7), fmtIMPORTE2)
                    If Not Len(Trim$(gridCtaCte.TextMatrix(gridCtaCte.Rows - 1, 7))) = 0 Then
                        saldo = saldo + CCur(gridCtaCte.TextMatrix(gridCtaCte.Rows - 1, 7))
                        gridCtaCte.TextMatrix(gridCtaCte.Rows - 1, 9) = Format(saldo, fmtIMPORTE2)
                    End If
                    nLinea = nLinea + 1
                Case 3, 7:
                    gridCtaCte.Rows = gridCtaCte.Rows + 1
                    gridCtaCte.TextMatrix(gridCtaCte.Rows - 1, 1) = rs!Fecha
                    gridCtaCte.TextMatrix(gridCtaCte.Rows - 1, 2) = Left$(lblnombrecliente.Caption, 23)
                    If rs!Tipo = 3 Then
                        comprobante = "Nota de Crédito"
                    Else
                        comprobante = "Orden de pago"
                    End If
                    gridCtaCte.TextMatrix(gridCtaCte.Rows - 1, 3) = comprobante
                    gridCtaCte.TextMatrix(gridCtaCte.Rows - 1, 4) = Format(rs!Numero, "00000000")
                    gridCtaCte.TextMatrix(gridCtaCte.Rows - 1, 5) = Format(rs!total, fmtIMPORTE2)
                    'GridCtaCte.TextMatrix(GridCtaCte.Rows - 1, 6) = "0"
                    gridCtaCte.TextMatrix(gridCtaCte.Rows - 1, 8) = Format(rs!total, fmtIMPORTE2)
                    saldo = saldo - CCur(gridCtaCte.TextMatrix(gridCtaCte.Rows - 1, 8))
                    gridCtaCte.TextMatrix(gridCtaCte.Rows - 1, 9) = Format(saldo, fmtIMPORTE2)
            End Select
            rs.MoveNext
        Loop
    End If
    rs.Close
End If

End Sub





