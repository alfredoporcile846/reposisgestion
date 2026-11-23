VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form FormSALDOSIMPAGOSCLIENTES 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Consulta de Saldos Impagos por Cliente"
   ClientHeight    =   7050
   ClientLeft      =   3870
   ClientTop       =   2625
   ClientWidth     =   10230
   ForeColor       =   &H80000008&
   Icon            =   "Simpcli.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   7050
   ScaleWidth      =   10230
   Begin VB.Frame Frame2 
      Height          =   1335
      Left            =   6480
      TabIndex        =   3
      Top             =   0
      Width           =   3615
      Begin VB.CommandButton btnCancelar 
         Caption         =   "Cerrar"
         Height          =   795
         Left            =   2400
         Picture         =   "Simpcli.frx":0442
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   360
         Width           =   1050
      End
      Begin VB.CommandButton btnImprimir 
         Cancel          =   -1  'True
         Caption         =   "Imprimir"
         Height          =   795
         Left            =   1320
         Picture         =   "Simpcli.frx":058C
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   360
         Width           =   1035
      End
      Begin VB.CommandButton cmdbuscar 
         Caption         =   "Buscar"
         Height          =   795
         Left            =   240
         Picture         =   "Simpcli.frx":2286
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   360
         Width           =   1035
      End
   End
   Begin VB.Frame Frame1 
      Height          =   1335
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   6495
      Begin VB.CommandButton btnquitarnombre 
         Height          =   315
         Left            =   5880
         Picture         =   "Simpcli.frx":2883
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   780
         Width           =   375
      End
      Begin VB.CommandButton btnaddcliente 
         Caption         =   "...."
         Height          =   315
         Left            =   5520
         TabIndex        =   7
         Top             =   780
         Width           =   375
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
         TabIndex        =   11
         Top             =   480
         Width           =   1575
      End
      Begin VB.Label lblnombrecliente 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   960
         TabIndex        =   10
         Top             =   780
         Width           =   4575
      End
      Begin VB.Label lblcodcliente 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   120
         TabIndex        =   9
         Top             =   780
         Width           =   855
      End
   End
   Begin MSFlexGridLib.MSFlexGrid grdsaldosclientes 
      Height          =   4575
      Left            =   0
      TabIndex        =   1
      Top             =   1320
      Width           =   10095
      _ExtentX        =   17806
      _ExtentY        =   8070
      _Version        =   393216
   End
   Begin VB.Label lblflato 
      Height          =   255
      Left            =   8400
      TabIndex        =   0
      Top             =   120
      Width           =   975
   End
End
Attribute VB_Name = "FormSALDOSIMPAGOSCLIENTES"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Dim conn As New ADODB.Connection
Dim Y As Single


Dim IdClientex As Long


Private Sub btnaddcliente_Click()

OPIMPRIMIR = ""

OPIMPRIMIR = "CONSCLIIMPAGOS"
frmBUSCLIENTES.Show vbModal
OPIMPRIMIR = ""


End Sub

Private Sub btnCancelar_Click()
Unload Me
End Sub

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
    .CurrentX = 1
    .CurrentY = Y
    .FontBold = True
    Printer.Print "Saldos Impagos"
    Y = Y + 1
    .CurrentX = 0.5
    .CurrentY = Y
    Printer.Print "Cliente: " & Me.lblnombrecliente.Caption
    Y = Y + 1
    .CurrentX = 0.5
    .CurrentY = Y
    .FontBold = True
   Printer.Line (0, Y)-(.ScaleWidth, Y)
    Y = Y + 0.5
    'cuerpo
    .CurrentX = 0.5
    .CurrentY = Y
    Printer.Print "Fecha"
    .CurrentX = 2.5
    .CurrentY = Y
    Printer.Print "N° Compbte."
    .CurrentX = 5
    .CurrentY = Y
    Printer.Print "Importe"
    .CurrentX = 7
    .CurrentY = Y
    Printer.Print "Imp. Aplicado"
    .CurrentX = 10
    .CurrentY = Y
    Printer.Print "SaldoxComp."
    .CurrentX = 12.5
    .CurrentY = Y
    Printer.Print "Acumulado"
    Y = Y + 0.5
    Printer.Line (0, Y)-(.ScaleWidth, Y)
    Y = Y + 0.3
End With

End Sub
Private Sub BtnImprimir_Click()
Dim i  As Integer
Printer.PaperSize = vbPRPSA4
Printer.ScaleMode = vbCentimeters

Call Header

For i = 1 To grdsaldosclientes.Rows - 1
    With Printer
    If Printer.CurrentY > (Printer.ScaleHeight - 3) Then
        Printer.NewPage
        Call Header
    End If
         Y = Y + 0.4
        .Font.Size = 10
        .CurrentX = 0.5 '2
        .CurrentY = Y
        Printer.Print grdsaldosclientes.TextMatrix(i, 1) 'Fecha
        .CurrentX = 2.5
        .CurrentY = Y
        Printer.Print grdsaldosclientes.TextMatrix(i, 2) 'Nº Compbte
        
        .CurrentX = 6.5 - Printer.TextWidth(grdsaldosclientes.TextMatrix(i, 5))
        .CurrentY = Y
        Printer.Print grdsaldosclientes.TextMatrix(i, 5) 'Importe
        
        .CurrentX = 9 - Printer.TextWidth(grdsaldosclientes.TextMatrix(i, 6))
        .CurrentY = Y
        Printer.Print grdsaldosclientes.TextMatrix(i, 6) 'Imp. Aplicado
        
        .CurrentX = 12 - Printer.TextWidth(grdsaldosclientes.TextMatrix(i, 7))
        .CurrentY = Y
        Printer.Print grdsaldosclientes.TextMatrix(i, 7) 'SaldoxComp
        
        .CurrentX = 14.5 - Printer.TextWidth(grdsaldosclientes.TextMatrix(i, 8))
        .CurrentY = Y
        Printer.Print grdsaldosclientes.TextMatrix(i, 8) 'Acumulado
                
    End With
Next i
Printer.EndDoc
End Sub

Private Sub btnquitarnombre_Click()

lblcodcliente.Caption = ""
lblnombrecliente.Caption = ""

Call SeteoGrilla


End Sub

Private Sub cmdbuscar_Click()
If Not Me.lblcodcliente.Caption = "" Then
    grdsaldosclientes.Rows = 1
    Call SaldosImpagos
End If
End Sub

Private Sub SeteoGrilla()

With grdsaldosclientes
    .Cols = 9
    .ColWidth(0) = 50
    .ColWidth(1) = .Width / 8 - 65
    .ColWidth(2) = .Width / 5 - 65
    .ColWidth(3) = .Width / 8 - 65
    .ColWidth(4) = 0    '     .Width / 8 - 66
    .ColWidth(5) = .Width / 8 - 66
    .ColWidth(6) = .Width / 8 - 66
    
    .ColWidth(7) = .Width / 8 - 66
    .ColWidth(8) = .Width / 8 - 66
    
    .Row = 0

    .Col = 1
    .Text = "Fecha"

    .Col = 2
    .Text = "Compbte Nº"

    .Col = 3
    .Text = "Importe"

    .Col = 4
    .Text = "Des P.Pago"
    
    .Col = 5
    .Text = "Total"
    
    
    .Col = 6
    .Text = "Imp. Aplicado"

    .Col = 7
    .Text = "Saldo x Comp."

    .Col = 8
    .Text = "Acumulado"



End With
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
Call SeteoGrilla


    Call PieDeFormulario(Me)
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)
  lblflato.Caption = ""
End Sub

Private Sub Form_Unload(Cancel As Integer)




    On Error Resume Next
    conn.Close




End Sub

Private Sub SaldosImpagosPRORRATEO()

Dim acumulado As Currency
Dim saldo As Currency
Dim saldoAcredor As Currency

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim sql As String
Dim comprobante As String

saldo = 0
acumulado = 0


sql = " SELECT Ctacte.Codigo, Ctacte.CondVta, Sum(Ctacte.Total) AS SumaDeTotal, Ctacte.Anulado " & _
      " From Ctacte  Where (((Ctacte.Tipo) = 3 Or (Ctacte.Tipo) = 7)) " & _
      " GROUP BY Ctacte.Codigo, Ctacte.CondVta, Ctacte.Anulado " & _
      " HAVING (((Ctacte.Codigo)= " & Me.lblcodcliente.Caption & ") AND ((Ctacte.CondVta)='Cta.Cte.') AND ((Ctacte.Anulado)=False))"

rs.Open sql, conn, adLockOptimistic

If (rs.BOF And rs.EOF) = False Then
    
    saldoAcredor = rs.Fields("SumaDeTotal").Value
Else
    saldoAcredor = 0
End If

rs.Close


    sql = " SELECT SaldosIni.Id, SaldosIni.CP, SaldosIni.Idcp, SaldosIni.cod, SaldosIni.tipo, SaldosIni.fechaalta, SaldosIni.fechamod, SaldosIni.saldo " & _
          " From SaldosIni WHERE (((SaldosIni.CP)='C') AND ((SaldosIni.cod) =  " & Me.lblcodcliente.Caption & " ))"

    rs.Open sql, conn, adLockOptimistic
    If (rs.EOF And rs.BOF) = False Then
        If rs.Fields!Tipo = "D" Then
            If saldoAcredor >= rs.Fields!saldo Then
                saldoAcredor = saldoAcredor - rs.Fields!saldo
            Else
                With Me.grdsaldosclientes
                    .Rows = .Rows + 1
                    .TextMatrix(.Rows - 1, 1) = rs.Fields!Fechamod
                    .TextMatrix(.Rows - 1, 2) = "Saldo Inicial"
                    .TextMatrix(.Rows - 1, 3) = Format(rs.Fields!saldo, fmtIMPORTE2)
                    saldo = rs.Fields!saldo - saldoAcredor
            
                    .TextMatrix(.Rows - 1, 5) = rs.Fields!saldo
                    .TextMatrix(.Rows - 1, 5) = Format(.TextMatrix(.Rows - 1, 5), fmtIMPORTE2)
                
                    .TextMatrix(.Rows - 1, 6) = Format(saldoAcredor, fmtIMPORTE2)
                    saldoAcredor = 0
                
                    .TextMatrix(.Rows - 1, 7) = Format(saldo, fmtIMPORTE2)
            
                    acumulado = acumulado + saldo
                    .TextMatrix(.Rows - 1, 8) = Format(acumulado, fmtIMPORTE2)
                End With
            End If
        Else
            saldoAcredor = saldoAcredor + rs.Fields!saldo
        End If
    End If
    rs.Close


sql = " SELECT Ctacte.Fecha, Ctacte.NroCompbte, Ctacte.Codigo, Ctacte.Nombre, Ctacte.CondVta, Ctacte.Total, Ctacte.Anulado,  Ctacte.tipo " & _
      " From Ctacte " & _
      " Where (((Ctacte.Codigo) = " & Me.lblcodcliente.Caption & " ) And ((Ctacte.CondVta) = 'Cta.Cte.') And ((Ctacte.total) > 0) And ((Ctacte.Tipo) = 1 Or (Ctacte.Tipo) = 2) And ((Ctacte.Anulado) = False)) " & _
      " ORDER BY Ctacte.Fecha, Ctacte.NroCompbte "


rs.Open sql, conn, adLockOptimistic

If (rs.BOF And rs.EOF) = False Then
    With grdsaldosclientes
        rs.MoveFirst
        Do While Not rs.EOF
            If rs!Tipo = 1 Then
                comprobante = "FC"
            ElseIf rs!Tipo = 2 Then
                comprobante = "ND"
            ElseIf rs!Tipo = 7 Then
                comprobante = "RC"
            ElseIf rs!Tipo = 3 Then
                comprobante = "Nc"
            End If
            
            If saldoAcredor >= rs!total Then
                saldoAcredor = saldoAcredor - rs!total
                rs.MoveNext
            Else
                'saldoAcredor = saldoAcredor - rs!total
                .Rows = .Rows + 1
                .TextMatrix(.Rows - 1, 1) = rs!Fecha
                .TextMatrix(.Rows - 1, 2) = comprobante & " " & rs!nrocompbte
                .TextMatrix(.Rows - 1, 3) = Format(rs!total, fmtIMPORTE2)
                'saldo = rs!total - IIf(IsNull(rs!impreci), 0, rs!impreci)
                saldo = rs!total - saldoAcredor
            
                .TextMatrix(.Rows - 1, 5) = rs.Fields!total
                .TextMatrix(.Rows - 1, 5) = Format(.TextMatrix(.Rows - 1, 5), fmtIMPORTE2)
            
                .TextMatrix(.Rows - 1, 6) = Format(saldoAcredor, fmtIMPORTE2)
                saldoAcredor = 0
            
                .TextMatrix(.Rows - 1, 7) = Format(saldo, fmtIMPORTE2)
            
                acumulado = acumulado + saldo
                .TextMatrix(.Rows - 1, 8) = Format(acumulado, fmtIMPORTE2)
            
                rs.MoveNext
            End If
        Loop
    End With
End If
rs.Close


End Sub

Private Sub lblflato_Click()
  lblflato.BorderStyle = IIf(lblflato.BorderStyle = 0, 1, 0)
End Sub

Private Sub lblflato_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)
 lblflato.Caption = "*"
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
            Me.lblcodcliente.Caption = rs.Fields("CodCli").Value
            Me.lblnombrecliente.Caption = rs.Fields("RazonSoc").Value
            
            IdClientex = nrocliente

        
        End If
    End If
    
    rs.Close
End Function


























Private Sub SaldosImpagos()

Dim acumulado As Double
Dim saldo As Double
Dim saldoAcredor As Double
Dim safavor As Double
Dim sql As String
Dim comprobante As String
Dim cdes As Boolean
Dim OPSN As Boolean

cdes = False

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset



saldo = 0
acumulado = 0
saldoAcredor = 0

OPSN = False

    
    sql = "  SELECT Factxreci.Idcli, Factxreci.Tipocomp, Sum(Factxreci.Pagado) AS SumaDePagado " & _
          "  From FactXReci " & _
          "  GROUP BY Factxreci.Idcli, Factxreci.Tipocomp " & _
          "  HAVING (((Factxreci.Idcli)= " & IdClientex & " ) AND ((Factxreci.Tipocomp)='S. Ant.')) "
    
    rs.Open sql, conn, adLockOptimistic
    If (rs.EOF And rs.BOF) = False Then
        OPSN = True
    End If
    rs.Close
    
    
    
    
    If OPSN = True Then
    
         sql = "  SELECT Factxreci.Idcli, SaldosIni.fechaalta, SaldosIni.fechamod, SaldosIni.saldo, Sum(Factxreci.Pagado) AS SumaDePagado, SaldosIni.CP, SaldosIni.tipo " & _
              " FROM SaldosIni INNER JOIN Factxreci ON SaldosIni.Id = Factxreci.Idcompbte " & _
              " GROUP BY Factxreci.Idcli, SaldosIni.fechaalta, SaldosIni.fechamod, SaldosIni.saldo, SaldosIni.CP, SaldosIni.tipo " & _
              " HAVING (((Factxreci.Idcli)=  " & IdClientex & "  ) AND ((Sum(Factxreci.Pagado)) Is Null Or (Sum(Factxreci.Pagado))<[saldosini].[saldo]) AND ((SaldosIni.CP)='C')) "

        '.ColumnHeaders.Add , , "Importe", 1600, lvwColumnRight
        '.ColumnHeaders.Add , , "Cancelado", 1600, lvwColumnRight
        '.ColumnHeaders.Add , , "Resta", 1600, lvwColumnRight
        '.ColumnHeaders.Add , , "Paga", 1600, lvwColumnRight
        
        rs.Open sql, conn, adLockOptimistic
        If (rs.EOF And rs.BOF) = False Then
            With Me.grdsaldosclientes
                .Rows = .Rows + 1
                .TextMatrix(.Rows - 1, 1) = rs.Fields!Fechamod
                .TextMatrix(.Rows - 1, 2) = "Saldo Inicial"
                .TextMatrix(.Rows - 1, 3) = Format(rs.Fields!saldo, fmtIMPORTE2)
            
                '.TextMatrix(.Rows - 1, 5) = IIf(rs!Tipo = "H", rs.Fields!saldo * -1, rs.Fields!saldo)
                
                .TextMatrix(.Rows - 1, 5) = rs.Fields!saldo
                .TextMatrix(.Rows - 1, 5) = Format(.TextMatrix(.Rows - 1, 5), fmtIMPORTE2)
            
                .TextMatrix(.Rows - 1, 6) = Format(rs.Fields!SumaDePagado, fmtIMPORTE2)
            
                .TextMatrix(.Rows - 1, 7) = rs.Fields!saldo - rs.Fields!SumaDePagado
                
                If rs!Tipo = "H" Then
                    acumulado = acumulado - CDbl(.TextMatrix(.Rows - 1, 7))
                Else
                    acumulado = acumulado + CDbl(.TextMatrix(.Rows - 1, 7))
                End If
                
                .TextMatrix(.Rows - 1, 7) = Format(.TextMatrix(.Rows - 1, 7), fmtIMPORTE2)
                .TextMatrix(.Rows - 1, 8) = Format(acumulado, fmtIMPORTE2)
            End With
        End If
        rs.Close
    End If

        
    
    
    If OPSN = False Then
        sql = " SELECT SaldosIni.Id, SaldosIni.CP, SaldosIni.Idcp, SaldosIni.cod, SaldosIni.tipo, SaldosIni.fechaalta, SaldosIni.fechamod, SaldosIni.saldo " & _
              " From SaldosIni WHERE (((SaldosIni.CP)='C') AND ((SaldosIni.Idcp)= " & IdClientex & " )) "
        
        rs.Open sql, conn, adLockOptimistic
        
        If (rs.EOF And rs.BOF) = False Then
            If rs.Fields!Tipo = "D" Then
                With Me.grdsaldosclientes
                    .Rows = .Rows + 1
                    .TextMatrix(.Rows - 1, 1) = rs.Fields!Fechamod
                    .TextMatrix(.Rows - 1, 2) = "Saldo Inicial"
                    .TextMatrix(.Rows - 1, 3) = Format(0, fmtIMPORTE2)
                    .TextMatrix(.Rows - 1, 5) = 0
                    .TextMatrix(.Rows - 1, 5) = Format(.TextMatrix(.Rows - 1, 5), fmtIMPORTE2)
                    .TextMatrix(.Rows - 1, 6) = Format(0, fmtIMPORTE2)
                    .TextMatrix(.Rows - 1, 7) = 0
                    acumulado = acumulado + CDbl(rs.Fields!saldo)
                    .TextMatrix(.Rows - 1, 7) = Format(.TextMatrix(.Rows - 1, 7), fmtIMPORTE2)
                    .TextMatrix(.Rows - 1, 8) = Format(acumulado, fmtIMPORTE2)
                End With
            Else
                With Me.grdsaldosclientes
                    .Rows = .Rows + 1
                    .TextMatrix(.Rows - 1, 1) = rs.Fields!Fechamod
                    .TextMatrix(.Rows - 1, 2) = "Saldo Inicial"
                    .TextMatrix(.Rows - 1, 3) = Format(0, fmtIMPORTE2)
                    .TextMatrix(.Rows - 1, 5) = 0
                    .TextMatrix(.Rows - 1, 5) = Format(.TextMatrix(.Rows - 1, 5), fmtIMPORTE2)
                    .TextMatrix(.Rows - 1, 6) = Format(0, fmtIMPORTE2)
                    .TextMatrix(.Rows - 1, 7) = 0
                    acumulado = acumulado - CDbl(rs.Fields!saldo)
                    .TextMatrix(.Rows - 1, 7) = Format(.TextMatrix(.Rows - 1, 7) * -1, fmtIMPORTE2)
                    .TextMatrix(.Rows - 1, 8) = Format(acumulado, fmtIMPORTE2)
                End With
            End If
        End If
        rs.Close
    End If
    
    
    
    
    
    
   sql = " SELECT Ctacte.IDcliente, Ctacte.Fecha, Ctacte.Nrosuc, Ctacte.NroCompbte, Ctacte.Letra, Ctacte.Tipo, Ctacte.Anulado, Ctacte.Total, Sum(Factxreci.Pagado) AS SumaDePagado, Ctacte.flato, Ctacte.Autorizado, IIf([ctacte].[flato]=1,'PRE',IIf([ctacte].[tipo]=1,'FC','ND')) AS tiposs " & _
         " FROM Ctacte LEFT JOIN Factxreci ON Ctacte.id = Factxreci.Idcompbte " & _
         " GROUP BY Ctacte.IDcliente, Ctacte.Fecha, Ctacte.Nrosuc, Ctacte.NroCompbte, Ctacte.Letra, Ctacte.Tipo, Ctacte.Anulado, Ctacte.Total, Ctacte.flato, Ctacte.Autorizado, IIf([ctacte].[flato]=1,'PRE',IIf([ctacte].[tipo]=1,'FC','ND')) " & _
         " Having (((Ctacte.idcliente) = " & IdClientex & " ) AND  ((Ctacte.Tipo) = 1 Or (Ctacte.Tipo) = 2) And ((Ctacte.Anulado) = 0 ) And ((Sum(FactXReci.pagado)) Is Null Or (Sum(FactXReci.pagado)) < [Ctacte].[total]) And ((Ctacte.flato) = 0) And ((Ctacte.Autorizado) = 1 )) Or (((Ctacte.idcliente) =  " & IdClientex & " ) And ((Ctacte.Tipo) = 1 Or (Ctacte.Tipo) = 2) And ((Ctacte.Anulado) = 0) And ((Sum(FactXReci.pagado)) Is Null Or (Sum(FactXReci.pagado)) < [Ctacte].[total]) And ((Ctacte.flato) = 1)) " & _
         " ORDER BY Ctacte.Fecha, Ctacte.Nrosuc, Ctacte.NroCompbte "
    
    
    
    
    
    
    rs.Open sql, conn, adLockOptimistic
    If (rs.BOF And rs.EOF) = False Then
        With grdsaldosclientes
            rs.MoveFirst
            Do While Not rs.EOF
                If rs!Tipo = 1 Then
                    comprobante = "FC"
                ElseIf rs!Tipo = 2 Then
                    comprobante = "ND"
                ElseIf rs!Tipo = 7 Then
                    comprobante = "RC"
                ElseIf rs!Tipo = 3 Then
                    comprobante = "NC"
                End If
                .Rows = .Rows + 1
            
                .TextMatrix(.Rows - 1, 1) = rs!Fecha
                
                If rs.Fields!FLATO = 1 Then
                    .TextMatrix(.Rows - 1, 2) = rs.Fields!tiposs & "  " & rs!NroSuc & " - " & rs!nrocompbte
                Else
                    .TextMatrix(.Rows - 1, 2) = rs.Fields!tiposs & rs.Fields!letra & "  " & rs!NroSuc & " - " & rs!nrocompbte
                End If
                
                
                .TextMatrix(.Rows - 1, 3) = Format(rs!total, fmtIMPORTE2)
                .TextMatrix(.Rows - 1, 5) = rs.Fields!total
                .TextMatrix(.Rows - 1, 5) = Format(.TextMatrix(.Rows - 1, 5), fmtIMPORTE2)
                
                If IsNumeric(rs.Fields!SumaDePagado) Then
                    saldo = rs.Fields!SumaDePagado
                Else
                    saldo = 0
                End If
            
                .TextMatrix(.Rows - 1, 6) = saldo
                .TextMatrix(.Rows - 1, 6) = Format(.TextMatrix(.Rows - 1, 6), fmtIMPORTE2)
            
                .TextMatrix(.Rows - 1, 7) = rs.Fields!total - saldo
                .TextMatrix(.Rows - 1, 7) = Format(.TextMatrix(.Rows - 1, 7), fmtIMPORTE2)
            
            
                acumulado = acumulado + IIf(rs!Tipo = 3, ((rs.Fields!total - saldo) * -1), (rs.Fields!total - saldo))
                .TextMatrix(.Rows - 1, 8) = Format(acumulado, fmtIMPORTE2)
            
                rs.MoveNext
            Loop
        End With
    End If
    rs.Close



'Dim i As Integer

'For i = 1 To Me.grdsaldosclientes.Rows - 1
'    If CDbl(Me.grdsaldosclientes.TextMatrix(i, 8)) = 0 Then
'        Me.grdsaldosclientes.RemoveItem (i)
'        Exit For
'    End If
'Next i


End Sub














