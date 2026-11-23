VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form FormSALDOSIMPAGOSPROVEEDORES 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Consulta de Saldos Impagos por Proveedor"
   ClientHeight    =   7140
   ClientLeft      =   3795
   ClientTop       =   2205
   ClientWidth     =   10200
   Icon            =   "FormSALDOSIMPAGOSPROVEEDORESXCant.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7140
   ScaleWidth      =   10200
   Begin VB.Frame Frame1 
      Height          =   1335
      Left            =   0
      TabIndex        =   4
      Top             =   0
      Width           =   6495
      Begin VB.CommandButton btnaddcliente 
         Caption         =   "...."
         Height          =   315
         Left            =   5520
         TabIndex        =   6
         Top             =   780
         Width           =   375
      End
      Begin VB.CommandButton btnquitarnombre 
         Height          =   315
         Left            =   5880
         Picture         =   "FormSALDOSIMPAGOSPROVEEDORESXCant.frx":0442
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   780
         Width           =   375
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
      Begin VB.Label lblnombrecliente 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   960
         TabIndex        =   8
         Top             =   780
         Width           =   4575
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Proveedor:"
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
         TabIndex        =   7
         Top             =   480
         Width           =   1575
      End
   End
   Begin VB.Frame Frame2 
      Height          =   1335
      Left            =   6480
      TabIndex        =   0
      Top             =   0
      Width           =   3615
      Begin VB.CommandButton cmdbuscar 
         Caption         =   "Buscar"
         Height          =   795
         Left            =   240
         Picture         =   "FormSALDOSIMPAGOSPROVEEDORESXCant.frx":09CC
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   360
         Width           =   1035
      End
      Begin VB.CommandButton btnImprimir 
         Cancel          =   -1  'True
         Caption         =   "Imprimir"
         Height          =   795
         Left            =   1320
         Picture         =   "FormSALDOSIMPAGOSPROVEEDORESXCant.frx":0FC9
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   360
         Width           =   1035
      End
      Begin VB.CommandButton btnCancelar 
         Caption         =   "Cerrar"
         Height          =   795
         Left            =   2400
         Picture         =   "FormSALDOSIMPAGOSPROVEEDORESXCant.frx":2CC3
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   360
         Width           =   1050
      End
   End
   Begin MSFlexGridLib.MSFlexGrid grdsaldosclientes 
      Height          =   4455
      Left            =   0
      TabIndex        =   10
      Top             =   1320
      Width           =   10095
      _ExtentX        =   17806
      _ExtentY        =   7858
      _Version        =   393216
   End
   Begin VB.Label lblflato 
      Height          =   375
      Left            =   0
      TabIndex        =   11
      Top             =   6000
      Width           =   975
   End
End
Attribute VB_Name = "FormSALDOSIMPAGOSPROVEEDORES"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Dim conn As New ADODB.Connection
Dim Y As Single

Dim Idproveedor As Long





Private Sub btnaddcliente_Click()

OPIMPRIMIR = "IMPAGOSXPROVEE"
frmBUSPROVEEDORES.Show vbModal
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
    Printer.Print "Proveedor: " & Me.lblnombrecliente.Caption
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
    'Call SaldosImpagosCOMPESADO

End If
End Sub

Private Sub SeteoGrilla()

With grdsaldosclientes
    .Cols = 9
    .Rows = 1
    .ColWidth(0) = 60
    .ColWidth(1) = 1200 '.Width / 8 - 65
    .ColWidth(2) = 2000  '.Width / 7 - 65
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

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
  lblflato.Caption = ""
End Sub

Private Sub Form_Unload(Cancel As Integer)




    On Error Resume Next
    conn.Close




End Sub

Private Sub SaldosImpagosMMM()



Dim acumulado As Currency
Dim saldo As Currency
Dim saldoAcredor As Currency

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset
Dim sql As String
Dim comprobante As String

Dim OPSN As Boolean


OPSN = False

saldo = 0
acumulado = 0
saldoAcredor = 0


    sql = " SELECT ComprobantesXOP.Idproveedor, ComprobantesXOP.TipoComp, Sum(ComprobantesXOP.Pagado) AS SumaDePagado " & _
          " From ComprobantesXOP " & _
          " GROUP BY ComprobantesXOP.Idproveedor, ComprobantesXOP.TipoComp " & _
          " HAVING (((ComprobantesXOP.Idproveedor)=  " & Idproveedor & " ) AND ((ComprobantesXOP.TipoComp)='S. Ant.')) "
    rs.Open sql, conn, adLockOptimistic
    If (rs.EOF And rs.BOF) = False Then
        OPSN = True
    End If
    rs.Close
    
    If OPSN = True Then
    
        sql = " SELECT ComprobantesXOP.Idproveedor, ComprobantesXOP.TipoComp, SaldosIni.fechaalta, SaldosIni.fechamod, SaldosIni.saldo, Sum(ComprobantesXOP.Pagado) AS SumaDePagado, SaldosIni.CP " & _
              " FROM SaldosIni LEFT JOIN ComprobantesXOP ON SaldosIni.Idcp = ComprobantesXOP.Idproveedor " & _
              " GROUP BY ComprobantesXOP.Idproveedor, ComprobantesXOP.TipoComp, SaldosIni.fechaalta, SaldosIni.fechamod, SaldosIni.saldo, SaldosIni.CP " & _
              " HAVING (((ComprobantesXOP.Idproveedor)= " & Idproveedor & " ) AND ((ComprobantesXOP.TipoComp)='S. Ant.') AND ((Sum(ComprobantesXOP.Pagado)) Is Null Or (Sum(ComprobantesXOP.Pagado))<[saldosini].[saldo]) AND ((SaldosIni.CP)='P')) "

    
        rs.Open sql, conn, adLockOptimistic
        If (rs.EOF And rs.BOF) = False Then
            With Me.grdsaldosclientes
                .Rows = .Rows + 1
                .TextMatrix(.Rows - 1, 1) = rs.Fields!Fechamod
                .TextMatrix(.Rows - 1, 2) = "Saldo Inicial"
                .TextMatrix(.Rows - 1, 3) = Format(rs.Fields!saldo, fmtIMPORTE2)
            
                .TextMatrix(.Rows - 1, 5) = rs.Fields!saldo
                .TextMatrix(.Rows - 1, 5) = Format(.TextMatrix(.Rows - 1, 5), fmtIMPORTE2)
            
                .TextMatrix(.Rows - 1, 6) = Format(rs.Fields!SumaDePagado, fmtIMPORTE2)
            
                .TextMatrix(.Rows - 1, 7) = rs.Fields!saldo - rs.Fields!SumaDePagado
                acumulado = acumulado + CDbl(.TextMatrix(.Rows - 1, 7))
                .TextMatrix(.Rows - 1, 7) = Format(.TextMatrix(.Rows - 1, 7), fmtIMPORTE2)
                .TextMatrix(.Rows - 1, 8) = Format(acumulado, fmtIMPORTE2)
            End With
        End If
        rs.Close
    End If
    
    If OPSN = False Then
        sql = " SELECT SaldosIni.Id, SaldosIni.CP, SaldosIni.Idcp, SaldosIni.cod, SaldosIni.tipo, SaldosIni.fechaalta, SaldosIni.fechamod, SaldosIni.saldo " & _
                " From SaldosIni WHERE (((SaldosIni.CP)='P') AND ((SaldosIni.Idcp)= " & Idproveedor & " ))   "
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
                acumulado = acumulado - CDbl(rs.Fields!saldo)
            End If
        End If
        rs.Close
    End If

    
    
    
    
    sql = " SELECT ComprobantesXOP.Idcompbte, [Altas de Datos].FECHA, [Altas de Datos].Idprov, [Altas de Datos].TOTAL, Sum(ComprobantesXOP.Pagado) AS SumaDePagado, ComprobantesXOP.TipoComp, [Altas de Datos].TIPO, [Altas de Datos].NROSUC, [Altas de Datos].NUMERO, [Altas de Datos].ID " & _
          " FROM [Altas de Datos] LEFT JOIN ComprobantesXOP ON [Altas de Datos].ID = ComprobantesXOP.Idcompbte " & _
          " GROUP BY ComprobantesXOP.Idcompbte, [Altas de Datos].FECHA, [Altas de Datos].Idprov, [Altas de Datos].TOTAL, ComprobantesXOP.TipoComp, [Altas de Datos].TIPO, [Altas de Datos].NROSUC, [Altas de Datos].NUMERO, [Altas de Datos].ID " & _
          " Having ((([Altas de Datos].IDprov) = " & Idproveedor & " ) And ((Sum(ComprobantesXOP.Pagado)) Is Null Or (Sum(ComprobantesXOP.Pagado)) < Sum([Altas de Datos].[total])) And (([Altas de Datos].Tipo) = 1 Or ([Altas de Datos].Tipo) = 2  Or ([Altas de Datos].Tipo) = 4 Or ([Altas de Datos].Tipo) = 5)) " & _
          " ORDER BY [Altas de Datos].FECHA "




'" Having ((([Altas de Datos].IDprov) = " & Idproveedor & " ) And ((Sum(ComprobantesXOP.Pagado)) Is Null Or (Sum(ComprobantesXOP.Pagado)) < Sum([Altas de Datos].[total])) And (([Altas de Datos].Tipo) = 1 Or ([Altas de Datos].Tipo) = 2 Or ([Altas de Datos].Tipo) = 3)) " & _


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
            ElseIf rs!Tipo = 4 Then
                comprobante = "TT"
            ElseIf rs!Tipo = 5 Then
                comprobante = "LT"
            
            End If
            
                
            If IsNumeric(rs.Fields!SumaDePagado) Then
                saldo = rs.Fields!SumaDePagado
            Else
                saldo = 0
            End If
            
            If rs.Fields!total > saldo Then
                .Rows = .Rows + 1
            
                .TextMatrix(.Rows - 1, 1) = rs!Fecha
                .TextMatrix(.Rows - 1, 2) = comprobante & "  " & rs!Nrosuc & " - " & rs!Numero
                .TextMatrix(.Rows - 1, 3) = Format(rs!total, fmtIMPORTE2)
                .TextMatrix(.Rows - 1, 5) = rs.Fields!total
                .TextMatrix(.Rows - 1, 5) = Format(.TextMatrix(.Rows - 1, 5), fmtIMPORTE2)
            
            
                .TextMatrix(.Rows - 1, 6) = saldo
                .TextMatrix(.Rows - 1, 6) = Format(.TextMatrix(.Rows - 1, 6), fmtIMPORTE2)
            
                .TextMatrix(.Rows - 1, 7) = rs.Fields!total - saldo
                .TextMatrix(.Rows - 1, 7) = Format(.TextMatrix(.Rows - 1, 7), fmtIMPORTE2)
            
            
                acumulado = acumulado + IIf(rs!Tipo = 3, ((rs.Fields!total - saldo) * -1), (rs.Fields!total - saldo))
                .TextMatrix(.Rows - 1, 8) = Format(acumulado, fmtIMPORTE2)
            
            End If
            
            
            rs.MoveNext
        Loop
    End With
End If
rs.Close


Dim i As Integer

For i = 1 To Me.grdsaldosclientes.Rows - 1
    'If CDbl(Me.grdsaldosclientes.TextMatrix(i, 8)) = 0 Then
    '    Me.grdsaldosclientes.RemoveItem (i)
    '    Exit For
    'End If
Next i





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





Public Function PROVEEIMPAGOPARABUSQ(nrocliente As Long)
    Dim sql As String
    Dim rs As New ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    sql = " SELECT Proveedores.Id, Proveedores.Codigo, Proveedores.RazonSoc " & _
          " From Proveedores WHERE  Proveedores.Id = " & nrocliente

    rs.Open sql, conn, adLockOptimistic
    
    If (rs.BOF And rs.EOF) = False Then
        If Not IsNull(rs.Fields("RazonSoc").Value) Then
            Idproveedor = rs!Id
            Me.lblcodcliente.Caption = rs.Fields("Codigo").Value
            Me.lblnombrecliente.Caption = rs.Fields("RazonSoc").Value
        End If
    End If
    
    rs.Close
End Function






















Private Sub SaldosImpagosCOMPESADO()


Dim acumulado As Currency
Dim saldo As Currency
Dim saldoAcredor As Currency

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset
Dim sql As String
Dim comprobante As String

saldo = 0
acumulado = 0

'sql = " SELECT Ctacte.Codigo, Ctacte.CondVta, Sum(Ctacte.Total) AS SumaDeTotal, Ctacte.Anulado " & _
      " From Ctacte  Where (((Ctacte.Tipo) = 3 Or (Ctacte.Tipo) = 7)) " & _
      " GROUP BY Ctacte.Codigo, Ctacte.CondVta, Ctacte.Anulado " & _
      " HAVING (((Ctacte.Codigo)= " & Me.lblcodcliente.Caption & ") AND ((Ctacte.CondVta)='Cta. cte.') AND ((Ctacte.Anulado)=False))"

sql = " SELECT [Altas de Datos].Idprov, Sum([Altas de Datos].TOTAL) AS SumaDeTOTAL " & _
      " From [Altas de Datos] " & _
      " Where ((([Altas de Datos].Tipo) = 3 Or ([Altas de Datos].Tipo) = 7 ) And (([Altas de Datos].Anulado) = False)) " & _
      " GROUP BY [Altas de Datos].Idprov HAVING ((([Altas de Datos].Idprov)=  " & Idproveedor & "))"


rs.Open sql, conn, adLockOptimistic

If (rs.BOF And rs.EOF) = False Then
    
    saldoAcredor = rs.Fields("SumaDeTotal").Value
Else
    saldoAcredor = 0
End If

rs.Close

'sql = " SELECT Ctacte.Fecha, Ctacte.NroCompbte, Ctacte.Codigo, Ctacte.Nombre, Ctacte.CondVta, Ctacte.Total, Ctacte.Anulado,  Ctacte.tipo " & _
      " From Ctacte " & _
      " Where (((Ctacte.Codigo) = " & Me.lblcodcliente.Caption & " ) And ((Ctacte.CondVta) = 'Cta. cte.') And ((Ctacte.total) > 0) And ((Ctacte.Tipo) = 1 Or (Ctacte.Tipo) = 2) And ((Ctacte.Anulado) = False)) " & _
      " ORDER BY Ctacte.Fecha, Ctacte.NroCompbte "





    sql = " SELECT SaldosIni.Id, SaldosIni.CP, SaldosIni.Idcp, SaldosIni.cod, SaldosIni.tipo, SaldosIni.fechaalta, SaldosIni.fechamod, SaldosIni.saldo " & _
          " From SaldosIni WHERE (((SaldosIni.CP)='P') AND ((SaldosIni.Idcp) =  " & Idproveedor & " ))"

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
                    .TextMatrix(.Rows - 1, 3) = Format(rs.Fields!saldo, "Currency")
                    saldo = rs.Fields!saldo - saldoAcredor
            
                    .TextMatrix(.Rows - 1, 5) = rs.Fields!saldo
                    .TextMatrix(.Rows - 1, 5) = Format(.TextMatrix(.Rows - 1, 5), "currency")
                
                    .TextMatrix(.Rows - 1, 6) = Format(saldoAcredor, "Currency")
                    saldoAcredor = 0
                
                    .TextMatrix(.Rows - 1, 7) = Format(saldo, "Currency")
            
                    acumulado = acumulado + saldo
                    .TextMatrix(.Rows - 1, 8) = Format(acumulado, "Currency")
                End With
            End If
        Else
            saldoAcredor = saldoAcredor + rs.Fields!saldo
        End If
    End If
    rs.Close


sql = " SELECT [Altas de Datos].FECHA, [Altas de Datos].NUMERO, [Altas de Datos].Idprov, [Altas de Datos].TOTAL, [Altas de Datos].TIPO, [Altas de Datos].Anulado, [Altas de Datos].NROSUC, [Altas de Datos].CODIGO, [Altas de Datos].RAZONSOCIAL " & _
      " From [Altas de Datos] " & _
      " Where ((([Altas de Datos].IDprov) =  " & Idproveedor & " ) And (([Altas de Datos].Tipo) = 1 Or ([Altas de Datos].Tipo) = 2 Or ([Altas de Datos].Tipo) = 4) And (([Altas de Datos].Anulado) = False)) " & _
      " ORDER BY [Altas de Datos].FECHA, [Altas de Datos].NUMERO "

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
                .TextMatrix(.Rows - 1, 2) = comprobante & " " & rs!Numero
                .TextMatrix(.Rows - 1, 3) = Format(rs!total, "Currency")
                'saldo = rs!total - IIf(IsNull(rs!impreci), 0, rs!impreci)
                saldo = rs!total - saldoAcredor
            
                .TextMatrix(.Rows - 1, 5) = rs.Fields!total
                .TextMatrix(.Rows - 1, 5) = Format(.TextMatrix(.Rows - 1, 5), "currency")
            
                .TextMatrix(.Rows - 1, 6) = Format(saldoAcredor, "Currency")
                saldoAcredor = 0
            
                .TextMatrix(.Rows - 1, 7) = Format(saldo, "Currency")
            
                acumulado = acumulado + saldo
                .TextMatrix(.Rows - 1, 8) = Format(acumulado, "Currency")
            
                rs.MoveNext
            End If
        Loop
    End With
End If
rs.Close


End Sub





































Private Sub SaldosImpagos()


Dim acumulado As Currency
Dim saldo As Currency
Dim saldoAcredor As Currency

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset
Dim sql As String
Dim comprobante As String

Dim OPSN As Boolean


OPSN = False

saldo = 0
acumulado = 0
saldoAcredor = 0


    sql = " SELECT ComprobantesXOP.Idproveedor, ComprobantesXOP.TipoComp, Sum(ComprobantesXOP.Pagado) AS SumaDePagado " & _
          " From ComprobantesXOP " & _
          " GROUP BY ComprobantesXOP.Idproveedor, ComprobantesXOP.TipoComp " & _
          " HAVING (((ComprobantesXOP.Idproveedor)=  " & Idproveedor & " ) AND ((ComprobantesXOP.TipoComp)='S. Ant.')) "
    rs.Open sql, conn, adLockOptimistic
    If (rs.EOF And rs.BOF) = False Then
        OPSN = True
    End If
    rs.Close
    
    If OPSN = True Then
    
        sql = " SELECT ComprobantesXOP.Idproveedor, ComprobantesXOP.TipoComp, SaldosIni.fechaalta, SaldosIni.fechamod, SaldosIni.saldo, Sum(ComprobantesXOP.Pagado) AS SumaDePagado, SaldosIni.CP " & _
              " FROM SaldosIni LEFT JOIN ComprobantesXOP ON SaldosIni.Idcp = ComprobantesXOP.Idproveedor " & _
              " GROUP BY ComprobantesXOP.Idproveedor, ComprobantesXOP.TipoComp, SaldosIni.fechaalta, SaldosIni.fechamod, SaldosIni.saldo, SaldosIni.CP " & _
              " HAVING (((ComprobantesXOP.Idproveedor)= " & Idproveedor & " ) AND ((ComprobantesXOP.TipoComp)='S. Ant.') AND ((Sum(ComprobantesXOP.Pagado)) Is Null Or (Sum(ComprobantesXOP.Pagado))<[saldosini].[saldo]) AND ((SaldosIni.CP)='P')) "

    
        rs.Open sql, conn, adLockOptimistic
        If (rs.EOF And rs.BOF) = False Then
            With Me.grdsaldosclientes
                .Rows = .Rows + 1
                .TextMatrix(.Rows - 1, 1) = rs.Fields!Fechamod
                .TextMatrix(.Rows - 1, 2) = "Saldo Inicial"
                .TextMatrix(.Rows - 1, 3) = Format(rs.Fields!saldo, fmtIMPORTE2)
            
                .TextMatrix(.Rows - 1, 5) = rs.Fields!saldo
                .TextMatrix(.Rows - 1, 5) = Format(.TextMatrix(.Rows - 1, 5), fmtIMPORTE2)
            
                .TextMatrix(.Rows - 1, 6) = Format(rs.Fields!SumaDePagado, fmtIMPORTE2)
            
                .TextMatrix(.Rows - 1, 7) = rs.Fields!saldo - rs.Fields!SumaDePagado
                acumulado = acumulado + CDbl(.TextMatrix(.Rows - 1, 7))
                .TextMatrix(.Rows - 1, 7) = Format(.TextMatrix(.Rows - 1, 7), fmtIMPORTE2)
                .TextMatrix(.Rows - 1, 8) = Format(acumulado, fmtIMPORTE2)
            End With
        End If
        rs.Close
    End If
    
    If OPSN = False Then
        sql = " SELECT SaldosIni.Id, SaldosIni.CP, SaldosIni.Idcp, SaldosIni.cod, SaldosIni.tipo, SaldosIni.fechaalta, SaldosIni.fechamod, SaldosIni.saldo " & _
                " From SaldosIni WHERE (((SaldosIni.CP)='P') AND ((SaldosIni.Idcp)= " & Idproveedor & " ))   "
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
                acumulado = acumulado - CDbl(rs.Fields!saldo)
            End If
        End If
        rs.Close
    End If

    
    
    
    
    'sql = " SELECT ComprobantesXOP.Idcompbte, [Altas de Datos].FECHA, [Altas de Datos].Idprov, [Altas de Datos].TOTAL, Sum(ComprobantesXOP.Pagado) AS SumaDePagado, ComprobantesXOP.TipoComp, [Altas de Datos].TIPO, [Altas de Datos].NROSUC, [Altas de Datos].NUMERO, [Altas de Datos].ID " & _
          " FROM [Altas de Datos] LEFT JOIN ComprobantesXOP ON [Altas de Datos].ID = ComprobantesXOP.Idcompbte " & _
          " GROUP BY ComprobantesXOP.Idcompbte, [Altas de Datos].FECHA, [Altas de Datos].Idprov, [Altas de Datos].TOTAL, ComprobantesXOP.TipoComp, [Altas de Datos].TIPO, [Altas de Datos].NROSUC, [Altas de Datos].NUMERO, [Altas de Datos].ID " & _
          " Having ((([Altas de Datos].IDprov) = " & Idproveedor & " ) And ((Sum(ComprobantesXOP.Pagado)) Is Null Or (Sum(ComprobantesXOP.Pagado)) < Sum([Altas de Datos].[total])) And (([Altas de Datos].Tipo) = 1 Or ([Altas de Datos].Tipo) = 2  Or ([Altas de Datos].Tipo) = 4 Or ([Altas de Datos].Tipo) = 5)) " & _
          " ORDER BY [Altas de Datos].FECHA "









sql = " SELECT ComprobantesXOP.Idcompbte, [Altas de Datos].FECHA, [Altas de Datos].Idprov, [Altas de Datos].TOTAL, Sum(ComprobantesXOP.Pagado) AS SumaDePagado, ComprobantesXOP.TipoComp, [Altas de Datos].TIPO, [Altas de Datos].NROSUC, [Altas de Datos].NUMERO, [Altas de Datos].ID, [Altas de Datos].FLATO " & _
      " FROM [Altas de Datos] LEFT JOIN ComprobantesXOP ON [Altas de Datos].ID = ComprobantesXOP.Idcompbte " & _
      " GROUP BY ComprobantesXOP.Idcompbte, [Altas de Datos].FECHA, [Altas de Datos].Idprov, [Altas de Datos].TOTAL, ComprobantesXOP.TipoComp, [Altas de Datos].TIPO, [Altas de Datos].NROSUC, [Altas de Datos].NUMERO, [Altas de Datos].ID, [Altas de Datos].FLATO " & _
      " Having ((([Altas de Datos].IDprov) =  " & Idproveedor & " ) And ((Sum(ComprobantesXOP.pagado)) Is Null Or (Sum(ComprobantesXOP.pagado)) < Sum([Altas de Datos].[total])) And (([Altas de Datos].Tipo) = 1 Or ([Altas de Datos].Tipo) = 2 Or ([Altas de Datos].Tipo) = 4 Or ([Altas de Datos].Tipo) = 5) And (([Altas de Datos].FLATO) =  " & Me.lblflato.BorderStyle & " )) " & _
      " ORDER BY [Altas de Datos].FECHA "








'" Having ((([Altas de Datos].IDprov) = " & Idproveedor & " ) And ((Sum(ComprobantesXOP.Pagado)) Is Null Or (Sum(ComprobantesXOP.Pagado)) < Sum([Altas de Datos].[total])) And (([Altas de Datos].Tipo) = 1 Or ([Altas de Datos].Tipo) = 2 Or ([Altas de Datos].Tipo) = 3)) " & _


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
            ElseIf rs!Tipo = 4 Then
                comprobante = "TT"
            ElseIf rs!Tipo = 5 Then
                comprobante = "LT"
            
            End If
            
                
            If IsNumeric(rs.Fields!SumaDePagado) Then
                saldo = rs.Fields!SumaDePagado
            Else
                saldo = 0
            End If
            
            If rs.Fields!total > saldo Then
                .Rows = .Rows + 1
            
                .TextMatrix(.Rows - 1, 1) = rs!Fecha
                .TextMatrix(.Rows - 1, 2) = comprobante & "  " & rs!Nrosuc & " - " & rs!Numero
                .TextMatrix(.Rows - 1, 3) = Format(rs!total, fmtIMPORTE2)
                .TextMatrix(.Rows - 1, 5) = rs.Fields!total
                .TextMatrix(.Rows - 1, 5) = Format(.TextMatrix(.Rows - 1, 5), fmtIMPORTE2)
            
            
                .TextMatrix(.Rows - 1, 6) = saldo
                .TextMatrix(.Rows - 1, 6) = Format(.TextMatrix(.Rows - 1, 6), fmtIMPORTE2)
            
                .TextMatrix(.Rows - 1, 7) = rs.Fields!total - saldo
                .TextMatrix(.Rows - 1, 7) = Format(.TextMatrix(.Rows - 1, 7), fmtIMPORTE2)
            
            
                acumulado = acumulado + IIf(rs!Tipo = 3, ((rs.Fields!total - saldo) * -1), (rs.Fields!total - saldo))
                .TextMatrix(.Rows - 1, 8) = Format(acumulado, fmtIMPORTE2)
            
            End If
            
            
            rs.MoveNext
        Loop
    End With
End If
rs.Close


Dim i As Integer

For i = 1 To Me.grdsaldosclientes.Rows - 1
    'If CDbl(Me.grdsaldosclientes.TextMatrix(i, 8)) = 0 Then
    '    Me.grdsaldosclientes.RemoveItem (i)
    '    Exit For
    'End If
Next i





End Sub





