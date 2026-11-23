VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form FormSALDOSIMPAGOSPROVEEDORES 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Consulta de Saldos Impagos por Proveedor"
   ClientHeight    =   6060
   ClientLeft      =   2190
   ClientTop       =   3150
   ClientWidth     =   10155
   Icon            =   "FormSALDOSIMPAGOSPROVEEDORES.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6060
   ScaleWidth      =   10155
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
         Picture         =   "FormSALDOSIMPAGOSPROVEEDORES.frx":0442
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
         Picture         =   "FormSALDOSIMPAGOSPROVEEDORES.frx":09CC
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
         Picture         =   "FormSALDOSIMPAGOSPROVEEDORES.frx":0FC9
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   360
         Width           =   1035
      End
      Begin VB.CommandButton btnCancelar 
         Caption         =   "Cerrar"
         Height          =   795
         Left            =   2400
         Picture         =   "FormSALDOSIMPAGOSPROVEEDORES.frx":2CC3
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
      BackColorBkg    =   16777215
   End
   Begin VB.Label lblflato 
      Height          =   255
      Left            =   8400
      TabIndex        =   11
      Top             =   120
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

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)
  lblflato.Caption = ""
End Sub

Private Sub Form_Unload(Cancel As Integer)




    On Error Resume Next
    conn.Close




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


    sql = " SELECT ComprobantesXOP.Idcompbte " & _
          ",altas_de_datos.FECHA, altas_de_datos.Idprov, altas_de_datos.TOTAL, Sum(ComprobantesXOP.Pagado) AS SumaDePagado " & _
          ",ComprobantesXOP.TipoComp, altas_de_datos.TIPO, altas_de_datos.NROSUC, altas_de_datos.NUMERO, altas_de_datos.ID, altas_de_datos.flato " & _
          " FROM altas_de_datos " & _
          " LEFT JOIN ComprobantesXOP ON altas_de_datos.ID = ComprobantesXOP.Idcompbte " & _
          " GROUP BY ComprobantesXOP.Idcompbte, altas_de_datos.FECHA, altas_de_datos.Idprov, altas_de_datos.TOTAL, ComprobantesXOP.TipoComp, altas_de_datos.TIPO, altas_de_datos.NROSUC, altas_de_datos.NUMERO, altas_de_datos.ID , altas_de_datos.flato " & _
          " Having (((altas_de_datos.IDprov) = " & Idproveedor & " ) And ((Sum(ComprobantesXOP.Pagado)) Is Null Or (Sum(ComprobantesXOP.Pagado)) < Sum(altas_de_datos.[total])) AND ((altas_de_datos.Tipo) = 1 Or (altas_de_datos.Tipo) = 2 Or (altas_de_datos.Tipo) = 3) ) AND altas_de_datos.flato = " & Me.lblflato.BorderStyle & _
          " ORDER BY altas_de_datos.FECHA "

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
            .TextMatrix(.Rows - 1, 2) = comprobante & "  " & rs!NROSUC & " - " & rs!NUMERO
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


Dim i As Integer

For i = 1 To Me.grdsaldosclientes.Rows - 1
    If CDbl(Me.grdsaldosclientes.TextMatrix(i, 8)) = 0 Then
        Me.grdsaldosclientes.RemoveItem (i)
        Exit For
    End If
Next i





End Sub

Private Sub lblflato_Click()
  lblflato.BorderStyle = IIf(lblflato.BorderStyle = 0, 1, 0)
End Sub

Private Sub lblflato_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)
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











