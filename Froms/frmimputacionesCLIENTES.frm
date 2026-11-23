VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmimputacionesCLIENTES 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Imputaciones(Creditos)"
   ClientHeight    =   7380
   ClientLeft      =   4530
   ClientTop       =   2280
   ClientWidth     =   9795
   Icon            =   "frmimputacionesCLIENTES.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7380
   ScaleWidth      =   9795
   Begin VB.CommandButton Command5 
      Caption         =   "O. Sociales"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   12600
      TabIndex        =   17
      Top             =   3720
      Width           =   1215
   End
   Begin VB.CommandButton cmdimputar 
      Caption         =   "Imputar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   6840
      TabIndex        =   13
      Top             =   6600
      Width           =   1335
   End
   Begin VB.CommandButton cmdsalir 
      Caption         =   "Salir"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   8160
      TabIndex        =   12
      Top             =   6600
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      Caption         =   "Monto a Imputar"
      Height          =   975
      Left            =   8040
      TabIndex        =   10
      Top             =   2040
      Width           =   1455
      Begin VB.TextBox txtmonto 
         Height          =   285
         Left            =   120
         TabIndex        =   11
         Top             =   360
         Width           =   1095
      End
   End
   Begin VB.Frame Frame2 
      Height          =   5655
      Left            =   0
      TabIndex        =   5
      Top             =   720
      Width           =   7935
      Begin MSComctlLib.ListView lvrecibos 
         Height          =   2295
         Left            =   120
         TabIndex        =   6
         Top             =   480
         Width           =   7575
         _ExtentX        =   13361
         _ExtentY        =   4048
         View            =   3
         LabelEdit       =   1
         LabelWrap       =   0   'False
         HideSelection   =   -1  'True
         Checkboxes      =   -1  'True
         FullRowSelect   =   -1  'True
         GridLines       =   -1  'True
         _Version        =   393217
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         Appearance      =   1
         NumItems        =   10
         BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            Object.Width           =   529
         EndProperty
         BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   1
            Text            =   "Fecha"
            Object.Width           =   2117
         EndProperty
         BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   2
            Text            =   "Número"
            Object.Width           =   3175
         EndProperty
         BeginProperty ColumnHeader(4) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            SubItemIndex    =   3
            Text            =   "Total"
            Object.Width           =   2117
         EndProperty
         BeginProperty ColumnHeader(5) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            SubItemIndex    =   4
            Text            =   "Imputado"
            Object.Width           =   2117
         EndProperty
         BeginProperty ColumnHeader(6) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            SubItemIndex    =   5
            Text            =   "Saldo"
            Object.Width           =   2117
         EndProperty
         BeginProperty ColumnHeader(7) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   6
            Text            =   "ID"
            Object.Width           =   0
         EndProperty
         BeginProperty ColumnHeader(8) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   7
            Text            =   "NroSuc"
            Object.Width           =   0
         EndProperty
         BeginProperty ColumnHeader(9) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   8
            Text            =   "NroComprobante"
            Object.Width           =   0
         EndProperty
         BeginProperty ColumnHeader(10) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   9
            Text            =   "tipo"
            Object.Width           =   0
         EndProperty
      End
      Begin MSComctlLib.ListView lvfacturas 
         Height          =   2295
         Left            =   120
         TabIndex        =   7
         Top             =   3120
         Width           =   7575
         _ExtentX        =   13361
         _ExtentY        =   4048
         View            =   3
         LabelEdit       =   1
         LabelWrap       =   0   'False
         HideSelection   =   -1  'True
         Checkboxes      =   -1  'True
         FullRowSelect   =   -1  'True
         GridLines       =   -1  'True
         _Version        =   393217
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         Appearance      =   1
         NumItems        =   8
         BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            Object.Width           =   529
         EndProperty
         BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   1
            Text            =   "Fecha"
            Object.Width           =   2117
         EndProperty
         BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   2
            Text            =   "Número"
            Object.Width           =   3175
         EndProperty
         BeginProperty ColumnHeader(4) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            SubItemIndex    =   3
            Text            =   "Total"
            Object.Width           =   2117
         EndProperty
         BeginProperty ColumnHeader(5) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            SubItemIndex    =   4
            Text            =   "Imputado"
            Object.Width           =   2117
         EndProperty
         BeginProperty ColumnHeader(6) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            SubItemIndex    =   5
            Text            =   "Saldo"
            Object.Width           =   2117
         EndProperty
         BeginProperty ColumnHeader(7) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   6
            Text            =   "ID"
            Object.Width           =   0
         EndProperty
         BeginProperty ColumnHeader(8) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   7
            Text            =   "comprobante"
            Object.Width           =   0
         EndProperty
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackColor       =   &H8000000A&
         Caption         =   "Creditos"
         Height          =   195
         Left            =   120
         TabIndex        =   9
         Top             =   240
         Width           =   570
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         Caption         =   "Facturas/Notas de Débitos"
         Height          =   195
         Left            =   120
         TabIndex        =   8
         Top             =   2880
         Width           =   1920
      End
   End
   Begin VB.CommandButton cmdcalculadora 
      Caption         =   "Calculadora"
      Height          =   975
      Left            =   8040
      Picture         =   "frmimputacionesCLIENTES.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   840
      Width           =   1455
   End
   Begin VB.Frame Frame3 
      Caption         =   "Nota:"
      Height          =   3135
      Left            =   8040
      TabIndex        =   2
      Top             =   3240
      Width           =   1455
      Begin VB.Label Label4 
         Caption         =   $"frmimputacionesCLIENTES.frx":102C
         Height          =   2175
         Left            =   120
         TabIndex        =   3
         Top             =   360
         Width           =   1215
      End
   End
   Begin VB.CommandButton Command2 
      Caption         =   "..."
      Height          =   315
      Left            =   5280
      TabIndex        =   1
      Top             =   360
      Width           =   375
   End
   Begin VB.CommandButton btnquitarnombre 
      Height          =   315
      Left            =   5640
      Picture         =   "frmimputacionesCLIENTES.frx":10C6
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   360
      Width           =   375
   End
   Begin VB.Label lblflato 
      Height          =   615
      Left            =   120
      TabIndex        =   16
      Top             =   6480
      Width           =   1455
   End
   Begin VB.Label lblcodigocliente 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   315
      Left            =   0
      TabIndex        =   15
      Top             =   360
      Width           =   855
   End
   Begin VB.Label lblnombrecliente 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   315
      Left            =   840
      TabIndex        =   14
      Top             =   360
      Width           =   4455
   End
End
Attribute VB_Name = "frmimputacionesCLIENTES"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim conn As New ADODB.Connection

Public idc As Long


Private Sub btnquitarnombre_Click()

idc = 0
lblcodigocliente.Caption = ""
lblnombrecliente.Caption = ""
lvrecibos.ListItems.Clear
Me.lvfacturas.ListItems.Clear







End Sub

Private Sub cmdimputar_Click()


Dim debitos As Boolean
Dim creditos As Boolean
Dim i As Integer

For i = 1 To lvrecibos.ListItems.Count
    If lvrecibos.ListItems(i).Checked = True Then
        creditos = True
    End If
Next i

For i = 1 To lvfacturas.ListItems.Count
    If lvfacturas.ListItems(i).Checked = True Then
        debitos = True
    End If
Next i

If creditos = True And debitos = True Then
    Call Imputar
Else
    MsgBox "Debe seleccionar una OP o NC y una FC o ND para completar la operatoria", vbInformation, "Aviso"
End If




End Sub

Private Sub cmdsalir_Click()

Unload Me


End Sub

Private Sub Command2_Click()


OPIMPRIMIR = ""
OPIMPRIMIR = "COMPENSA_CLIENTE"
frmBUSCLIENTES.Show vbModal
OPIMPRIMIR = ""

If Len(Trim$(lblnombrecliente.Caption)) > 0 Then
    Call LlenoRecibos
    Call LLenoFacturas
End If






End Sub

Private Sub Command5_Click()



'OPIMPRIMIR = "CCREDITO"
'frmBUS_ObrasSociales.Show vbModal
'OPIMPRIMIR = ""

'If Len(Trim$(lblnombrecliente.Caption)) > 0 Then
'    Call LlenoRecibos
'    Call LLenoFacturas
'End If



End Sub

Private Sub Form_Activate()

If Len(Trim$(lblnombrecliente.Caption)) > 0 Then
    Call LlenoRecibos
    Call LLenoFacturas
End If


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


    Call PieDeFormulario(Me)
End Sub















Private Sub LLenoFacturas()


Dim sql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset



Dim indice As Integer

Dim safavor As Double


Dim Resta As Double
Dim Saldo As Double
Dim comprobante As String
Dim OPSN As Boolean


Saldo = 0
Resta = 0
indice = 1
lvfacturas.ListItems.Clear



sql = " SELECT Factxreci.Idcli, Factxreci.Tipocomp, Sum(Factxreci.Pagado) AS SumaDePagado " & _
      " From FactXReci GROUP BY Factxreci.Idcli, Factxreci.Tipocomp " & _
      " HAVING  Factxreci.Idcli= " & idc & "   AND  Factxreci.Tipocomp ='S. Ant.'  "

rs.Open sql, conn, adLockOptimistic
If (rs.EOF And rs.BOF) = False Then
    OPSN = True
End If

rs.Close
    
    

If OPSN = True Then
    
    sql = " SELECT Factxreci.Idcli, Factxreci.Tipocomp, Sum(Factxreci.Pagado) AS SumaDePagado, SaldosIni.CP, SaldosIni.saldo, SaldosIni.fechaalta, SaldosIni.fechamod, SaldosIni.Id " & _
          " FROM Factxreci RIGHT JOIN SaldosIni ON Factxreci.Idcli = SaldosIni.Idcp " & _
          " GROUP BY Factxreci.Idcli, Factxreci.Tipocomp, SaldosIni.CP, SaldosIni.saldo, SaldosIni.fechaalta, SaldosIni.fechamod, SaldosIni.Id " & _
          " HAVING (((Factxreci.Idcli)= " & idc & "  ) AND ((Factxreci.Tipocomp)='S. Ant.') AND ((Sum(Factxreci.Pagado)) Is Null Or (Sum(Factxreci.Pagado))<[saldosini].[saldo]) AND ((SaldosIni.CP)='C'))"
    
    rs.Open sql, conn, adLockOptimistic
    If (rs.EOF And rs.BOF) = False Then
        lvfacturas.ListItems.Add , , ""
        lvfacturas.ListItems(indice).SubItems(1) = rs.Fields!Fechamod
        lvfacturas.ListItems(indice).SubItems(2) = "Saldo Inicial"
        lvfacturas.ListItems(indice).SubItems(3) = Format(rs.Fields!Saldo, fmtIMPORTE2)
        lvfacturas.ListItems(indice).SubItems(4) = Format(rs.Fields!SumaDePagado, fmtIMPORTE2)
        lvfacturas.ListItems(indice).SubItems(5) = rs.Fields!Saldo - rs.Fields!SumaDePagado
        lvfacturas.ListItems(indice).SubItems(6) = rs.Fields!Id
        indice = indice + 1
        lvfacturas.Refresh
    End If
    rs.Close
End If




If OPSN = False Then
    sql = " SELECT SaldosIni.Id, SaldosIni.CP, SaldosIni.Idcp, SaldosIni.cod, SaldosIni.tipo, SaldosIni.fechaalta, SaldosIni.fechamod, SaldosIni.saldo " & _
          " From SaldosIni WHERE (((SaldosIni.CP)='C') AND ((SaldosIni.Idcp)= " & idc & " ))   "
    
    
    
    rs.Open sql, conn, adLockOptimistic
    If (rs.EOF And rs.BOF) = False Then
        If rs.Fields!Tipo = "D" Then
            lvfacturas.ListItems.Add , , ""
            lvfacturas.ListItems(indice).SubItems(1) = rs.Fields!Fechamod
            lvfacturas.ListItems(indice).SubItems(2) = "Saldo Inicial"
            lvfacturas.ListItems(indice).SubItems(3) = Format(rs.Fields!Saldo, fmtIMPORTE2)
            lvfacturas.ListItems(indice).SubItems(4) = Format(0, fmtIMPORTE2)
            lvfacturas.ListItems(indice).SubItems(5) = Format(rs.Fields!Saldo, fmtIMPORTE2)
            lvfacturas.ListItems(indice).SubItems(6) = rs.Fields!Id
            indice = indice + 1
            lvfacturas.Refresh
        Else
            safavor = rs.Fields!Saldo
        End If
    End If
    rs.Close
End If
    


'
'sql = " SELECT Factxreci.Idcompbte, Ctacte.Fecha, Ctacte.IDcliente, Ctacte.Total, Sum(Factxreci.Pagado) AS SumaDePagado"
'      " ,Ctacte.Tipo, Ctacte.Nrosuc, Ctacte.NroCompbte, Ctacte.id, Ctacte.Anulado, Ctacte.Autorizado, Ctacte.flato " & _
'      " FROM Factxreci RIGHT JOIN Ctacte ON Factxreci.Idcompbte = Ctacte.id " & _
'      " GROUP BY Factxreci.Idcompbte, Ctacte.Fecha, Ctacte.IDcliente, Ctacte.Total,  Ctacte.Tipo, Ctacte.Nrosuc, Ctacte.NroCompbte, Ctacte.id, Ctacte.Anulado, Ctacte.Autorizado, Ctacte.flato " & _
'      " Having (((Ctacte.idcliente) = " & idc & "  ) And (Sum(FactXReci.pagado) Is Null Or Sum(FactXReci.pagado)) < [Ctacte].[total]) And ((Ctacte.Tipo) = 1 Or (Ctacte.Tipo) = 2) And ((Ctacte.Anulado) = 0  ) And ((Ctacte.Autorizado) = 1  ) And ((Ctacte.flato) = 0)) " & _
'      " ORDER BY Ctacte.Fecha, Ctacte.NroCompbte "



sql = " SELECT Ctacte.id, Ctacte.Fecha, Ctacte.IDcliente, Ctacte.Total, " & _
      " ISNULL(SUM(Factxreci.Pagado),0) AS  SumaDePagado , " & _
      " Ctacte.Total - ISNULL(SUM(Factxreci.Pagado),0) AS Saldo " & _
      " ,Ctacte.Tipo, Ctacte.Nrosuc, Ctacte.NroCompbte, Ctacte.Anulado, Ctacte.Autorizado, Ctacte.flato , Ctacte.CondVta "
sql = sql & "FROM Ctacte LEFT JOIN Factxreci ON Ctacte.id = Factxreci.Idcompbte "
sql = sql & "WHERE Ctacte.idcliente = 2 " & _
            "AND Ctacte.Tipo IN (1,2) " & _
            "AND Ctacte.Anulado = 0 " & _
            "AND Ctacte.flato = " & Me.lblflato.BorderStyle & _
            "AND Ctacte.Autorizado = 1 " & _
            "AND Ctacte.CondVta = 'Cta.Cte.' "
sql = sql & "GROUP BY Ctacte.id, Ctacte.Fecha, Ctacte.IDcliente, " & _
            "Ctacte.Total, Ctacte.Tipo, Ctacte.Nrosuc, Ctacte.NroCompbte " & _
            ",Ctacte.Anulado, Ctacte.Autorizado, Ctacte.flato , Ctacte.CondVta "
sql = sql & "HAVING ISNULL(SUM(Factxreci.Pagado),0) < Ctacte.Total "
sql = sql & "ORDER BY Ctacte.Fecha, Ctacte.Tipo, Ctacte.NroCompbte"

rs.Open sql, conn, adLockOptimistic

If (rs.BOF And rs.EOF) = False Then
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
        
        Saldo = 0
        
        If IsNumeric(rs.Fields!SumaDePagado) Then
            Saldo = rs.Fields!SumaDePagado
        Else
            Saldo = 0
        End If
        
        If safavor > 0 Then
            Saldo = Saldo + safavor
            safavor = 0
        End If
        
        If rs.Fields!total > Saldo Then
            lvfacturas.ListItems.Add , , ""
            lvfacturas.ListItems(indice).SubItems(1) = rs.Fields!fecha
            lvfacturas.ListItems(indice).SubItems(2) = comprobante & " " & rs.Fields!NroSuc & " - " & rs.Fields!nrocompbte
            lvfacturas.ListItems(indice).SubItems(3) = Format(rs.Fields!total, fmtIMPORTE2)
            lvfacturas.ListItems(indice).SubItems(4) = Format(Saldo, fmtIMPORTE2)
            lvfacturas.ListItems(indice).SubItems(5) = Format(rs.Fields!total - Saldo, fmtIMPORTE2)
            lvfacturas.ListItems(indice).SubItems(6) = rs.Fields!Id
            
            lvfacturas.ListItems(indice).SubItems(7) = rs.Fields!NroSuc & " - " & rs.Fields!nrocompbte
            
            
            
            
            indice = indice + 1
            lvfacturas.Refresh
            rs.MoveNext
        Else
            safavor = Saldo - rs.Fields!total
            rs.MoveNext
        End If
    Loop
End If
rs.Close


End Sub







Private Sub Form_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)

lblflato.Caption = ""



End Sub

Private Sub Form_Unload(Cancel As Integer)
    On Error Resume Next
    conn.Close


End Sub














Private Sub LlenoRecibos()

Dim indice As Integer

Dim sql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset
    
Dim Saldo As Double
Dim pagado As Double
Dim comprobante As String



Saldo = 0
lvrecibos.ListItems.Clear


If Me.lblflato.BorderStyle = 0 Then

sql = " SELECT Ctacte.Fecha, Ctacte.IDcliente, Ctacte.Total, Sum(Factxreci.Pagado) AS SumaDePagado, Ctacte.Tipo, Ctacte.Nrosuc, Ctacte.NroCompbte, Ctacte.id, Ctacte.Autorizado, Ctacte.flato " & _
      " FROM Factxreci RIGHT JOIN Ctacte ON Factxreci.IDrecibo = Ctacte.id " & _
      " GROUP BY Ctacte.Fecha, Ctacte.IDcliente, Ctacte.Total, Ctacte.Tipo, Ctacte.Nrosuc, Ctacte.NroCompbte, Ctacte.id, Ctacte.Autorizado, Ctacte.flato " & _
      " Having (((Ctacte.idcliente) = " & idc & ") And ((Ctacte.total) <> 0) And ((Sum(FactXReci.pagado)) Is Null Or (Sum(FactXReci.pagado)) < [Ctacte].[total]) And ((Ctacte.Tipo) = 3) And ((Ctacte.Autorizado) = 1  ) And ((Ctacte.flato) = 0)) Or (((Ctacte.idcliente) = " & idc & ") And ((Ctacte.total) <> 0) And ((Sum(FactXReci.pagado)) Is Null Or ((Sum(FactXReci.pagado)+ 0.01)) <  [Ctacte].[total]) And ((Ctacte.Tipo) = 7) And ((Ctacte.flato) = 0)) " & _
      " ORDER BY Ctacte.Fecha "

Else

sql = " SELECT Ctacte.Fecha, Ctacte.IDcliente, Ctacte.Total, Sum(Factxreci.Pagado) AS SumaDePagado, Ctacte.Tipo, Ctacte.Nrosuc, Ctacte.NroCompbte, Ctacte.id, Ctacte.flato " & _
      " FROM Factxreci RIGHT JOIN Ctacte ON Factxreci.IDrecibo = Ctacte.id " & _
      " GROUP BY Ctacte.Fecha, Ctacte.IDcliente, Ctacte.Total, Ctacte.Tipo, Ctacte.Nrosuc, Ctacte.NroCompbte, Ctacte.id, Ctacte.flato " & _
      " Having (((Ctacte.idcliente) = " & idc & ") And ((Ctacte.total) <> 0) And ((Sum(FactXReci.pagado)) Is Null Or ((Sum(FactXReci.pagado) + 0.01)) < [Ctacte].[total]) And ((Ctacte.Tipo) = 3 Or (Ctacte.Tipo) = 7) And ((Ctacte.flato) = 1)) " & _
      " ORDER BY Ctacte.Fecha "

End If


rs.Open sql, conn, adLockOptimistic

If (rs.BOF And rs.EOF) = False Then
    indice = 1
    Do While Not rs.EOF
        
        If IsNumeric(rs!SumaDePagado) Then
            pagado = rs!SumaDePagado
        Else
            pagado = 0
        End If
        
        lvrecibos.ListItems.Add , , ""
        lvrecibos.ListItems(indice).SubItems(1) = rs!fecha
        If rs!Tipo = 15 Then
            comprobante = "OP"
        ElseIf rs!Tipo = 3 Then
            comprobante = "NC"
        ElseIf rs!Tipo = 7 Then
            comprobante = "RC"
        End If
        
        'If rs!adelanto = True Then
        '    comprobante = "Adelanto"
        'End If
        
        
        lvrecibos.ListItems(indice).SubItems(2) = IIf(rs!Tipo = 15, comprobante & " " & rs!nrocompbte, comprobante & " " & rs!NroSuc & "-" & rs!nrocompbte)
        lvrecibos.ListItems(indice).SubItems(3) = Format(rs!total, fmtIMPORTE2)
        lvrecibos.ListItems(indice).SubItems(4) = Format(pagado, fmtIMPORTE2)
        
        Saldo = rs!total - pagado
        
        lvrecibos.ListItems(indice).SubItems(5) = Format(Saldo, fmtIMPORTE2)
        lvrecibos.ListItems(indice).SubItems(6) = rs!Id
        
        lvrecibos.ListItems(indice).SubItems(7) = rs!NroSuc
        lvrecibos.ListItems(indice).SubItems(8) = rs!nrocompbte
        
        lvrecibos.ListItems(indice).SubItems(9) = comprobante
        
        
        
        
        rs.MoveNext
        indice = indice + 1
    Loop
End If
rs.Close



End Sub

Private Sub cmdcalculadora_Click()
shell ("c:\windows\system32\calc.exe")
End Sub



Private Sub lblflato_Click()

    If lblflato.BorderStyle = 1 Then
        lblflato.BorderStyle = 0
        BackColor = &H8000000F
    Else
        lblflato.BorderStyle = 1
        BackColor = &H80&
    End If
    


lvfacturas.ListItems.Clear
lvrecibos.ListItems.Clear



End Sub

Private Sub lblflato_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)

lblflato.Caption = "*"


End Sub

Private Sub lvfacturas_ItemCheck(ByVal Item As MSComctlLib.ListItem)
 Dim it As ListItem
    If Item.Checked Then
        For Each it In lvfacturas.ListItems
            If it.Index <> Item.Index Then
                it.Checked = False
            End If
        Next
    End If
End Sub

Private Sub lvrecibos_ItemCheck(ByVal Item As MSComctlLib.ListItem)
Dim it As ListItem
    If Item.Checked Then
        For Each it In Me.lvrecibos.ListItems
            If it.Index <> Item.Index Then
                it.Checked = False
            End If
        Next
    End If
End Sub

Private Sub txtmonto_KeyPress(KeyAscii As Integer)

    If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then
    
    ElseIf KeyAscii = 13 Then
        KeyAscii = 0
        'Me.btnconfirmar.SetFocus
    Else
        KeyAscii = 0
    End If



End Sub








Private Sub Imputar()

Dim i As Integer
Dim sql As String

Dim cptess As String


Dim Resta As Currency
Dim claveid As Long

claveid = 0
Resta = 0








If IsNumeric(txtmonto.Text) Then
    
    For i = 1 To lvfacturas.ListItems.Count
        If lvfacturas.ListItems(i).Checked = True Then
            If CCur(txtmonto.Text) > CCur(lvfacturas.ListItems(i).SubItems(5)) Then
                MsgBox "El monto que desea imputar es mayor al saldo de la factura", vbInformation, "Aviso"
                Exit Sub
            End If
        End If
    Next i
    
    For i = 1 To lvrecibos.ListItems.Count
        If lvrecibos.ListItems(i).Checked = True Then
            If CCur(txtmonto.Text) > CCur(lvrecibos.ListItems(i).SubItems(5)) Then
                MsgBox "El monto que desea imputar es mayor al adelanto de la OP o Nota de crédito", vbInformation, "Aviso"
                Exit Sub
            End If
        End If
    Next i

    
    For i = 1 To lvfacturas.ListItems.Count
        If lvfacturas.ListItems(i).Checked = True Then
            
            sql = " INSERT INTO Factxreci ( Fecha, Idcompbte, Importe, Idcli  ) " & _
                  " SELECT Ctacte.Fecha, Ctacte.id, Ctacte.Total , Ctacte.IDcliente  " & _
                  " From Ctacte WHERE  Ctacte.id = " & CLng(lvfacturas.ListItems(i).SubItems(6))
            
            
            
            
            conn.Execute (sql)
            
            
            
            cptess = lvfacturas.ListItems(i).SubItems(7)
            
            
            
            
            
        
        End If
    Next i

    Dim rs As New ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    sql = " SELECT Factxreci.ID From FactXReci ORDER BY Factxreci.ID DESC "
    
    rs.Open sql, conn, adLockOptimistic
    If (rs.BOF And rs.EOF) = False Then
        rs.MoveFirst
        claveid = rs.Fields!Id
    End If
    rs.Close
    
    
    For i = 1 To lvrecibos.ListItems.Count
        If lvrecibos.ListItems(i).Checked = True Then
            sql = " UPDATE Factxreci SET " & _
                 " FactXReci.IDrecibo = " & CDbl(lvrecibos.ListItems(i).SubItems(6)) & _
                 " , Factxreci.Pagado = " & CDbl(Me.txtmonto.Text) & _
                 " , Factxreci.NroSuc = '" & lvrecibos.ListItems(i).SubItems(7) & "'" & _
                 " , Factxreci.NroCompbte = '" & lvrecibos.ListItems(i).SubItems(8) & "'" & _
                 " , Factxreci.NroFactura = '" & cptess & "' " & _
                 " , Factxreci.Tipocomp = '" & lvrecibos.ListItems(i).SubItems(9) & "'" & _
                 " Where FactXReci.Id = " & claveid
            conn.Execute (sql)
        End If
    Next i

    



    MsgBox "Imputación realizada exitosamente", vbInformation, "Aviso"
    Call LlenoRecibos
    Call LLenoFacturas
    txtmonto.Text = ""


Else
    MsgBox " Introduzca un monto ", vbInformation, "Aviso"
    txtmonto.SetFocus
End If



End Sub









Public Function CLIENTEPARABUSQ(nrocliente As Long)
    Dim sql As String
    Dim rs As New ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    'rs.Open sql, Conn, adLockOptimistic
    'rs.Close
    
    sql = " SELECT  *  From Clientes WHERE  Clientes.id = " & nrocliente
    
    'sql = " SELECT  *  From Proveedores WHERE  Proveedores.Id = " & nrocliente
    
    
    rs.Open sql, conn, adLockOptimistic
    
    If (rs.BOF And rs.EOF) = False Then
        If Not IsNull(rs.Fields("RazonSoc").Value) Then
            idc = rs!Id
            Me.lblcodigocliente.Caption = rs.Fields("CodCli").Value
            Me.lblnombrecliente.Caption = rs.Fields("RazonSoc").Value
        End If
    End If
    
    rs.Close
End Function









