VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmimputacionesproveedores 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Imputaciones (Proveedores)"
   ClientHeight    =   7350
   ClientLeft      =   1665
   ClientTop       =   1980
   ClientWidth     =   9810
   Icon            =   "frmimputacionesproveedores.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7350
   ScaleWidth      =   9810
   Begin VB.CommandButton btnquitarnombre 
      Height          =   315
      Left            =   4920
      Picture         =   "frmimputacionesproveedores.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   16
      Top             =   480
      Width           =   375
   End
   Begin VB.CommandButton Command2 
      Caption         =   "..."
      Height          =   315
      Left            =   4560
      TabIndex        =   15
      Top             =   480
      Width           =   375
   End
   Begin VB.Frame Frame3 
      Caption         =   "Nota:"
      Height          =   3135
      Left            =   8280
      TabIndex        =   13
      Top             =   3360
      Width           =   1455
      Begin VB.Label Label4 
         Caption         =   $"frmimputacionesproveedores.frx":09CC
         Height          =   2175
         Left            =   120
         TabIndex        =   14
         Top             =   360
         Width           =   1215
      End
   End
   Begin VB.CommandButton cmdcalculadora 
      Caption         =   "Calculadora"
      Height          =   975
      Left            =   8280
      Picture         =   "frmimputacionesproveedores.frx":0A66
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   960
      Width           =   1455
   End
   Begin VB.ComboBox cmbcliente 
      Height          =   315
      Left            =   3480
      TabIndex        =   9
      Top             =   9960
      Width           =   4335
   End
   Begin VB.Frame Frame2 
      Height          =   5655
      Left            =   240
      TabIndex        =   4
      Top             =   840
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
         NumItems        =   7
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
      End
      Begin MSComctlLib.ListView lvfacturas 
         Height          =   2295
         Left            =   120
         TabIndex        =   10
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
         NumItems        =   7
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
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         Caption         =   "Facturas/Notas de Débitos"
         Height          =   195
         Left            =   120
         TabIndex        =   7
         Top             =   2880
         Width           =   1920
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackColor       =   &H8000000A&
         Caption         =   "Orden de Pago/NC"
         Height          =   195
         Left            =   120
         TabIndex        =   5
         Top             =   240
         Width           =   1380
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Monto a Imputar"
      Height          =   975
      Left            =   8280
      TabIndex        =   2
      Top             =   2160
      Width           =   1455
      Begin VB.TextBox txtmonto 
         Height          =   285
         Left            =   120
         TabIndex        =   3
         Top             =   360
         Width           =   1095
      End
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
      Left            =   8400
      TabIndex        =   1
      Top             =   6720
      Width           =   1335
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
      Left            =   7080
      TabIndex        =   0
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Label Label11 
      BackStyle       =   0  'Transparent
      Caption         =   "Proveedor:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   240
      TabIndex        =   19
      Top             =   120
      Width           =   1815
   End
   Begin VB.Label lblnombrecliente 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   315
      Left            =   1080
      TabIndex        =   18
      Top             =   480
      Width           =   3495
   End
   Begin VB.Label lblcodigocliente 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   315
      Left            =   240
      TabIndex        =   17
      Top             =   480
      Width           =   855
   End
   Begin VB.Label lblflato 
      Height          =   375
      Left            =   11520
      TabIndex        =   12
      Top             =   4680
      Width           =   615
   End
   Begin VB.Label Label3 
      Caption         =   "Proveedor"
      Height          =   255
      Left            =   3480
      TabIndex        =   8
      Top             =   9720
      Width           =   855
   End
End
Attribute VB_Name = "frmimputacionesproveedores"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim conn As New ADODB.Connection

Public idc As Long




Private Sub cmbcliente_Click()
   Call LlenoRecibos
   Call LLenoFacturas
End Sub
Private Sub LLenoFacturas()


Dim sql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset



Dim Indice As Integer

Dim safavor As Double


Dim Resta As Double
Dim saldo As Double
Dim comprobante As String
Dim OPSN As Boolean


saldo = 0
Resta = 0
Indice = 1
lvfacturas.ListItems.Clear

sql = " SELECT ComprobantesXOP.Idproveedor, ComprobantesXOP.TipoComp, Sum(ComprobantesXOP.Pagado) AS SumaDePagado " & _
      " From ComprobantesXOP " & _
      " GROUP BY ComprobantesXOP.Idproveedor, ComprobantesXOP.TipoComp " & _
      " HAVING (((ComprobantesXOP.Idproveedor)=  " & idc & " ) AND ((ComprobantesXOP.TipoComp)='S. Ant.')) "
rs.Open sql, conn, adLockOptimistic
If (rs.EOF And rs.BOF) = False Then
    OPSN = True
End If
rs.Close
    
    
If OPSN = True Then
    sql = " SELECT ComprobantesXOP.Idproveedor, ComprobantesXOP.TipoComp, SaldosIni.fechaalta, SaldosIni.fechamod, SaldosIni.saldo, Sum(ComprobantesXOP.Pagado) AS SumaDePagado, SaldosIni.CP, SaldosIni.Id " & _
          " FROM SaldosIni LEFT JOIN ComprobantesXOP ON SaldosIni.Idcp = ComprobantesXOP.Idproveedor " & _
          " GROUP BY ComprobantesXOP.Idproveedor, ComprobantesXOP.TipoComp, SaldosIni.fechaalta, SaldosIni.fechamod, SaldosIni.saldo, SaldosIni.CP, SaldosIni.Id " & _
          " HAVING (((ComprobantesXOP.Idproveedor)= " & idc & "  ) AND ((ComprobantesXOP.TipoComp)='S. Ant.') AND ((Sum(ComprobantesXOP.Pagado)) Is Null Or (Sum(ComprobantesXOP.Pagado))<[saldosini].[saldo]) AND ((SaldosIni.CP)='P')) "
    
    rs.Open sql, conn, adLockOptimistic
    If (rs.EOF And rs.BOF) = False Then
        lvfacturas.ListItems.Add , , ""
        lvfacturas.ListItems(Indice).SubItems(1) = rs.Fields!Fechamod
        lvfacturas.ListItems(Indice).SubItems(2) = "Saldo Inicial"
        lvfacturas.ListItems(Indice).SubItems(3) = Format(rs.Fields!saldo, fmtIMPORTE2)
        lvfacturas.ListItems(Indice).SubItems(4) = Format(rs.Fields!SumaDePagado, fmtIMPORTE2)
        lvfacturas.ListItems(Indice).SubItems(5) = rs.Fields!saldo - rs.Fields!SumaDePagado
        lvfacturas.ListItems(Indice).SubItems(6) = rs.Fields!id
        Indice = Indice + 1
        lvfacturas.Refresh
    End If
    rs.Close
End If

If OPSN = False Then
    sql = " SELECT SaldosIni.Id, SaldosIni.CP, SaldosIni.Idcp, SaldosIni.cod, SaldosIni.tipo, SaldosIni.fechaalta, SaldosIni.fechamod, SaldosIni.saldo " & _
          " From SaldosIni WHERE (((SaldosIni.CP)='P') AND ((SaldosIni.Idcp)= " & idc & " ))   "
    rs.Open sql, conn, adLockOptimistic
    If (rs.EOF And rs.BOF) = False Then
        If rs.Fields!Tipo = "D" Then
            lvfacturas.ListItems.Add , , ""
            lvfacturas.ListItems(Indice).SubItems(1) = rs.Fields!Fechamod
            lvfacturas.ListItems(Indice).SubItems(2) = "Saldo Inicial"
            lvfacturas.ListItems(Indice).SubItems(3) = Format(rs.Fields!saldo, fmtIMPORTE2)
            lvfacturas.ListItems(Indice).SubItems(4) = Format(0, fmtIMPORTE2)
            lvfacturas.ListItems(Indice).SubItems(5) = Format(rs.Fields!saldo, fmtIMPORTE2)
            lvfacturas.ListItems(Indice).SubItems(6) = rs.Fields!id
            Indice = Indice + 1
            lvfacturas.Refresh
        Else
            safavor = rs.Fields!saldo
        End If
    End If
    rs.Close
End If
    


sql = " SELECT ComprobantesXOP.Idcompbte, [Altas de Datos].FECHA, [Altas de Datos].Idprov, [Altas de Datos].TOTAL, Sum(ComprobantesXOP.Pagado) AS SumaDePagado, ComprobantesXOP.TipoComp, [Altas de Datos].TIPO, [Altas de Datos].NROSUC, [Altas de Datos].NUMERO, [Altas de Datos].ID " & _
      " FROM [Altas de Datos] LEFT JOIN ComprobantesXOP ON [Altas de Datos].ID = ComprobantesXOP.Idcompbte " & _
      " GROUP BY ComprobantesXOP.Idcompbte, [Altas de Datos].FECHA, [Altas de Datos].Idprov, [Altas de Datos].TOTAL, ComprobantesXOP.TipoComp, [Altas de Datos].TIPO, [Altas de Datos].NROSUC, [Altas de Datos].NUMERO, [Altas de Datos].ID " & _
      " Having ((([Altas de Datos].IDprov) = " & idc & " ) And ((Sum(ComprobantesXOP.Pagado)) Is Null Or (Sum(ComprobantesXOP.Pagado)) < Sum([Altas de Datos].[total])) And (([Altas de Datos].Tipo) = 1 Or ([Altas de Datos].Tipo) = 2)) " & _
      " ORDER BY [Altas de Datos].FECHA  , [Altas de Datos].ID "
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
        
        saldo = 0
        
        If IsNumeric(rs.Fields!SumaDePagado) Then
            saldo = rs.Fields!SumaDePagado
        Else
            saldo = 0
        End If
        
        If safavor > 0 Then
            saldo = saldo + safavor
            safavor = 0
        End If
        
        If rs.Fields!total > saldo Then
            lvfacturas.ListItems.Add , , ""
            lvfacturas.ListItems(Indice).SubItems(1) = rs.Fields!Fecha
            lvfacturas.ListItems(Indice).SubItems(2) = comprobante & " " & rs.Fields!NroSuc & " - " & rs.Fields!numero
            lvfacturas.ListItems(Indice).SubItems(3) = Format(rs.Fields!total, fmtIMPORTE2)
            lvfacturas.ListItems(Indice).SubItems(4) = Format(saldo, fmtIMPORTE2)
            lvfacturas.ListItems(Indice).SubItems(5) = Format(rs.Fields!total - saldo, fmtIMPORTE2)
            lvfacturas.ListItems(Indice).SubItems(6) = rs.Fields!id
            Indice = Indice + 1
            lvfacturas.Refresh
            rs.MoveNext
        Else
            safavor = saldo - rs.Fields!total
            rs.MoveNext
        End If
    Loop
End If
rs.Close


End Sub
Private Sub LlenoRecibos()

Dim Indice As Integer

Dim sql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset
    
Dim saldo As Double
Dim pagado As Double
Dim comprobante As String



saldo = 0
lvrecibos.ListItems.Clear


sql = " SELECT ComprobantesXOP.Idcompbte, [Altas de Datos].FECHA, [Altas de Datos].Idprov, [Altas de Datos].TOTAL, Sum(ComprobantesXOP.Pagado) AS SumaDePagado, ComprobantesXOP.TipoComp, [Altas de Datos].TIPO, [Altas de Datos].NROSUC, [Altas de Datos].NUMERO, [Altas de Datos].ID, ComprobantesXOP.IDOP " & _
      " FROM [Altas de Datos] LEFT JOIN ComprobantesXOP ON [Altas de Datos].ID = ComprobantesXOP.IDOP " & _
      " GROUP BY ComprobantesXOP.Idcompbte, [Altas de Datos].FECHA, [Altas de Datos].Idprov, [Altas de Datos].TOTAL, ComprobantesXOP.TipoComp, [Altas de Datos].TIPO, [Altas de Datos].NROSUC, [Altas de Datos].NUMERO, [Altas de Datos].ID, ComprobantesXOP.IDOP " & _
      " Having ((([Altas de Datos].IDprov) = " & idc & " ) And ((Sum(ComprobantesXOP.Pagado)) Is Null Or (Sum(ComprobantesXOP.Pagado)) <   ([Altas de Datos].[total] )) And (([Altas de Datos].Tipo) = 3)) " & _
      " ORDER BY [Altas de Datos].FECHA "

rs.Open sql, conn, adLockOptimistic

If (rs.BOF And rs.EOF) = False Then
    Indice = 1
    Do While Not rs.EOF
        
        If IsNumeric(rs!SumaDePagado) Then
            pagado = rs!SumaDePagado
        Else
            pagado = 0
        End If
        
        lvrecibos.ListItems.Add , , ""
        lvrecibos.ListItems(Indice).SubItems(1) = rs!Fecha
        If rs!Tipo = 15 Then
            comprobante = "OP"
        ElseIf rs!Tipo = 3 Then
            comprobante = "NC"
        End If
        lvrecibos.ListItems(Indice).SubItems(2) = IIf(rs!Tipo = 15, comprobante & " " & rs!numero, comprobante & " " & rs!NroSuc & "-" & rs!numero)
        lvrecibos.ListItems(Indice).SubItems(3) = Format(rs!total, fmtIMPORTE2)
        lvrecibos.ListItems(Indice).SubItems(4) = Format(pagado, fmtIMPORTE2)
        saldo = rs!total - pagado
        lvrecibos.ListItems(Indice).SubItems(5) = Format(saldo, fmtIMPORTE2)
        lvrecibos.ListItems(Indice).SubItems(6) = rs!id
        rs.MoveNext
        Indice = Indice + 1
    Loop
End If
rs.Close



End Sub

Private Sub cmdcalculadora_Click()
Shell ("c:\windows\system32\calc.exe")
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

Private Sub Imputar()

Dim i As Integer
Dim sql As String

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
            sql = " INSERT INTO ComprobantesXOP ( Fecha, Idcompbte, Importe, Idproveedor, NroCompbte, TipoComp, Proveedor ) " & _
                  " SELECT [Altas de Datos].FECHA, [Altas de Datos].ID, [Altas de Datos].TOTAL, [Altas de Datos].Idprov, [NROSUC] & ' - ' & [numero] AS Expr2, IIf([tipo]=1,'FC','ND') AS Expr1, '.' AS Expr3 " & _
                  " From [Altas de Datos] " & _
                  " WHERE ((([Altas de Datos].ID)= " & CLng(lvfacturas.ListItems(i).SubItems(6)) & "))"
            conn.Execute (sql)
            'claveid = CLng(lvfacturas.ListItems(i).SubItems(6))
        End If
    Next i

    Dim rs As New ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    sql = " SELECT ComprobantesXOP.ID From ComprobantesXOP ORDER BY ComprobantesXOP.ID DESC "
    rs.Open sql, conn, adLockOptimistic
    If (rs.BOF And rs.EOF) = False Then
        rs.MoveFirst
        claveid = rs.Fields!id
    End If
    rs.Close
    
    
    For i = 1 To lvrecibos.ListItems.Count
        If lvrecibos.ListItems(i).Checked = True Then
            sql = " UPDATE ComprobantesXOP, [Altas de Datos] SET ComprobantesXOP.IDOP = [Altas de Datos].[ID], ComprobantesXOP.Pagado =  " & CDbl(Me.txtmonto.Text) & "  , ComprobantesXOP.NroOP = [Altas de Datos].[numero] " & _
                  " WHERE (((ComprobantesXOP.ID)=  " & claveid & "  ) AND (([Altas de Datos].ID)= " & lvrecibos.ListItems(i).SubItems(6) & " )) "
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

Private Sub cmdSalir_Click()
Unload Me
End Sub

Private Sub Command2_Click()

OPIMPRIMIR = ""
OPIMPRIMIR = "COMPENSAPROVEEDOR"
frmBUSPROVEEDORES.Show vbModal
OPIMPRIMIR = ""

If Len(Trim$(lblnombrecliente.Caption)) > 0 Then
    Call LlenoRecibos
    Call LLenoFacturas
End If



End Sub

Private Sub Form_Load()


If Principal.lblFlato.BorderStyle = 0 Then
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

Private Sub Form_Unload(Cancel As Integer)

    On Error Resume Next
    conn.Close

End Sub




Public Function CLIENTEPARABUSQ(nrocliente As Long)
    Dim sql As String
    Dim rs As New ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    'rs.Open sql, Conn, adLockOptimistic
    'rs.Close
    'sql = " SELECT  *  From Clientes WHERE  Clientes.id = " & nrocliente
    sql = " SELECT  *  From Proveedores WHERE  Proveedores.Id = " & nrocliente
    rs.Open sql, conn, adLockOptimistic
    
    If (rs.BOF And rs.EOF) = False Then
        If Not IsNull(rs.Fields("RazonSoc").Value) Then
            idc = rs!id
            Me.lblcodigocliente.Caption = rs.Fields("Codigo").Value
            Me.lblnombrecliente.Caption = rs.Fields("RazonSoc").Value
        End If
    End If
    
    rs.Close
End Function







Private Sub txtmonto_KeyPress(KeyAscii As Integer)

    If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then
    
    ElseIf KeyAscii = 13 Then
        KeyAscii = 0
        'Me.btnconfirmar.SetFocus
    Else
        KeyAscii = 0
    End If


End Sub
