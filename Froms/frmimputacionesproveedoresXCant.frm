VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmimputacionesproveedores 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Imputaciones (Proveedores)"
   ClientHeight    =   7500
   ClientLeft      =   4230
   ClientTop       =   2100
   ClientWidth     =   10905
   Icon            =   "frmimputacionesproveedoresXCant.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7500
   ScaleWidth      =   10905
   Begin VB.CommandButton btnquitarnombre 
      Height          =   315
      Left            =   4920
      Picture         =   "frmimputacionesproveedoresXCant.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   15
      Top             =   480
      Width           =   375
   End
   Begin VB.CommandButton Command2 
      Caption         =   "..."
      Height          =   315
      Left            =   4560
      TabIndex        =   14
      Top             =   480
      Width           =   375
   End
   Begin VB.Frame Frame3 
      Caption         =   "Nota:"
      Height          =   3135
      Left            =   8280
      TabIndex        =   12
      Top             =   3360
      Width           =   1455
      Begin VB.Label Label4 
         Caption         =   $"frmimputacionesproveedoresXCant.frx":09CC
         Height          =   2175
         Left            =   120
         TabIndex        =   13
         Top             =   360
         Width           =   1215
      End
   End
   Begin VB.CommandButton cmdcalculadora 
      Caption         =   "Calculadora"
      Height          =   975
      Left            =   8280
      Picture         =   "frmimputacionesproveedoresXCant.frx":0A66
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   960
      Width           =   1455
   End
   Begin VB.ComboBox cmbcliente 
      Height          =   315
      Left            =   3480
      TabIndex        =   8
      Top             =   9960
      Width           =   4335
   End
   Begin VB.Frame Frame2 
      Height          =   5655
      Left            =   240
      TabIndex        =   3
      Top             =   840
      Width           =   7935
      Begin MSComctlLib.ListView lvrecibos 
         Height          =   2295
         Left            =   120
         TabIndex        =   5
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
            Text            =   "TipoNro"
            Object.Width           =   0
         EndProperty
      End
      Begin MSComctlLib.ListView lvfacturas 
         Height          =   2295
         Left            =   120
         TabIndex        =   9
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
         TabIndex        =   6
         Top             =   2880
         Width           =   1920
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackColor       =   &H8000000A&
         Caption         =   "Orden de Pago/NC"
         Height          =   195
         Left            =   120
         TabIndex        =   4
         Top             =   240
         Width           =   1380
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Monto a Imputar"
      Height          =   975
      Left            =   8280
      TabIndex        =   1
      Top             =   2160
      Width           =   1455
      Begin VB.TextBox txtmonto 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   120
         TabIndex        =   2
         Text            =   "0.00"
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
      TabIndex        =   0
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
      TabIndex        =   21
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Label lblDestino 
      BorderStyle     =   1  'Fixed Single
      Height          =   255
      Left            =   12600
      TabIndex        =   20
      Top             =   2880
      Width           =   855
   End
   Begin VB.Label lblidproveedor 
      BorderStyle     =   1  'Fixed Single
      Caption         =   "0"
      Height          =   255
      Left            =   12120
      TabIndex        =   19
      Top             =   1320
      Width           =   855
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
      TabIndex        =   18
      Top             =   120
      Width           =   1815
   End
   Begin VB.Label lblnombrecliente 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   315
      Left            =   1080
      TabIndex        =   17
      Top             =   480
      Width           =   3495
   End
   Begin VB.Label lblcodigocliente 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   315
      Left            =   240
      TabIndex        =   16
      Top             =   480
      Width           =   855
   End
   Begin VB.Label lblflato 
      Height          =   495
      Left            =   240
      TabIndex        =   11
      Top             =   6720
      Width           =   1215
   End
   Begin VB.Label Label3 
      Caption         =   "Proveedor"
      Height          =   255
      Left            =   3480
      TabIndex        =   7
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

Dim lFirstActivate As Boolean





Private Sub btnquitarnombre_Click()


idc = 0
lblcodigocliente.Caption = ""
lblnombrecliente.Caption = ""
lvrecibos.ListItems.Clear
lvfacturas.ListItems.Clear
txtmonto.Text = 0


End Sub

Private Sub cmbcliente_Click()
   Call LlenoRecibos
   Call LLenoFacturas
End Sub
Private Sub LLenoFacturas()


Dim sql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset



Dim indice As Integer

Dim safavor As Double


Dim Resta As Double
Dim saldo As Double
Dim comprobante As String
Dim OPSN As Boolean


saldo = 0
Resta = 0
indice = 1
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
        lvfacturas.ListItems(indice).SubItems(1) = rs.Fields!Fechamod
        lvfacturas.ListItems(indice).SubItems(2) = "Saldo Inicial"
        lvfacturas.ListItems(indice).SubItems(3) = Format(rs.Fields!saldo, fmtIMPORTE2)
        lvfacturas.ListItems(indice).SubItems(4) = Format(rs.Fields!SumaDePagado, fmtIMPORTE2)
        lvfacturas.ListItems(indice).SubItems(5) = rs.Fields!saldo - rs.Fields!SumaDePagado
        lvfacturas.ListItems(indice).SubItems(6) = rs.Fields!Id
        indice = indice + 1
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
            lvfacturas.ListItems(indice).SubItems(1) = rs.Fields!Fechamod
            lvfacturas.ListItems(indice).SubItems(2) = "Saldo Inicial"
            lvfacturas.ListItems(indice).SubItems(3) = Format(rs.Fields!saldo, fmtIMPORTE2)
            lvfacturas.ListItems(indice).SubItems(4) = Format(0, fmtIMPORTE2)
            lvfacturas.ListItems(indice).SubItems(5) = Format(rs.Fields!saldo, fmtIMPORTE2)
            lvfacturas.ListItems(indice).SubItems(6) = rs.Fields!Id
            indice = indice + 1
            lvfacturas.Refresh
        Else
            safavor = rs.Fields!saldo
        End If
    End If
    rs.Close
End If
    

sql = " SELECT ComprobantesXOP.Idcompbte, altas_de_datos.FECHA, altas_de_datos.Idprov, altas_de_datos.FLATO, altas_de_datos.TOTAL, Sum(ComprobantesXOP.Pagado) AS SumaDePagado, ComprobantesXOP.TipoComp, altas_de_datos.TIPO, altas_de_datos.NROSUC, altas_de_datos.NUMERO, altas_de_datos.ID " & _
       " FROM altas_de_datos LEFT JOIN ComprobantesXOP ON altas_de_datos.ID = ComprobantesXOP.Idcompbte " & _
       " GROUP BY ComprobantesXOP.Idcompbte, altas_de_datos.FECHA, altas_de_datos.Idprov, altas_de_datos.FLATO, altas_de_datos.TOTAL, ComprobantesXOP.TipoComp, altas_de_datos.TIPO, altas_de_datos.NROSUC, altas_de_datos.NUMERO, altas_de_datos.ID " & _
       " Having (((altas_de_datos.IDprov) = " & idc & " ) And ((altas_de_datos.FLATO) = 0) And ((Sum(ComprobantesXOP.pagado)) Is Null Or (Sum(ComprobantesXOP.pagado)) < altas_de_datos.[total]) And ((altas_de_datos.Tipo) = 1 Or (altas_de_datos.Tipo) = 2)) " & _
       " ORDER BY altas_de_datos.FECHA, altas_de_datos.ID "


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
            comprobante = "NC"
        
        ElseIf rs!Tipo = 4 Then
            comprobante = "TK"
            
        ElseIf rs!Tipo = 5 Then
            comprobante = "LT"
        
        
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
            lvfacturas.ListItems(indice).SubItems(1) = rs.Fields!Fecha
            lvfacturas.ListItems(indice).SubItems(2) = comprobante & " " & rs.Fields!NROSUC & " - " & rs.Fields!NUMERO
            lvfacturas.ListItems(indice).SubItems(3) = Format(rs.Fields!total, fmtIMPORTE2)
            lvfacturas.ListItems(indice).SubItems(4) = Format(saldo, fmtIMPORTE2)
            lvfacturas.ListItems(indice).SubItems(5) = Format(rs.Fields!total - saldo, fmtIMPORTE2)
            lvfacturas.ListItems(indice).SubItems(6) = rs.Fields!Id
            indice = indice + 1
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

Dim indice As Integer

Dim sql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset
    
Dim saldo As Double
Dim pagado As Double
Dim comprobante As String

saldo = 0
lvrecibos.ListItems.Clear

sql = " SELECT a.FECHA, a.FLATO, a.Idprov, a.TOTAL, SUM(c.Pagado) AS SumaDePagado, a.TIPO, a.NROSUC, a.NUMERO, c.IDOP, a.adelanto, a.Anulado, a.Id " & _
      " FROM altas_de_datos a " & _
      " LEFT JOIN ComprobantesXOP c ON a.ID = c.IDOP " & _
      " Group By a.FECHA, a.FLATO, a.Idprov, a.TOTAL, a.TIPO, a.NROSUC, a.NUMERO, c.IDOP, a.adelanto, a.Anulado, a.Id " & _
      " Having a.FLATO = " & Me.lblflato.BorderStyle & " AND a.IDprov = " & idc & " AND a.total <> 0 AND a.Anulado = 0 " & _
      " AND ( SUM (c.pagado) Is Null OR SUM(c.pagado) < a.total ) " & _
      " AND ( a.Tipo IN (3,7) OR a.adelanto = 1 ) " & _
      " Order By a.FECHA, a.NUMERO "

rs.Open sql, conn, adLockOptimistic

If (rs.BOF And rs.EOF) = False Then
    indice = 1
    Do While Not rs.EOF
        
        If rs!IDprov = idc Then
            If IsNumeric(rs!SumaDePagado) Then
                pagado = rs!SumaDePagado
            Else
                pagado = 0
            End If
        
            lvrecibos.ListItems.Add , , ""
            lvrecibos.ListItems(indice).SubItems(1) = rs!Fecha
            If rs!Tipo = 15 Then
                comprobante = "OP"
            ElseIf rs!Tipo = 3 Then
                comprobante = "NC"
            End If
        
            If rs!adelanto = True Then
                comprobante = "Adelanto"
            End If
        
        
            lvrecibos.ListItems(indice).SubItems(2) = IIf(rs!Tipo = 15, comprobante & " " & rs!NUMERO, comprobante & " " & rs!NROSUC & "-" & rs!NUMERO)
            lvrecibos.ListItems(indice).SubItems(3) = Format(rs!total, fmtIMPORTE2)
            lvrecibos.ListItems(indice).SubItems(4) = Format(pagado, fmtIMPORTE2)
            saldo = rs!total - pagado
            lvrecibos.ListItems(indice).SubItems(5) = Format(saldo, fmtIMPORTE2)
            lvrecibos.ListItems(indice).SubItems(6) = rs!Id
            
            
            lvrecibos.ListItems(indice).SubItems(7) = rs!Tipo
            
            
            indice = indice + 1
            
        End If
        
        rs.MoveNext
        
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
                  " SELECT altas_de_datos.FECHA, altas_de_datos.ID, altas_de_datos.TOTAL, altas_de_datos.Idprov, [NROSUC] & ' - ' & [numero] AS Expr2, IIf([tipo]=1,'FC','ND') AS Expr1, '.' AS Expr3 " & _
                  " From altas_de_datos " & _
                  " WHERE (((altas_de_datos.ID)= " & CLng(lvfacturas.ListItems(i).SubItems(6)) & "))"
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
        claveid = rs.Fields!Id
    End If
    rs.Close
    
    
    For i = 1 To lvrecibos.ListItems.Count
        If lvrecibos.ListItems(i).Checked = True Then
            sql = " UPDATE ComprobantesXOP, altas_de_datos SET ComprobantesXOP.IDOP = altas_de_datos.[ID], ComprobantesXOP.Pagado =  " & CDbl(Me.txtmonto.Text) & "  , ComprobantesXOP.NroOP = altas_de_datos.[numero] " & _
                  " WHERE (((ComprobantesXOP.ID)=  " & claveid & "  ) AND ((altas_de_datos.ID)= " & lvrecibos.ListItems(i).SubItems(6) & " )) "
            conn.Execute (sql)
        End If
    Next i

    



    MsgBox "Imputación realizada exitosamente", vbInformation, "Aviso"
    
    Call cptesNCImputo
    
    Call LlenoRecibos
    Call LLenoFacturas
    txtmonto.Text = 0


Else
    MsgBox " Introduzca un monto ", vbInformation, "Aviso"
    txtmonto.SetFocus
End If



End Sub

Private Sub cmdsalir_Click()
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




Private Sub Form_Activate()

If lFirstActivate Then
    
    lFirstActivate = False
    txtmonto.Enabled = True
    
    If Me.lblDestino.Caption = "ODP" Then
        
        Call CLIENTEPARABUSQ(lblidproveedor.Caption)
        
        If Len(Trim$(lblnombrecliente.Caption)) > 0 Then
            Call LlenoRecibos
            Call LLenoFacturas
        End If

        
        
    End If
    
    
    
    

    
    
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


lFirstActivate = True
    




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
            idc = rs!Id
            Me.lblcodigocliente.Caption = rs.Fields("Codigo").Value
            Me.lblnombrecliente.Caption = rs.Fields("RazonSoc").Value
        End If
    End If
    
    rs.Close
End Function







Private Sub lblflato_Click()

If lblflato.BorderStyle = 0 Then
    lblflato.BorderStyle = 1
    Me.BackColor = &H80&
Else
    Me.BackColor = &H8000000F
    lblflato.BorderStyle = 0
End If


lvfacturas.ListItems.Clear
lvrecibos.ListItems.Clear
Me.txtmonto.Text = "0.00"



End Sub

Private Sub lblflato_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)
    Me.lblflato.Caption = "*"
End Sub

Private Sub lvrecibos_ItemCheck(ByVal Item As MSComctlLib.ListItem)

Call cptesNC


End Sub

Private Sub txtmonto_GotFocus()


txtmonto.SelStart = 0
txtmonto.SelLength = Len(txtmonto.Text)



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

Private Sub cptesNC()

Dim i As Integer




    For i = 1 To lvrecibos.ListItems.Count
        If lvrecibos.ListItems(i).Checked = True And lvrecibos.ListItems(i).SubItems(7) = 3 Then
            txtmonto.Text = Format(lvrecibos.ListItems(i).SubItems(5), fmtIMPORTE2)
            txtmonto.Enabled = False
            Exit Sub
        Else
            txtmonto.Text = Format(0, fmtIMPORTE2)
            txtmonto.Enabled = True
        End If
    Next i





End Sub

















Private Sub cptesNCImputo()


Dim sql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset
Dim i As Integer

Dim IDNC As Long
Dim NetoNC  As Double

Dim idfac As Long
Dim NetoFAC As Double


IDNC = 0
idfac = 0
NetoNC = 0
NetoFAC = 0



For i = 1 To lvrecibos.ListItems.Count
    If lvrecibos.ListItems(i).Checked = True And lvrecibos.ListItems(i).SubItems(7) = 3 Then
        
        sql = " SELECT altas_de_datos.ID, altas_de_datos.NETO, altas_de_datos.NETO2, altas_de_datos.NETO3, altas_de_datos.NETO4 " & _
              " From altas_de_datos " & _
              " WHERE (((altas_de_datos.ID)=  " & CLng(lvrecibos.ListItems(i).SubItems(6)) & "))"
        rs.Open sql, conn, adLockOptimistic
        If (rs.BOF And rs.EOF) = False Then
            IDNC = rs.Fields!Id
            NetoNC = rs.Fields!neto + rs.Fields!neto2 + rs.Fields!neto3 + rs.Fields!NETO4
        End If
        rs.Close
    
    End If
Next i


For i = 1 To lvfacturas.ListItems.Count
    If lvfacturas.ListItems(i).Checked = True Then
        
        sql = " SELECT altas_de_datos.ID, altas_de_datos.NETO, altas_de_datos.NETO2, altas_de_datos.NETO3, altas_de_datos.NETO4 " & _
              " From altas_de_datos " & _
              " WHERE (((altas_de_datos.ID)=  " & CLng(lvfacturas.ListItems(i).SubItems(6)) & "))"
        
        rs.Open sql, conn, adLockOptimistic
        If (rs.BOF And rs.EOF) = False Then
            idfac = rs.Fields!Id
            NetoFAC = rs.Fields!neto + rs.Fields!neto2 + rs.Fields!neto3 + rs.Fields!NETO4
        End If
        rs.Close
    End If
Next i


If NetoNC > 0 And NetoFAC > 0 Then

    sql = " SELECT ImputacionNCPagos.Id, ImputacionNCPagos.IdOP, ImputacionNCPagos.IdNC, ImputacionNCPagos.NetoOP, ImputacionNCPagos.NetoNC " & _
          " FROM ImputacionNCPagos "
    
    rs.Open sql, conn, adOpenDynamic, adLockOptimistic
    
    With rs
        .AddNew
        
        .Fields!idop = idfac
        .Fields!NetoOP = NetoFAC
        .Fields!IDNC = IDNC
        .Fields!NetoNC = NetoNC
        
        .Update
        
    End With
    
    rs.Close


End If





End Sub



















Private Sub Form_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)
lblflato.Caption = ""
End Sub








