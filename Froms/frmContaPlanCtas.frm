VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmContaPlanCtas 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Plan de Cuentas"
   ClientHeight    =   6960
   ClientLeft      =   2865
   ClientTop       =   2520
   ClientWidth     =   5985
   ForeColor       =   &H80000008&
   Icon            =   "frmContaPlanCtas.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   6960
   ScaleWidth      =   5985
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      Height          =   735
      Left            =   4320
      TabIndex        =   17
      Top             =   5520
      Visible         =   0   'False
      Width           =   495
   End
   Begin MSComctlLib.TreeView tvPlanCtas 
      Height          =   4575
      Left            =   120
      TabIndex        =   16
      Top             =   120
      Width           =   5775
      _ExtentX        =   10186
      _ExtentY        =   8070
      _Version        =   393217
      Style           =   7
      BorderStyle     =   1
      Appearance      =   0
   End
   Begin VB.CommandButton btnCancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   5040
      TabIndex        =   12
      Top             =   6480
      Width           =   855
   End
   Begin VB.CommandButton btnSave 
      Caption         =   "&Guardar"
      Height          =   375
      Left            =   5040
      TabIndex        =   13
      Top             =   6120
      Width           =   855
   End
   Begin VB.CommandButton btnEdit 
      Caption         =   "&Modificar"
      Height          =   375
      Left            =   5040
      TabIndex        =   14
      Top             =   5520
      Width           =   855
   End
   Begin VB.CommandButton btnDel 
      Caption         =   "&Eliminar"
      Height          =   375
      Left            =   5040
      TabIndex        =   15
      Top             =   5160
      Width           =   855
   End
   Begin VB.CommandButton btnNew 
      Caption         =   "&Nuevo"
      Height          =   375
      Left            =   5040
      TabIndex        =   11
      Top             =   4800
      Width           =   855
   End
   Begin VB.Frame Frame1 
      Height          =   2175
      Left            =   120
      TabIndex        =   0
      Top             =   4680
      Width           =   4335
      Begin VB.TextBox txtCodigo 
         Height          =   315
         Left            =   1560
         MaxLength       =   6
         TabIndex        =   5
         Top             =   240
         Width           =   1335
      End
      Begin VB.TextBox txtDescripcion 
         Height          =   315
         Left            =   1560
         MaxLength       =   50
         TabIndex        =   4
         Top             =   600
         Width           =   2655
      End
      Begin VB.ComboBox cmbTipo 
         Height          =   315
         Left            =   1560
         TabIndex        =   3
         Top             =   1320
         Width           =   2295
      End
      Begin VB.ComboBox cmbRC 
         Height          =   315
         Left            =   1560
         TabIndex        =   2
         Top             =   960
         Width           =   615
      End
      Begin VB.ComboBox cmbSN 
         Height          =   315
         Left            =   1560
         TabIndex        =   1
         Top             =   1680
         Width           =   615
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Codigo de Cuenta:"
         Height          =   255
         Left            =   120
         TabIndex        =   10
         Top             =   240
         Width           =   1365
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Descripcion:"
         Height          =   255
         Left            =   480
         TabIndex        =   9
         Top             =   600
         Width           =   1005
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         Caption         =   "Tipo:"
         Height          =   255
         Left            =   480
         TabIndex        =   8
         Top             =   1320
         Width           =   1005
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         Caption         =   "Monetario:"
         Height          =   255
         Left            =   480
         TabIndex        =   7
         Top             =   1680
         Width           =   1005
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         Caption         =   "Rubro o Cuenta:"
         Height          =   255
         Left            =   240
         TabIndex        =   6
         Top             =   960
         Width           =   1245
      End
   End
   Begin VB.Label lblestadodestino 
      BorderStyle     =   1  'Fixed Single
      Height          =   255
      Left            =   360
      TabIndex        =   18
      Top             =   8040
      Width           =   3255
   End
End
Attribute VB_Name = "frmContaPlanCtas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Const K_ROOT = "ROOT"

Dim lFirstActivate As Boolean
Dim lInEdit As Boolean
Dim lNew As Boolean
Dim nIdEdit As Long

Dim conn As New ADODB.Connection
Dim rsPlan As New ADODB.Recordset




'Dim Db As Database
'Dim rsPlan As Recordset
'Dim rsConceptos As Recordset
'Dim rsTemp As Recordset



Private Sub btnCancel_Click()
    If lInEdit Then
        
        'Restauro los datos siu eran una modificacoin
        If Not lNew Then
            txtCodigo.Text = txtCodigo.Tag
            txtDescripcion.Text = txtDescripcion.Tag
            cmbRC.Text = cmbRC.Tag
            cmbTipo.Text = cmbTipo.Tag
            cmbSN.Text = cmbSN.Tag
        End If
        EnableEdit False
    Else
        Unload Me
    End If
End Sub

Private Sub btnEdit_Click()
    'Guardo los datos anteriores
    txtCodigo.Tag = txtCodigo.Text
    txtDescripcion.Tag = txtDescripcion.Text
    cmbRC.Tag = cmbRC.Text
    cmbTipo.Tag = cmbTipo.Text
    cmbSN.Tag = cmbSN.Text
    
    EnableEdit True
    lNew = False
End Sub

Private Sub btnNew_Click()
    EnableEdit True
    lNew = True
End Sub

Private Sub btnSave_Click()
    Dim sSql As String
    Dim rs As New ADODB.Recordset
    Set rs = New ADODB.Recordset
    

    'Verifico que el codigo de cuenta que acabdo de ingresar no exista
    
    sSql = "SELECT * FROM CONT_Plan_Ctas WHERE CodCta = '" & txtCodigo.Text & "' AND Id <> " & nIdEdit
    
    rs.Open sSql, conn, adLockOptimistic
    'rs.Open sql, conn, adOpenDynamic, adLockOptimistic
    If rs.RecordCount > 0 Then
        MsgBox "El codigo de cuenta que acaba de ingresar ya existe !!!", vbOKOnly + vbExclamation, "Atencion"
        Exit Sub
    End If
    rs.Close
    
            
            
    sSql = "SELECT * FROM CONT_Plan_Ctas "
    rs.Open sSql, conn, adOpenDynamic, adLockOptimistic
    With rs
        If lNew Then
            .AddNew
            Else
            '.Edit
        End If
        !CodCta = txtCodigo.Text
        !descripcion = txtDescripcion.Text
        !Rub_Cta = cmbRC.Text
        !Tipo = cmbTipo.Text
        !Monetario = Left(cmbSN.Text, 1)
        .Update
        
    End With

    rs.Close

    Call EnableEdit(False)
    Call CargarArbol
    'tvPlanCtas_Click
    

End Sub

Private Sub Command1_Click()

'With rsPlan
'    .MoveFirst
'    Do While Not .EOF
'        If .Fields("Tipo") = "Pasivo" Then
'            .Edit
'                .Fields("Tipo") = "2 - Pasivo"
'            .Update
'        End If
'        .MoveNext
'    Loop
'MsgBox "fin"
'End With



End Sub

Private Sub Form_Activate()
    If lFirstActivate Then
        
        If lblestadodestino.Caption = "ABMPROV" Then
            frmProveedores.lbldescplancta.BackColor = &HC0FFC0
            Me.tvPlanCtas.SetFocus
        End If
        Call EnableEdit(False)
        lFirstActivate = False
        Call InitAll
        Call CargarArbol
    End If
End Sub

Private Sub Form_Load()
    
    CenterWin Me
    lFirstActivate = True
    
    'Set Db = OpenDatabase(GetPathMDB())
    'Set rsPlan = Db.OpenRecordset("SELECT * FROM CONT_Plan_Ctas ORDER BY CodCta", dbOpenDynaset)
    'Set rsConceptos = Db.OpenRecordset("CONT_Conceptos_Tipo", dbOpenDynaset)
    
    
If Principal.lblflato.BorderStyle = 0 Then
    Me.BackColor = &H8000000F
    conn.ConnectionString = Connect
Else
    Me.BackColor = &H80&
    conn.ConnectionString = ConnectPRUEBA
End If
conn.Open
    

    Call PieDeFormulario(Me)
End Sub

Private Sub Form_Unload(Cancel As Integer)
    On Error Resume Next
    
    conn.Close
    
End Sub

Private Function QuitarCeros(sCodCta As String) As String
Dim nDesp As Long

    'Le quito los ceros de la derecha
    nDesp = Len(sCodCta)
    While Mid(sCodCta, nDesp, 1) = "0"
        nDesp = nDesp - 1
    Wend
    QuitarCeros = Left(sCodCta, nDesp)
End Function

Private Sub CargarArbol(Optional sCuenta As String = "", Optional nId As Long = 0)

Dim sSql As String

Set rsPlan = New ADODB.Recordset



Dim sMsg As String
Dim xParent As String
Dim sCodCta As String
Dim sDesCta As String
Dim sCta As String

Dim xNodo As MSComctlLib.Node
Dim Nodo1 As MSComctlLib.Node
Dim xNodoSelected As MSComctlLib.Node

    On Error GoTo UnError

    'Set Db = OpenDatabase(GetPathMDB())
    'Set rsPlan = Db.OpenRecordset("SELECT * FROM CONT_Plan_Ctas ORDER BY CodCta", dbOpenDynaset)
    
    sSql = "SELECT * FROM CONT_Plan_Ctas ORDER BY CodCta"
    
    
    
    rsPlan.Open sSql, conn, adOpenStatic, adLockOptimistic
    With rsPlan
        If Not (rsPlan.BOF And rsPlan.EOF) Then
            
            'Creo el Nodo Raiz
            tvPlanCtas.Nodes.Clear
            sCodCta = K_ROOT
            sDesCta = "Plan De Cuentas"
            Set Nodo1 = tvPlanCtas.Nodes.Add(, , sCodCta, "Plan de cuentas")
            Nodo1.Expanded = True
            
            .MoveFirst
            While Not .EOF
            
            
                sCta = QuitarCeros(rsPlan!CodCta)
                sCodCta = K_ROOT & sCta
                sDesCta = rsPlan!CodCta & " - " & rsPlan!descripcion
                
                
                
                If !Rub_Cta = "R" Then
                    xParent = K_ROOT & sCta
                    xParent = QuitarCeros(Left(xParent, Len(xParent) - 1))
                    
                    'Crea la RAMA
                    Set xNodo = tvPlanCtas.Nodes.Add(xParent, tvwChild, sCodCta, sDesCta)
                        xNodo.Tag = rsPlan!Id
                        
                    If Len(sCta) = 1 Then
                        xNodo.Expanded = True
                    End If
                Else
                    'Crea la Cuenta
                    xParent = K_ROOT & Left(sCta, 4)
                    Set xNodo = tvPlanCtas.Nodes.Add(xParent, tvwChild, sCodCta, sDesCta)
                        xNodo.Tag = rsPlan!Id
                        
                End If
                
                'Verifica si se pidio que se preseleccione una cuenta al mostrar elarbol
                If sCuenta = rsPlan!CodCta Or nId = rsPlan!Id Then
                    Set xNodoSelected = xNodo
                    'xNodo.EnsureVisible = True
                End If
                
                .MoveNext
            Wend
            
            'Selecciona la ultima cuenta o la cuenta pedida por defecto
            If sCuenta = "" And nId = 0 Then
                rsPlan.MoveLast
                xNodo.Selected = True
                xNodo.Expanded = True
                MostrarCuenta
            Else
                xNodoSelected.Selected = True
                xNodoSelected.Expanded = True
            End If
            tvPlanCtas.SetFocus
    
        End If
        
        .Close
        
    End With
    
    
    
    
    Exit Sub
    
UnError:
    If Err.Number = 35601 Then
        'If Len(xParent) > 1 Then
        '    xParent = Left(xParent, Len(xParent) - 2)
        'Else
            xParent = Left(xParent, Len(xParent) - 1)
        'End If
        'MsgBox Error.descripcion
        Resume
    Else
        sMsg = "Ha ocurrido un error durante la lectura del Plan de cuentas" & Chr(13) & _
               "desea reintentar la operación" & Chr(13) & Chr(13) & _
               Err.Description & " (" & Err.Number & ")"
               
        If MsgBox(sMsg, vbYesNo + vbQuestion + vbDefaultButton1, "Atencion") = vbYes Then
            Resume
        End If
    End If
End Sub

Private Sub tvPlanCtas_Click()

Dim sSql As String

'sSql = " SELECT Clientes.CodCli From clientes WHERE   Clientes.CodCli =  " & Lblcodigo.Caption
'Rs.Open sSql, conn, adLockOptimistic
'If (Rs.BOF And Rs.EOF) Then
    
    If Not lInEdit Then
        
        sSql = " SELECT CONT_Plan_Ctas.id, CONT_Plan_Ctas.CodCta, CONT_Plan_Ctas.Descripcion, CONT_Plan_Ctas.Rub_Cta, CONT_Plan_Ctas.Tipo, CONT_Plan_Ctas.Monetario " & _
              " From CONT_Plan_Ctas WHERE  CONT_Plan_Ctas.CodCta = '" & Left(tvPlanCtas.SelectedItem.Text, 6) & "'"
        rsPlan.Open sSql, conn, adOpenStatic, adLockOptimistic
        If Not (rsPlan.BOF And rsPlan.EOF) Then
            'rsPlan.FindFirst " CodCta= '" & Left(tvPlanCtas.SelectedItem.Text, 6) & "'"
            'rsPlan.Find " CodCta= '" & Left(tvPlanCtas.SelectedItem.Text, 6) & "'"
            nIdEdit = tvPlanCtas.SelectedItem.Tag
            Call MostrarCuenta
        End If
        rsPlan.Close
    End If
End Sub

Private Sub InitAll()
    
    cmbTipo.Clear
    
    
    Dim sSql As String
    
    Dim rsConceptos As New ADODB.Recordset
    Set rsConceptos = New ADODB.Recordset
    
    sSql = " SELECT CONT_Conceptos_Tipo.Codigo, CONT_Conceptos_Tipo.Descripcion FROM CONT_Conceptos_Tipo "
    

    'rs.Open ssql, Conn, adOpenDynamic, adLockOptimistic
    
    rsConceptos.Open sSql, conn, adOpenStatic, adLockOptimistic
    
    If (rsConceptos.BOF And rsConceptos.EOF) Then
        rsConceptos.MoveFirst
        Do While Not rsConceptos.EOF
            cmbTipo.AddItem rsConceptos!Codigo & " - " & rsConceptos!descripcion
            rsConceptos.MoveNext
        Loop
    End If
    
    rsConceptos.Close
    
    With cmbRC
        .Clear
        .AddItem "R"
        .AddItem "C"
    End With

    With cmbSN
        .Clear
        .AddItem "Si"
        .AddItem "No"
    End With


End Sub

Private Sub EnableEdit(lEdit As Boolean)
    lInEdit = lEdit
    
    txtCodigo.Enabled = lEdit
    txtDescripcion.Enabled = lEdit
    cmbRC.Enabled = lEdit
    cmbTipo.Enabled = lEdit
    cmbSN.Enabled = lEdit
    
    btnNew.Enabled = Not lEdit
    btnDel.Enabled = Not lEdit
    btnEdit.Enabled = Not lEdit
    'tvPlanCtas.Enabled = Not lEdit
    
    btnSave.Enabled = lEdit
    btnCancel.Caption = IIf(lInEdit, "Cancelar", "Cerrar")
    
    If lInEdit = False Then
        lNew = False
    End If
End Sub

Sub MostrarCuenta()
    txtCodigo.Text = IIf(IsNull(rsPlan!CodCta), "", rsPlan!CodCta)
    txtDescripcion.Text = IIf(IsNull(rsPlan!descripcion), "", rsPlan!descripcion)
    cmbRC.Text = IIf(IsNull(rsPlan!Rub_Cta), "", rsPlan!Rub_Cta)
    cmbTipo.Text = IIf(IsNull(rsPlan!Tipo), "", rsPlan!Tipo)
    cmbSN.Text = IIf(IsNull(rsPlan!Monetario), "", rsPlan!Monetario)
End Sub

Private Sub tvPlanCtas_DblClick()

If Me.lblestadodestino.Caption = "ABMPROV" Then
    With frmProveedores
        .lblcodplancta.Caption = tvPlanCtas.SelectedItem.Tag
        .lbldescplancta.Caption = tvPlanCtas.SelectedItem.Text
    End With
    
    Unload Me




ElseIf Me.lblestadodestino.Caption = "ING_COMPRAS" Then
    
    
    With frmCompras
        .lblidplandecta = tvPlanCtas.SelectedItem.Tag
        .lbldescplandecuenta = tvPlanCtas.SelectedItem.Text
    End With
    
    Unload Me







End If






End Sub

Private Sub tvPlanCtas_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
    KeyAscii = 0

End If



End Sub
