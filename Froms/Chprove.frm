VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmordpagocheques 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Ingreso de Cheques a la Tabla"
   ClientHeight    =   7875
   ClientLeft      =   4380
   ClientTop       =   1665
   ClientWidth     =   10020
   ControlBox      =   0   'False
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
   Icon            =   "Chprove.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   7875
   ScaleWidth      =   10020
   Begin VB.CommandButton BtnconsultaCC 
      Caption         =   "Listado de Cheques"
      Height          =   495
      Left            =   0
      TabIndex        =   29
      Top             =   6600
      Width           =   1215
   End
   Begin VB.Frame Frameterceros 
      Height          =   5895
      Left            =   0
      TabIndex        =   20
      Top             =   600
      Width           =   9855
      Begin VB.TextBox txtNroInterno 
         Height          =   285
         Left            =   6120
         TabIndex        =   28
         Top             =   240
         Width           =   1455
      End
      Begin VB.CommandButton btnBusInterno 
         Caption         =   "Buscar por Nro Interno"
         Height          =   285
         Left            =   7560
         TabIndex        =   27
         Top             =   240
         Width           =   2175
      End
      Begin VB.CommandButton Command1 
         Caption         =   "Buscar por Nro de Cheque"
         Height          =   285
         Left            =   2280
         TabIndex        =   26
         Top             =   240
         Width           =   2415
      End
      Begin VB.TextBox Text1 
         Height          =   285
         Left            =   120
         TabIndex        =   25
         Top             =   240
         Width           =   2175
      End
      Begin MSComctlLib.ListView ListView1 
         Height          =   4815
         Left            =   120
         TabIndex        =   21
         Top             =   600
         Width           =   9615
         _ExtentX        =   16960
         _ExtentY        =   8493
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         Checkboxes      =   -1  'True
         FullRowSelect   =   -1  'True
         GridLines       =   -1  'True
         _Version        =   393217
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         BorderStyle     =   1
         Appearance      =   1
         NumItems        =   0
      End
   End
   Begin VB.Frame Frame1 
      Height          =   615
      Left            =   0
      TabIndex        =   16
      Top             =   0
      Width           =   9855
      Begin VB.ComboBox ComboTipo 
         Height          =   360
         Left            =   2280
         Style           =   2  'Dropdown List
         TabIndex        =   17
         Top             =   240
         Width           =   3015
      End
      Begin VB.Label Label11 
         Caption         =   "Tipo de Cheque:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   120
         TabIndex        =   18
         Top             =   240
         Width           =   2535
      End
   End
   Begin VB.Frame Framepropio 
      Height          =   2535
      Left            =   0
      TabIndex        =   2
      Top             =   720
      Width           =   8535
      Begin VB.CommandButton btnaddprov 
         Caption         =   "..."
         Height          =   315
         Left            =   5520
         TabIndex        =   19
         Top             =   1200
         Width           =   255
      End
      Begin VB.TextBox txtnrocheque 
         Height          =   360
         Left            =   2280
         TabIndex        =   13
         Top             =   120
         Width           =   3255
      End
      Begin VB.TextBox TextFecha 
         Height          =   360
         Left            =   2280
         TabIndex        =   6
         Top             =   480
         Width           =   2055
      End
      Begin VB.TextBox TextImporte 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   2280
         TabIndex        =   5
         Text            =   "0"
         Top             =   1920
         Width           =   1815
      End
      Begin VB.TextBox TextFechaPagDif 
         Height          =   360
         Left            =   2280
         TabIndex        =   4
         Top             =   840
         Width           =   2055
      End
      Begin VB.ComboBox cmbctabria 
         Height          =   360
         Left            =   2280
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   1560
         Width           =   3255
      End
      Begin VB.Label idctabanco 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   3720
         TabIndex        =   24
         Top             =   3840
         Visible         =   0   'False
         Width           =   855
      End
      Begin VB.Label idbanco 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2760
         TabIndex        =   23
         Top             =   3840
         Visible         =   0   'False
         Width           =   855
      End
      Begin VB.Label lblcuentabco 
         BorderStyle     =   1  'Fixed Single
         Height          =   375
         Left            =   5040
         TabIndex        =   22
         Top             =   3720
         Visible         =   0   'False
         Width           =   2655
      End
      Begin VB.Label lblnombrebanco 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   2880
         TabIndex        =   15
         Top             =   1200
         Width           =   2655
      End
      Begin VB.Label lblcodbanco 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   2280
         TabIndex        =   14
         Top             =   1200
         Width           =   615
      End
      Begin VB.Label Label1 
         Caption         =   "Fecha:"
         Height          =   255
         Left            =   60
         TabIndex        =   12
         Top             =   480
         Width           =   1995
      End
      Begin VB.Label Label2 
         Caption         =   "Nº Cheque:"
         Height          =   255
         Left            =   60
         TabIndex        =   11
         Top             =   120
         Width           =   1995
      End
      Begin VB.Label Label3 
         Caption         =   "Banco:"
         Height          =   255
         Left            =   60
         TabIndex        =   10
         Top             =   1200
         Width           =   1995
      End
      Begin VB.Label Label4 
         Caption         =   "Importe:"
         Height          =   255
         Left            =   60
         TabIndex        =   9
         Top             =   1920
         Width           =   1995
      End
      Begin VB.Label Label9 
         Caption         =   "Fecha Pago Dif:"
         Height          =   255
         Left            =   60
         TabIndex        =   8
         Top             =   840
         Width           =   1995
      End
      Begin VB.Label Label5 
         Caption         =   "Cta. Bria."
         Height          =   255
         Left            =   60
         TabIndex        =   7
         Top             =   1560
         Width           =   1995
      End
   End
   Begin VB.CommandButton btncancelar 
      Caption         =   "&Finalizar"
      Height          =   375
      Left            =   8760
      TabIndex        =   1
      Top             =   6600
      Width           =   1095
   End
   Begin VB.CommandButton btnaceptar 
      Caption         =   "&Aceptar"
      Height          =   375
      Left            =   7440
      TabIndex        =   0
      Top             =   6600
      Width           =   1215
   End
   Begin VB.Label lblFlato 
      Height          =   495
      Left            =   10680
      TabIndex        =   30
      Top             =   2400
      Width           =   975
   End
End
Attribute VB_Name = "frmordpagocheques"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim filascheques As Integer
Dim conn As New ADODB.Connection

Const fmtNro = "######0.00"




Private Sub Btnaceptar_Click()


Call cargochequesportipo
Call frmordpago.TotalesdeOP



'Unload Me


'Me.Visible = False

End Sub
Private Sub Limpiar()
'ComboTipo.Clear

Me.txtnrocheque.Text = ""

textFecha.Text = ""
TextFechaPagDif.Text = ""

Me.lblcodbanco.Caption = ""

Me.lblnombrebanco.Caption = ""


TextImporte.Text = ""
cmbctabria.Clear
End Sub

Private Sub btnaddprov_Click()
    
    
    
    
frmBUS_BCOCUENTA.lbldestino.Caption = "ADDBCO_OPCHEQUE"
frmBUS_BCOCUENTA.Show vbModal




Call cargocuentasbanco


Me.cmbctabria.Text = Me.lblcuentabco.Caption









End Sub

Private Sub btnBusInterno_Click()

If IsNumeric(Me.txtnrointerno.Text) = False Then
    
    'MsgBox "Error de dato"
    'txtNroInterno.SetFocus
    'Exit Sub
    
    txtnrointerno.Text = ""

End If


Call cargocheuqesterceros

End Sub

Private Sub btnCancelar_Click()

Me.Visible = False


End Sub










Private Sub ComboTipo_Click()
    
    If ComboTipo.Text = "Terceros" Then
        Me.Framepropio.Visible = False
        Me.Frameterceros.Visible = True
        Call cargocheuqesterceros
    Else
        Me.Framepropio.Visible = True
        Me.Frameterceros.Visible = False
    End If
    
End Sub




Private Sub CtasBrias()
    
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset
Dim sql As String

cmbctabria.Clear

sql = "select * from bancos order by Descripcion"
rs.Open sql, conn, adLockOptimistic
If (rs.BOF And rs.EOF) = False Then
    rs.MoveFirst
    Do While Not rs.EOF
        'cmbctabria.AddItem rs!NumeroDeCuenta
        rs.MoveNext
    Loop
End If
rs.Close

End Sub

Private Sub Command1_Click()

Call cargocheuqesterceros

End Sub

Private Sub Form_Activate()



If Me.lblflato.BorderStyle = 0 Then
    BackColor = &H8000000F
Else
    BackColor = &HFF8080
End If








End Sub

Private Sub Form_Load()

    
BackColor = &H8000000F
conn.ConnectionString = Connect

conn.Open

Call CenterWin(Me)

ComboTipo.Clear
ComboTipo.AddItem "Propio"
ComboTipo.AddItem "Terceros"

Call Bancos
Call CtasBrias
filascheques = 1
Call configgrid

ComboTipo.Text = "Propio"





    Call PieDeFormulario(Me)
End Sub
Private Sub Bancos()

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset
Dim sql As String

sql = "select * from bancos order by Descripcion"
rs.Open sql, conn, adLockOptimistic
If (rs.BOF And rs.EOF) = False Then
    rs.MoveFirst
    Do While Not rs.EOF
        'cmbbanco.AddItem rs!Descripcion
        rs.MoveNext
    Loop
End If
rs.Close



End Sub



Private Sub Form_Unload(Cancel As Integer)

    On Error Resume Next
    conn.Close



End Sub


Private Sub lblFlato_Click()


If lblflato.BorderStyle = 0 Then
    lblflato.BorderStyle = 1
    BackColor = &H80&
Else
    BackColor = &H8000000F
    lblflato.BorderStyle = 0
End If




End Sub

Private Sub ListView1_DblClick()

'Call cargochequesportipo
'Unload Me



End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
    KeyAscii = 0
    Command1.SetFocus
End If

End Sub

Private Sub textFecha_KeyPress(KeyAscii As Integer)
    
If KeyAscii = 13 Then
    KeyAscii = 0
    TextFechaPagDif.SetFocus
    


Else
    KeyAscii = fmtFecha(textFecha, KeyAscii)
End If
    
    
    
    
End Sub

Private Sub textFecha_LostFocus()
Dim a, B, c, d, e, f, Aux1, Aux2 As String
Dim Fecha As String
    If textFecha.Text <> "" Then
        Fecha = textFecha.Text
        textFecha.Text = valFecha(Fecha)
    End If
    If Len(textFecha.Text) = 4 Or Len(textFecha.Text) = 5 Then
        Beep
        MsgBox "Debe ingresar la fecha con el formato ddmmaa", 4144, "Error"
        textFecha.SetFocus
        SendKeys "{HOME}" & "+" & "{END}"
    ElseIf Len(textFecha.Text) = 6 Then
        a = Left(textFecha.Text, 2)
        B = Right(Left(textFecha.Text, 4), 2)
        c = Right(textFecha.Text, 2)
        d = Right(a, 1)
        e = Right(B, 1)
        If d = "/" And e = "/" Or d = "-" And e = "-" Then
            textFecha.Text = Format(textFecha.Text, "dd/mm/yy")
        ElseIf d = "/" And e <> "/" Then
            Aux1 = Left(textFecha.Text, 4)
            Aux2 = Right(textFecha.Text, 2)
            textFecha.Text = Format(Aux1 & "/" & Aux2, "dd/mm/yy")
        ElseIf d = "-" And e <> "-" Then
            Aux1 = Left(textFecha.Text, 4)
            Aux2 = Right(textFecha.Text, 2)
            textFecha.Text = Format(Aux1 & "-" & Aux2, "dd/mm/yy")
        ElseIf d <> "/" And e = "/" Or d <> "-" And e = "-" Then
            Beep
            MsgBox "Debe ingresar la fecha correctamente", 4144, "Error"
            textFecha.SetFocus
            SendKeys "{HOME}" & "+" & "{END}"
        Else
            textFecha.Text = a & "/" & B & "/" & c
        End If
    ElseIf Len(textFecha.Text) = 7 Then
        a = Left(textFecha.Text, 2)
        B = Left(textFecha.Text, 3)
        c = Right(textFecha.Text, 3)
        d = Right(a, 1)
        e = Right(B, 1)
        f = Left(c, 1)
        If (d = "/" And f = "/") Or (e = "/" And f = "/") Or (d = "-" And f = "-") Or (e = "-" And f = "-") Then
            textFecha.Text = Format(textFecha.Text, "dd/mm/yy")
        ElseIf (e = "/" And f <> "/") Then
            Aux1 = Left(textFecha.Text, 5)
            Aux2 = Right(textFecha.Text, 2)
            textFecha.Text = Format(Aux1 & "/" & Aux2, "dd/mm/yy")
        ElseIf (e <> "/" And f = "/") Then
            Aux1 = Left(textFecha.Text, 2)
            Aux2 = Right(textFecha.Text, 5)
            textFecha.Text = Format(Aux1 & "/" & Aux2, "dd/mm/yy")
        ElseIf (e = "-" And f <> "-") Then
            Aux1 = Left(textFecha.Text, 5)
            Aux2 = Right(textFecha.Text, 2)
            textFecha.Text = Format(Aux1 & "-" & Aux2, "dd/mm/yy")
        ElseIf (e <> "-" And f = "-") Then
            Aux1 = Left(textFecha.Text, 2)
            Aux2 = Right(textFecha.Text, 5)
            textFecha.Text = Format(Aux1 & "-" & Aux2, "dd/mm/yy")
        End If
    ElseIf Len(textFecha.Text) = 8 Then
        textFecha.Text = Format(textFecha.Text, "dd/mm/yy")
    End If

    If textFecha.Text <> "" And Not IsDate(textFecha.Text) Then
        Beep
        MsgBox "La fecha ingresada es incorrecta", 4144, "Error"
        textFecha.SetFocus
        SendKeys "{HOME}" & "+" & "{END}"
    End If
End Sub

Private Sub TextFechaPagDif_KeyPress(KeyAscii As Integer)
    
If KeyAscii = 13 Then
    KeyAscii = 0
    btnaddprov.SetFocus
    
Else
    
    KeyAscii = fmtFecha(TextFechaPagDif, KeyAscii)
End If

End Sub

Private Sub TextFechaPagDif_LostFocus()
Dim a, B, c, d, e, f, Aux1, Aux2 As String
Dim Fecha As String
    If TextFechaPagDif.Text <> "" Then
        Fecha = TextFechaPagDif.Text
        TextFechaPagDif.Text = valFecha(Fecha)
    End If
    If Len(TextFechaPagDif.Text) = 4 Or Len(TextFechaPagDif.Text) = 5 Then
        Beep
        MsgBox "Debe ingresar la fecha con el formato ddmmaa", 4144, "Error"
        TextFechaPagDif.SetFocus
        SendKeys "{HOME}" & "+" & "{END}"
    ElseIf Len(TextFechaPagDif.Text) = 6 Then
        a = Left(TextFechaPagDif.Text, 2)
        B = Right(Left(TextFechaPagDif.Text, 4), 2)
        c = Right(TextFechaPagDif.Text, 2)
        d = Right(a, 1)
        e = Right(B, 1)
        If d = "/" And e = "/" Or d = "-" And e = "-" Then
            TextFechaPagDif.Text = Format(TextFechaPagDif.Text, "dd/mm/yy")
        ElseIf d = "/" And e <> "/" Then
            Aux1 = Left(TextFechaPagDif.Text, 4)
            Aux2 = Right(TextFechaPagDif.Text, 2)
            TextFechaPagDif.Text = Format(Aux1 & "/" & Aux2, "dd/mm/yy")
        ElseIf d = "-" And e <> "-" Then
            Aux1 = Left(TextFechaPagDif.Text, 4)
            Aux2 = Right(TextFechaPagDif.Text, 2)
            TextFechaPagDif.Text = Format(Aux1 & "-" & Aux2, "dd/mm/yy")
        ElseIf d <> "/" And e = "/" Or d <> "-" And e = "-" Then
            Beep
            MsgBox "Debe ingresar la fecha correctamente", 4144, "Error"
            TextFechaPagDif.SetFocus
            SendKeys "{HOME}" & "+" & "{END}"
        Else
            TextFechaPagDif.Text = a & "/" & B & "/" & c
        End If
    ElseIf Len(TextFechaPagDif.Text) = 7 Then
        a = Left(TextFechaPagDif.Text, 2)
        B = Left(TextFechaPagDif.Text, 3)
        c = Right(TextFechaPagDif.Text, 3)
        d = Right(a, 1)
        e = Right(B, 1)
        f = Left(c, 1)
        If (d = "/" And f = "/") Or (e = "/" And f = "/") Or (d = "-" And f = "-") Or (e = "-" And f = "-") Then
            TextFechaPagDif.Text = Format(TextFechaPagDif.Text, "dd/mm/yy")
        ElseIf (e = "/" And f <> "/") Then
            Aux1 = Left(TextFechaPagDif.Text, 5)
            Aux2 = Right(TextFechaPagDif.Text, 2)
            TextFechaPagDif.Text = Format(Aux1 & "/" & Aux2, "dd/mm/yy")
        ElseIf (e <> "/" And f = "/") Then
            Aux1 = Left(TextFechaPagDif.Text, 2)
            Aux2 = Right(TextFechaPagDif.Text, 5)
            TextFechaPagDif.Text = Format(Aux1 & "/" & Aux2, "dd/mm/yy")
        ElseIf (e = "-" And f <> "-") Then
            Aux1 = Left(TextFechaPagDif.Text, 5)
            Aux2 = Right(TextFechaPagDif.Text, 2)
            TextFechaPagDif.Text = Format(Aux1 & "-" & Aux2, "dd/mm/yy")
        ElseIf (e <> "-" And f = "-") Then
            Aux1 = Left(TextFechaPagDif.Text, 2)
            Aux2 = Right(TextFechaPagDif.Text, 5)
            TextFechaPagDif.Text = Format(Aux1 & "-" & Aux2, "dd/mm/yy")
        End If
    ElseIf Len(TextFechaPagDif.Text) = 8 Then
        TextFechaPagDif.Text = Format(TextFechaPagDif.Text, "dd/mm/yy")
    End If

    If TextFechaPagDif.Text <> "" And Not IsDate(TextFechaPagDif.Text) Then
        Beep
        MsgBox "La fecha ingresada es incorrecta", 4144, "Error"
        TextFechaPagDif.SetFocus
        SendKeys "{HOME}" & "+" & "{END}"
    End If
End Sub






Private Sub configgrid()

With ListView1
        ' El tipo de Listview que queremos es del tipo "reporte"
        .View = lvwReport
        ' Que muestre las líneas de separación entre datos
        .Gridlines = True
        ' Que no se puedan modificar los datos del listview
        .LabelEdit = lvwManual
        ' Añadimos las cabeceras
        .ColumnHeaders.Add , , "", 400
        .ColumnHeaders.Add , , "ID", 0
        .ColumnHeaders.Add , , "Fecha", 1400
        .ColumnHeaders.Add , , "Pago_Dif.", 1400 ', lvwColumnLeft
        .ColumnHeaders.Add , , "Nro.", 1700 ', lvwColumnRight
        .ColumnHeaders.Add , , "Banco", 2200 ', lvwColumnLeft
        .ColumnHeaders.Add , , "Importe", 1800, lvwColumnRight
    
    End With

End Sub




Private Sub cargocheuqesterceros()

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset
Dim sql As String

Dim indice As Integer

MousePointer = vbHourglass

'sSql = sSql & " TRIM(UCASE(Clientes.RazonSoc))  LIKE   '%" & UCase(Trim(Me.txtBusdescripcion.Text)) & "%'"


If Len(Trim$(Me.Text1.Text)) > 0 Then
    
    sql = " SELECT Chequexreci.ID, Chequexreci.Fecha, Chequexreci.FechaPagDif, Chequexreci.NroCheque, Chequexreci.Banco, Chequexreci.Importe, Chequexreci.Utilizado, Chequexreci.Tipo, Chequexreci.CargaInicial, Chequexreci.AQuien, Chequexreci.FechaSalida, Chequexreci.OrdPago, Chequexreci.flato, Chequexreci.NroOrdenPago " & _
          " From Chequexreci " & _
          " Where (((Chequexreci.Utilizado) = 'N') AND ((Chequexreci.Tipo) = 'Terceros')) AND ((Chequexreci.flato) = " & Me.lblflato.BorderStyle & " ) AND  trim(Ucase(Chequexreci.NroCheque)) LIKE '%" & UCase(Trim(Me.Text1.Text)) & "%' " & _
          " ORDER BY Chequexreci.NroCheque , Chequexreci.FechaPagDif "


    
ElseIf Len(Trim$(Me.txtnrointerno.Text)) > 0 Then
    
    
    'sql = " SELECT Chequexreci.ID, Chequexreci.Fecha, Chequexreci.FechaPagDif, Chequexreci.NroCheque, Chequexreci.Banco, Chequexreci.Importe, Chequexreci.Utilizado, Chequexreci.Tipo, Chequexreci.CargaInicial, Chequexreci.AQuien, Chequexreci.FechaSalida, Chequexreci.OrdPago, Chequexreci.flato, Chequexreci.NroOrdenPago " & _
          " From Chequexreci " & _
          " Where (((Chequexreci.Utilizado) = 'N') And ((Chequexreci.Tipo) = 'Terceros')) And  trim(Ucase(Chequexreci.NroCheque)) LIKE '%" & UCase(Trim(Me.Text1.Text)) & "%' " & _
          " ORDER BY Chequexreci.NroCheque , Chequexreci.FechaPagDif "

    
    
    sql = " SELECT Chequexreci.ID, Chequexreci.Fecha, Chequexreci.FechaPagDif, Chequexreci.NroCheque, Chequexreci.Banco, Chequexreci.Importe, Chequexreci.Utilizado, Chequexreci.Tipo, Chequexreci.CargaInicial, Chequexreci.AQuien, Chequexreci.FechaSalida, Chequexreci.OrdPago, Chequexreci.flato, Chequexreci.NroOrdenPago, Chequexreci.NroInterno " & _
          " From Chequexreci WHERE (((Chequexreci.Utilizado)='N') AND ((Chequexreci.Tipo)='Terceros')  AND ((Chequexreci.flato) = " & Me.lblflato.BorderStyle & " )  AND ((Chequexreci.NroInterno)=  " & CLng(Me.txtnrointerno.Text) & ")) " & _
          " ORDER BY Chequexreci.NroCheque, Chequexreci.FechaPagDif "
    
    
    
    
Else
    
    sql = " SELECT Chequexreci.ID, Chequexreci.Fecha, Chequexreci.FechaPagDif, Chequexreci.NroCheque, Chequexreci.Banco, Chequexreci.Importe, Chequexreci.Utilizado, Chequexreci.Tipo, Chequexreci.CargaInicial, Chequexreci.AQuien, Chequexreci.FechaSalida, Chequexreci.OrdPago, Chequexreci.flato, Chequexreci.NroOrdenPago " & _
          " From Chequexreci " & _
          " Where (((Chequexreci.Utilizado) = 'N') And ((Chequexreci.Tipo) = 'Terceros') And ((Chequexreci.flato) = " & Me.lblflato.BorderStyle & " )) " & _
          " ORDER BY Chequexreci.NroCheque , Chequexreci.FechaPagDif "

End If



    rs.Open sql, conn, adLockOptimistic

    If (rs.BOF And rs.EOF) = False Then
        rs.MoveFirst
        indice = 1
        ListView1.ListItems.Clear
        Do While Not rs.EOF
            ListView1.ListItems.Add , , ""
            ListView1.ListItems(indice).SubItems(1) = rs.Fields("ID").Value
            ListView1.ListItems(indice).SubItems(2) = rs.Fields("Fecha").Value
            ListView1.ListItems(indice).SubItems(3) = rs.Fields("FechaPagDif").Value
            ListView1.ListItems(indice).SubItems(4) = rs.Fields("NroCheque").Value
            ListView1.ListItems(indice).SubItems(5) = rs.Fields("Banco").Value
            ListView1.ListItems(indice).SubItems(6) = Format(rs.Fields("Importe").Value, fmtIMPORTE2)
            rs.MoveNext
            indice = indice + 1
        Loop
        ListView1.Refresh
        rs.Close
    Else
        ListView1.ListItems.Clear
    End If
    
    
    MousePointer = vbDefault

       







End Sub





Private Sub TextImporte_GotFocus()

    TextImporte.SelStart = 0
    TextImporte.SelLength = Len(TextImporte.Text)


End Sub



Private Sub cargocuentasbanco()

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset
Dim sql As String

cmbctabria.Clear


sql = " SELECT CuentasBancarias.NumeroDeCuenta, CuentasBancarias.TipoCuenta, Bancos.Codigo " & _
      " FROM CuentasBancarias INNER JOIN Bancos ON CuentasBancarias.CodigoBanco = Bancos.Codigo " & _
      " Where   Bancos.Codigo = " & Int(lblcodbanco.Caption) & _
      " ORDER BY CuentasBancarias.NumeroDeCuenta "


rs.Open sql, conn, adLockOptimistic

If (rs.BOF And rs.EOF) = False Then
    rs.MoveFirst
    Do While Not rs.EOF
        cmbctabria.AddItem rs.Fields("NumeroDeCuenta").Value
        rs.MoveNext
    Loop
End If
rs.Close

End Sub




Private Sub TextImporte_KeyPress(KeyAscii As Integer)


    If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then
    
    ElseIf KeyAscii = 13 Then
        KeyAscii = 0
        Btnaceptar.SetFocus
        
    Else
        KeyAscii = 0
    End If


End Sub




Private Sub cargochequesportipo()

Dim nIgual As Long
Dim curTemp As Currency

If Me.ComboTipo.Text = "Propio" Then
        
        If Len(RTrim(TextFechaPagDif.Text)) = 0 Or Len(RTrim(textFecha.Text)) = 0 Or Len(RTrim(Me.txtnrocheque.Text)) = 0 Or Len(RTrim(lblcodbanco.Caption)) = 0 Or Val(TextImporte.Text) = 0 Or Val(Me.cmbctabria.Text) = 0 Then
            Beep
            MsgBox "Faltan datos al cheque...", vbOKOnly + vbExclamation, "Atención"
            Exit Sub
        End If

        If curTemp < 0 Then
            Beep
            MsgBox "Los valores exceden el pago..", vbOKOnly + vbExclamation, kATENCION
            Exit Sub
        End If
        
        If IsNumeric(TextImporte.Text) Then
            curTemp = Format(CCur(frmordpago.lblEfectivo.Caption) - CCur(TextImporte.Text), "#,##0.00")
        End If
        
        
        With frmordpago
            .gridcheques.Rows = .gridcheques.Rows + 1
            .gridcheques.Row = .gridcheques.Rows - 1
            .gridcheques.Col = 0
            .gridcheques.Text = 0
            .gridcheques.Col = 1
            .gridcheques.Text = textFecha.Text
            .gridcheques.Col = 2
            .gridcheques.Text = TextFechaPagDif.Text
            
            .gridcheques.Col = 3
            '.gridcheques.Text = Me.cmbctabria.Text
            .gridcheques.Text = Me.txtnrocheque.Text
            
            .gridcheques.ColAlignment(3) = 1
            
            .gridcheques.Col = 4
            .gridcheques.Text = Me.lblnombrebanco.Caption
            .gridcheques.ColAlignment(4) = 1
            
            .gridcheques.Col = 5
            .gridcheques.Text = Format(TextImporte.Text, fmtIMPORTE2)
            .gridcheques.ColAlignment(5) = 7
            
            .gridcheques.Col = 6
            .gridcheques.Text = ComboTipo.Text
            
            .gridcheques.Col = 8
            .gridcheques.Text = cmbctabria.Text
            
            
            .gridcheques.Col = 9
            .gridcheques.Text = Me.idbanco.Caption
            
            
            .gridcheques.Col = 10
            .gridcheques.Text = Me.idctabanco.Caption
        
        
        
        
        End With
ElseIf Me.ComboTipo.Text = "Terceros" Then
    
    Dim i As Integer
    Dim estax As Boolean
    Dim i2 As Integer
    
    For i = 1 To Me.ListView1.ListItems.Count
        'Verifica que el cheque a ingresar exista
        'sql = "select * from chequexreci where NroCheque='" & grdcheques.TextMatrix(grdcheques.Row, 3) & "'"
        If Me.ListView1.ListItems(i).Checked = True Then
            estax = False
            For i2 = 1 To frmordpago.gridcheques.Rows - 1
                If frmordpago.gridcheques.TextMatrix(i2, 0) = Me.ListView1.ListItems(i).SubItems(1) Then
                    estax = True
                End If
            Next i2
            If estax = False Then
                With frmordpago
                    .gridcheques.Rows = .gridcheques.Rows + 1
                    .gridcheques.Row = .gridcheques.Rows - 1
                    .gridcheques.Col = 0
                    .gridcheques.Text = ListView1.ListItems(i).ListSubItems(1).Text
                    .gridcheques.Col = 1
                    .gridcheques.Text = ListView1.ListItems(i).ListSubItems(2).Text  'ListView1.SelectedItem.SubItems(2)
        
                    .gridcheques.Col = 2
                    .gridcheques.Text = ListView1.ListItems(i).ListSubItems(3).Text  ' ListView1.SelectedItem.SubItems(3)
        
                    .gridcheques.Col = 3
                    .gridcheques.Text = ListView1.ListItems(i).ListSubItems(4).Text   'ListView1.SelectedItem.SubItems(4)
                    .gridcheques.ColAlignment(3) = 1

                    .gridcheques.Col = 4
                    .gridcheques.Text = ListView1.ListItems(i).ListSubItems(5).Text    'ListView1.SelectedItem.SubItems(5)
                    .gridcheques.ColAlignment(4) = 1
        
                    .gridcheques.Col = 5
                    .gridcheques.Text = Format(ListView1.ListItems(i).ListSubItems(6).Text, fmtIMPORTE2)                 ' Format(ListView1.SelectedItem.SubItems(6), fmtIMPORTE2)
                    .gridcheques.ColAlignment(5) = 7
        
                    .gridcheques.Col = 6
                    .gridcheques.Text = "Terceros"
            
                    .gridcheques.Col = 8
                    .gridcheques.Text = ""
                End With
            End If
        End If
    Next i
End If
'Call frmordpago   SumarTotalesOP
Call Limpiar

End Sub











Private Sub TextImporte_LostFocus()


If IsNumeric(TextImporte.Text) = False Then
    MsgBox "Error de dato"
    TextImporte.SetFocus

End If




End Sub

Private Sub txtnrocheque_KeyPress(KeyAscii As Integer)

'If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then

'ElseIf KeyAscii = 13 Then

'Else
'    KeyAscii = 0
'End If



If KeyAscii = 13 Then
    KeyAscii = 0
    textFecha.SetFocus
    

End If




End Sub

Private Sub txtnrointerno_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
    KeyAscii = 0
    Me.btnBusInterno.SetFocus
    
End If



If InStr("0123456789" & Chr(8), Chr(KeyAscii)) = 0 Then KeyAscii = 0




End Sub

