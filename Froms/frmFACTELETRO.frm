VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmFACTELETRO 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Factura Eletronica"
   ClientHeight    =   7245
   ClientLeft      =   1815
   ClientTop       =   2880
   ClientWidth     =   13155
   Icon            =   "frmFACTELETRO.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7245
   ScaleWidth      =   13155
   Begin VB.PictureBox Picture1 
      Height          =   375
      Left            =   13680
      ScaleHeight     =   315
      ScaleWidth      =   3915
      TabIndex        =   22
      Top             =   1680
      Visible         =   0   'False
      Width           =   3975
   End
   Begin VB.CommandButton Command4 
      Caption         =   "&Nota de Credito"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   840
      Left            =   1200
      Style           =   1  'Graphical
      TabIndex        =   17
      Top             =   6000
      Width           =   1170
   End
   Begin VB.CommandButton Command3 
      Caption         =   "&Nota de Debito"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   840
      Left            =   2400
      Style           =   1  'Graphical
      TabIndex        =   16
      Top             =   6000
      Width           =   1170
   End
   Begin VB.CommandButton Command2 
      Caption         =   "&Factura Eletronica"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   840
      Left            =   0
      Style           =   1  'Graphical
      TabIndex        =   15
      Top             =   6000
      Width           =   1170
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Imprimir"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   840
      Left            =   10680
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   6000
      Width           =   1170
   End
   Begin VB.Frame Frame1 
      Height          =   1815
      Left            =   0
      TabIndex        =   3
      Top             =   0
      Width           =   13095
      Begin VB.CommandButton Command5 
         Caption         =   "Marca todos"
         Height          =   375
         Left            =   0
         TabIndex        =   21
         Top             =   1440
         Width           =   1335
      End
      Begin VB.CommandButton Command6 
         Caption         =   "Quitar marcas"
         Height          =   375
         Left            =   1320
         TabIndex        =   20
         Top             =   1440
         Width           =   1335
      End
      Begin VB.CommandButton Command7 
         Caption         =   "Marca todos no autorizados"
         Height          =   375
         Left            =   2640
         TabIndex        =   19
         Top             =   1440
         Width           =   2175
      End
      Begin VB.ComboBox cmbletra 
         Height          =   315
         Left            =   3240
         Style           =   2  'Dropdown List
         TabIndex        =   18
         Top             =   840
         Width           =   855
      End
      Begin VB.ComboBox cmbestado 
         Height          =   315
         Left            =   5640
         Style           =   2  'Dropdown List
         TabIndex        =   12
         Top             =   480
         Width           =   2535
      End
      Begin VB.ComboBox cmbTipo 
         Height          =   315
         Left            =   3240
         Style           =   2  'Dropdown List
         TabIndex        =   10
         Top             =   480
         Width           =   1695
      End
      Begin VB.CommandButton btnOk 
         Caption         =   "Buscar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   915
         Left            =   11640
         Picture         =   "frmFACTELETRO.frx":0442
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   240
         Width           =   1035
      End
      Begin VB.TextBox TextFechaDesde 
         Height          =   285
         Left            =   120
         TabIndex        =   5
         Top             =   480
         Width           =   1275
      End
      Begin VB.TextBox TextFechaHasta 
         Height          =   285
         Left            =   1560
         TabIndex        =   4
         Top             =   480
         Width           =   1275
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Estado:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   5640
         TabIndex        =   13
         Top             =   240
         Width           =   660
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo de comprobantes"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   3240
         TabIndex        =   11
         Top             =   240
         Width           =   1905
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Desde"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   7
         Top             =   240
         Width           =   1455
      End
      Begin VB.Label Label2 
         Appearance      =   0  'Flat
         BackColor       =   &H00808080&
         BackStyle       =   0  'Transparent
         Caption         =   "Hasta"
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
         Height          =   255
         Left            =   1560
         TabIndex        =   6
         Top             =   240
         Width           =   1455
      End
   End
   Begin VB.CommandButton btnquit 
      Cancel          =   -1  'True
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
      Height          =   825
      Left            =   11880
      Picture         =   "frmFACTELETRO.frx":0A3F
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   6000
      Width           =   1170
   End
   Begin VB.CommandButton btnModificacion 
      Caption         =   "&Autorizar Afip"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   840
      Left            =   9480
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   6000
      Width           =   1170
   End
   Begin MSComctlLib.ListView Listcompbte 
      Height          =   4215
      Left            =   0
      TabIndex        =   0
      Top             =   1800
      Width           =   13095
      _ExtentX        =   23098
      _ExtentY        =   7435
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
   Begin VB.Label lblEstado 
      Alignment       =   1  'Right Justify
      Caption         =   "..."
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
      Left            =   2160
      TabIndex        =   14
      Top             =   6840
      Width           =   6975
   End
End
Attribute VB_Name = "frmFACTELETRO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit




Dim conn As New ADODB.Connection

Dim i As Integer

Dim Id As Long

Const fmtNro = "####,##0.00"





Private Sub btnModificacion_Click()

Dim nn As Long
Dim cancelado As Boolean
' Reiniciar indicador de cancelación.
gCancelacionAutorizacion = False
cancelado = False
MousePointer = vbHourglass
lblEstado.Caption = "Autorizando comprobantes solicitados......"
DoEvents

For i = 1 To Me.Listcompbte.ListItems.Count
    If Me.Listcompbte.ListItems(i).Checked = True Then
        If Me.Listcompbte.ListItems(i).ListSubItems(9).Text = "" Then
            nn = CLng(Me.Listcompbte.ListItems(i).ListSubItems(1).Text)
            Call PRODUCCIONPIDOCAEWSFEv1(nn)
            ' Verificar si el usuario canceló la autorización manual.
            If gCancelacionAutorizacion Or Listcompbte.ListItems(i).ListSubItems(9).Text = "" Then
                cancelado = True
                Exit For
            End If
        Else
            lblEstado.Caption = "......"
            DoEvents
            lblEstado.Caption = "......"
            MousePointer = vbNormal
            Exit Sub
        End If
    End If
Next i


' Actualizar conexión y listado.
conn.Close
conn.ConnectionString = Connect
conn.Open
Call busfactu

' Si canceló, no continuar con la impresión.
If cancelado Then
    lblEstado.Caption = "Autorización cancelada."
    MousePointer = vbNormal
    Exit Sub
End If

If nn > 0 Then
    If MsgBox("Imprime.........?", vbYesNo + vbInformation, "Atencion") = vbYes Then
        Call generaPDFfactura(nn, True, False)
    End If
End If

lblEstado.Caption = "......"
MousePointer = vbNormal



End Sub

Private Sub btnOk_Click()


Call busfactu

End Sub

Private Sub btnquit_Click()

Unload Me


End Sub



Private Sub Command1_Click()

For i = 1 To Me.Listcompbte.ListItems.Count
    'If Me.Listcompbte.ListItems(i).Checked = True And Listcompbte.ListItems(i).ListSubItems(9).Text <> "" Then
    If Me.Listcompbte.ListItems(i).Checked = True Then


        Call generaPDFfactura(CLng(Listcompbte.ListItems(i).ListSubItems(1).Text), False, False)

        'Call GenerarCodigodeBarras(CLng(Listcompbte.ListItems(i).ListSubItems(1).Text))
        'MsgBox Listcompbte.ListItems(i).ListSubItems(9).Text
    End If
Next i

End Sub

Private Sub Command2_Click()

FormFac.Show vbModal

End Sub

Private Sub Command3_Click()

FormNOTASDEDEBITO.Show vbModal




End Sub

Private Sub Command4_Click()

FormNOTASDECREDITOS.Show vbModal

End Sub

Private Sub Command5_Click()

For i = 1 To Me.Listcompbte.ListItems.Count
    Me.Listcompbte.ListItems(i).Checked = True
    
Next i


End Sub

Private Sub Command6_Click()

For i = 1 To Me.Listcompbte.ListItems.Count
    Me.Listcompbte.ListItems(i).Checked = False
    
Next i


End Sub

Private Sub Command7_Click()


For i = 1 To Me.Listcompbte.ListItems.Count
    Me.Listcompbte.ListItems(i).Checked = False
Next i

For i = 1 To Me.Listcompbte.ListItems.Count
    If Listcompbte.ListItems(i).SubItems(9) = "" Then
        Me.Listcompbte.ListItems(i).Checked = True
    End If
Next i


End Sub

Private Sub Form_Load()


Me.BackColor = &H8000000F
conn.ConnectionString = Connect
conn.Open


Call CenterWin(Me)
Call ConfListcompbte
Call cargocmb


Me.TextFechaDesde.Text = Date

Me.TextFechaHasta.Text = Date




    Call PieDeFormulario(Me)
End Sub









Private Function busfactu()



Dim sql As String

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim indice As Integer


sql = ""
Listcompbte.ListItems.Clear

If IsDate(TextFechaDesde.Text) And IsDate(Me.TextFechaHasta.Text) Then
    sql = "  AND Fecha Between  '" & Format(Me.TextFechaDesde.Text, "yyyymmdd") & "' AND '" & Format(Me.TextFechaHasta.Text, "yyyymmdd") & "'"
Else
    sql = "  AND Fecha Between  " & "'20150101'" & " AND " & "'20280101' "
End If

If Not Me.cmbTipo.Text = "Todos" Then
    
    sql = sql & "  AND  ((IIf([ctacte].[tipo]=1,'FC',IIf([ctacte].[tipo]=2,'ND','NC')))= '" & Me.cmbTipo.Text & "' ) "

End If


If Not Me.cmbestado.Text = "Todos" Then
    If Me.cmbestado.Text = "Autorizado" Then
        sql = sql & "  AND ((Ctacte.cae) Is Not Null)  "
    Else
        sql = sql & "  AND  ((Ctacte.cae) Is Null)  "
    End If
End If



If Not Me.cmbletra.Text = "Todos" Then
    sql = sql & "  AND ((Ctacte.Letra) = '" & Me.cmbletra.Text & "') "
End If






sql = " SELECT Ctacte.id, Ctacte.Fecha, Ctacte.Tipo, Ctacte.Letra, Ctacte.Nrosuc, Ctacte.NroCompbte, Ctacte.Nombre, Ctacte.CondIva, Ctacte.NroCuit, Ctacte.Total, Ctacte.Neto, Ctacte.IVA21, Ctacte.IVA105 , Ctacte.NetoNoGrav, Ctacte.Anulado, Ctacte.flato, Ctacte.Retenibr,  Ctacte.cae, Ctacte.NrocpteFE , Ctacte.FvtoCAE , IIf([ctacte].[tipo]=1,'FC',IIf([ctacte].[tipo]=2,'ND','NC')) AS FFC " & _
      " From Ctacte " & _
      " WHERE ((Ctacte.Tipo)=1 Or (Ctacte.Tipo)=2 Or (Ctacte.Tipo)=3) AND ((Ctacte.Anulado)= 0 ) AND ((Ctacte.flato)=0)   " & _
       IIf(sql <> "", sql, "") & _
      " ORDER BY id , Ctacte.Fecha, Ctacte.Tipo, Ctacte.Letra, Ctacte.Nrosuc, Ctacte.NroCompbte  "






rs.Open sql, conn, adOpenStatic, adLockOptimistic

If (rs.BOF And rs.EOF) = False Then
    
    indice = 1
    
    
    Do While Not rs.EOF
        With Me.Listcompbte
            .ListItems.Add
            .ListItems(indice).SubItems(1) = rs.Fields!Id
            .ListItems(indice).SubItems(2) = rs.Fields!fecha
            .ListItems(indice).SubItems(3) = rs.Fields!FFC & " - " & rs.Fields!letra
            .ListItems(indice).SubItems(4) = rs.Fields!Nrosuc & " - " & rs!NroCompbte
            .ListItems(indice).SubItems(5) = rs.Fields!Nombre
            .ListItems(indice).SubItems(6) = IIf(ISNULL(rs.Fields!CondIVA), "", rs.Fields!CondIVA)
            .ListItems(indice).SubItems(7) = rs.Fields!NroCuit
            .ListItems(indice).SubItems(8) = Format(rs.Fields!total, fmtIMPORTE2)
            .ListItems(indice).SubItems(9) = IIf(ISNULL(rs.Fields!cae), "", rs.Fields!cae)
            .ListItems(indice).SubItems(10) = IIf(ISNULL(rs.Fields!NrocpteFE), "", Format(rs.Fields!NrocpteFE, "00000000"))
            .ListItems(indice).SubItems(11) = IIf(ISNULL(rs.Fields!fvtocae), "", rs.Fields!fvtocae)
            
            '.ListItems(indice).SubItems(12) = IIf(IsNull(rs.Fields!cae), "", rs.Fields!cae)
            '.ListItems(indice).SubItems(13) = IIf(IsNull(rs.Fields!NrocpteFE), "", rs.Fields!IDFE)
        End With
        indice = indice + 1
        rs.MoveNext
    Loop
End If





End Function







Private Sub ConfListcompbte()

    With Me.Listcompbte
        
        '.ListItems.Clear
        
        
        ' El tipo de Listview que queremos es del tipo "reporte"
        .View = lvwReport
        ' Que muestre las líneas de separación entre datos
        .Gridlines = True
        ' Que no se puedan modificar los datos del listview
        .LabelEdit = lvwManual
        ' Añadimos las cabeceras
        .ColumnHeaders.Add , , "", 400
        .ColumnHeaders.Add , , "ID", 0
        .ColumnHeaders.Add , , "Fecha", 1100
        .ColumnHeaders.Add , , "Tipo", 800, lvwColumnLeft
        .ColumnHeaders.Add , , "Nro", 1500, lvwColumnLeft
        .ColumnHeaders.Add , , "Nombre", 2400, lvwColumnLeft
        .ColumnHeaders.Add , , "IVA", 1200, lvwColumnLeft
        .ColumnHeaders.Add , , "CUIT", 1400, lvwColumnLeft
        .ColumnHeaders.Add , , "Importe", 1200, lvwColumnRight
        
        .ColumnHeaders.Add , , "CAE", 1500, lvwColumnLeft
        .ColumnHeaders.Add , , "Nro_FE ", 1200, lvwColumnLeft
        .ColumnHeaders.Add , , "Vto_CAE", 1000, lvwColumnLeft
        .ColumnHeaders.Add , , "", 500, lvwColumnLeft
        .ColumnHeaders.Add , , "", 0, lvwColumnLeft
        
    End With

End Sub












Private Function cargocmb()

cmbTipo.Clear
cmbTipo.AddItem "FC"
cmbTipo.AddItem "NC"
cmbTipo.AddItem "ND"
cmbTipo.AddItem "Todos"
cmbTipo.Text = "Todos"


cmbestado.Clear
cmbestado.AddItem "Autorizado"
cmbestado.AddItem "Sin Autorizar"
cmbestado.AddItem "Todos"
cmbestado.Text = "Todos"


Me.cmbletra.Clear
Me.cmbletra.AddItem "A"
Me.cmbletra.AddItem "B"
Me.cmbletra.AddItem "Todos"
Me.cmbletra.Text = "Todos"





End Function















Private Sub Form_Unload(Cancel As Integer)


    On Error Resume Next
    conn.Close





End Sub

Private Sub TextFechaDesde_KeyPress(KeyAscii As Integer)

KeyAscii = fmtFecha(TextFechaDesde, KeyAscii)




End Sub

Private Sub TextFechaHasta_KeyPress(KeyAscii As Integer)

KeyAscii = fmtFecha(TextFechaHasta, KeyAscii)


End Sub
