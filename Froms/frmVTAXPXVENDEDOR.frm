VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmVTAXPXVENDEDOR 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Informe de ventas y cobranzas"
   ClientHeight    =   7635
   ClientLeft      =   3840
   ClientTop       =   2280
   ClientWidth     =   13215
   Icon            =   "frmVTAXPXVENDEDOR.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7635
   ScaleWidth      =   13215
   Begin VB.CommandButton Command2 
      Caption         =   "Odenar por...."
      Height          =   315
      Left            =   14520
      TabIndex        =   27
      Top             =   2760
      Width           =   1815
   End
   Begin VB.Frame Frame3 
      Height          =   1695
      Left            =   120
      TabIndex        =   9
      Top             =   120
      Width           =   12855
      Begin VB.CheckBox CheckMostrarND 
         Caption         =   "Mostrar Notas de Debito"
         Height          =   255
         Left            =   4200
         TabIndex        =   30
         Top             =   840
         Width           =   2175
      End
      Begin VB.CommandButton Command3 
         Height          =   315
         Left            =   10200
         Picture         =   "frmVTAXPXVENDEDOR.frx":0442
         Style           =   1  'Graphical
         TabIndex        =   28
         Top             =   1200
         Width           =   375
      End
      Begin VB.CommandButton Command1 
         Caption         =   "Odenar por...."
         Height          =   315
         Left            =   10680
         TabIndex        =   24
         Top             =   1200
         Width           =   1455
      End
      Begin VB.CommandButton btnaddcliente 
         Caption         =   "...."
         Height          =   315
         Left            =   7800
         TabIndex        =   15
         Top             =   360
         Width           =   375
      End
      Begin VB.CommandButton btnquitarnombre 
         Height          =   315
         Left            =   8160
         Picture         =   "frmVTAXPXVENDEDOR.frx":09CC
         Style           =   1  'Graphical
         TabIndex        =   14
         Top             =   360
         Width           =   375
      End
      Begin MSComCtl2.DTPicker DTPicker2 
         Height          =   300
         Left            =   960
         TabIndex        =   10
         Top             =   720
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   529
         _Version        =   393216
         Format          =   51249153
         CurrentDate     =   38836
      End
      Begin MSComCtl2.DTPicker DTPicker1 
         Height          =   300
         Left            =   960
         TabIndex        =   11
         Top             =   240
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   529
         _Version        =   393216
         Format          =   51249153
         CurrentDate     =   38836
      End
      Begin VB.Label lblOrdenar 
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   240
         TabIndex        =   25
         Top             =   1200
         Width           =   9975
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Vendedor:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   3000
         TabIndex        =   23
         Top             =   360
         Width           =   1095
      End
      Begin VB.Label lblcodvendedor 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   4200
         TabIndex        =   17
         Top             =   360
         Width           =   615
      End
      Begin VB.Label lblnombvendedor 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   4800
         TabIndex        =   16
         Top             =   360
         Width           =   3015
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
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
         Height          =   240
         Left            =   240
         TabIndex        =   13
         Top             =   240
         Width           =   705
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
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
         Height          =   240
         Left            =   240
         TabIndex        =   12
         Top             =   720
         Width           =   630
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Ordenar por.."
      Height          =   615
      Left            =   13080
      TabIndex        =   5
      Top             =   8520
      Width           =   3015
      Begin VB.ComboBox cmbOrden 
         Height          =   315
         Index           =   2
         Left            =   6600
         Style           =   2  'Dropdown List
         TabIndex        =   8
         Top             =   240
         Width           =   3015
      End
      Begin VB.ComboBox cmbOrden 
         Height          =   315
         Index           =   1
         Left            =   3480
         Style           =   2  'Dropdown List
         TabIndex        =   7
         Top             =   240
         Width           =   3015
      End
      Begin VB.ComboBox cmbOrden 
         Height          =   315
         Index           =   0
         Left            =   360
         Style           =   2  'Dropdown List
         TabIndex        =   6
         Top             =   240
         Width           =   3015
      End
   End
   Begin VB.Frame Frame1 
      Height          =   975
      Left            =   120
      TabIndex        =   0
      Top             =   6600
      Width           =   12855
      Begin VB.CommandButton BtnFacturaver 
         Caption         =   "&Ver factura"
         Height          =   735
         Left            =   7680
         Picture         =   "frmVTAXPXVENDEDOR.frx":0F56
         Style           =   1  'Graphical
         TabIndex        =   29
         ToolTipText     =   "Exporta el listado a un archivo de Excel"
         Top             =   120
         Width           =   855
      End
      Begin VB.CommandButton BtnexpExcel 
         Caption         =   "&Excel"
         Height          =   735
         Left            =   8520
         Picture         =   "frmVTAXPXVENDEDOR.frx":14E0
         Style           =   1  'Graphical
         TabIndex        =   18
         ToolTipText     =   "Exporta el listado a un archivo de Excel"
         Top             =   120
         Width           =   855
      End
      Begin VB.CommandButton btnLimpiar 
         Caption         =   "&Limpiar"
         Height          =   735
         Left            =   10200
         Picture         =   "frmVTAXPXVENDEDOR.frx":1922
         Style           =   1  'Graphical
         TabIndex        =   4
         ToolTipText     =   "Limpia los combos para filtrar datos"
         Top             =   120
         Width           =   855
      End
      Begin VB.CommandButton cmdConsultar 
         Caption         =   "&Consultar"
         Default         =   -1  'True
         Height          =   735
         Left            =   11040
         Picture         =   "frmVTAXPXVENDEDOR.frx":2B70
         Style           =   1  'Graphical
         TabIndex        =   3
         ToolTipText     =   "Realiza la consulta de estado de stock"
         Top             =   120
         Width           =   855
      End
      Begin VB.CommandButton btnImprimir 
         Caption         =   "&Imprimir"
         Height          =   735
         Left            =   9360
         Picture         =   "frmVTAXPXVENDEDOR.frx":3E96
         Style           =   1  'Graphical
         TabIndex        =   2
         ToolTipText     =   "Imprime el Listado de estado de stock mostrado en pantalla"
         Top             =   120
         Width           =   855
      End
      Begin VB.CommandButton btnSalir 
         Cancel          =   -1  'True
         Caption         =   "Salir"
         Height          =   735
         Left            =   11880
         Picture         =   "frmVTAXPXVENDEDOR.frx":42D8
         Style           =   1  'Graphical
         TabIndex        =   1
         ToolTipText     =   "Sale de la consulta de Stock"
         Top             =   120
         Width           =   855
      End
      Begin VB.Label lbltotalNETO 
         AutoSize        =   -1  'True
         Caption         =   "0.00"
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
         Left            =   4920
         TabIndex        =   22
         Top             =   3720
         Visible         =   0   'False
         Width           =   390
      End
      Begin VB.Label Label11 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Saldo total neto:"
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
         Left            =   2040
         TabIndex        =   21
         Top             =   3600
         Visible         =   0   'False
         Width           =   1500
      End
      Begin VB.Label lblcanttotal 
         AutoSize        =   -1  'True
         Caption         =   "0.00"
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
         Left            =   10800
         TabIndex        =   20
         Top             =   3600
         Visible         =   0   'False
         Width           =   390
      End
      Begin VB.Label Label10 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Saldo total:"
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
         Left            =   8160
         TabIndex        =   19
         Top             =   4200
         Visible         =   0   'False
         Width           =   990
      End
   End
   Begin MSComDlg.CommonDialog Controles 
      Left            =   12480
      Top             =   8640
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MSFlexGridLib.MSFlexGrid Grd 
      Height          =   4815
      Left            =   120
      TabIndex        =   26
      Top             =   1800
      Width           =   12840
      _ExtentX        =   22648
      _ExtentY        =   8493
      _Version        =   393216
      FixedCols       =   0
      BackColorBkg    =   16777215
      AllowBigSelection=   0   'False
      AllowUserResizing=   1
   End
End
Attribute VB_Name = "frmVTAXPXVENDEDOR"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim aux As String
Dim sqlord As String


Dim BL As String
Dim BLSTR As String


Dim xordensql As String
Dim conn As New ADODB.Connection

Dim NombreArchivo As String








Private Sub btnaddcliente_Click()

OPIMPRIMIR = "ADDVORLIST"
frmBUS_Vendedores.Show vbModal
OPIMPRIMIR = ""


End Sub

Private Sub BtnexpExcel_Click()





On Error GoTo cancelar


'Controles.Filter = "Archivos de texto (*.txt)|*.txt|texto enriquecido_(*.rtf)|*.rtf|archivos de cllipper5(*.prg)|*.prg| todos los archivos(*.*)|*.* "

Controles.Filter = "Archivos de Excel (*.xls)|*.xls|*.* "
Controles.FilterIndex = 1
Controles.ShowSave
NombreArchivo = Controles.FileName

'If Controles.FilterIndex <> 2 Then
'    Texto.SaveFile NombreArchivo, rtfText
'Else
'If Right(NombreArchivo, 3) <> "rtf" Then
'    NombreArchivo = Left(NombreArchivo, Len(NombreArchivo) - 3) & "rtf"
'End If
'Texto.SaveFile NombreArchivo

'If Exportar_Excel(App.Path & "\libro1.xls", Grd) Then
If Exportar_Excel(NombreArchivo, Grd) Then
    MsgBox " Datos exportados en " & NombreArchivo, vbInformation
End If



cancelar:
Exit Sub




End Sub

Private Sub BtnFacturaver_Click()

FormFac.Show




End Sub

Private Sub BtnImprimir_Click()

'Call Imprimir


Call ImprimirListado



End Sub

Private Sub btnLimpiar_Click()
    
    lblcodvendedor.Caption = ""
    lblnombvendedor.Caption = ""
    Me.lbltotalNETO.Caption = 0
    Me.lblcanttotal.Caption = 0
    Frame3.Enabled = True
    Call ConfGrilla



End Sub

Private Sub btnquitarnombre_Click()

Me.lblcodvendedor.Caption = ""
Me.lblnombvendedor.Caption = ""



End Sub

Private Sub btnSalir_Click()

Unload Me


End Sub

Private Sub cmdConsultar_Click()
    
    'Me.Frame3.Enabled = False
    
    Call ConfGrilla
    Call loadbusVtaXVend
    
    'Call loadbus

End Sub

Private Sub Command1_Click()

frmBUS_ParaOrdenar.Show vbModal

End Sub

Private Sub Command2_Click()

Dim s As Integer

With Me.Grd
    For s = 2 To 11
        .Row = 0
        .Col = s
        MsgBox .ColWidth(s)
    Next s
End With


End Sub

Private Sub Command3_Click()

Me.lblOrdenar.Caption = ""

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
Call ConfGrilla
Call combosorden


'Call levantotipos
'Me.txtcoddesde.Text = ""
'Me.txtcodhasta.Text = ""
'Me.txtdescdesde.Text = ""
'Me.txtdeschasta.Text = ""



Me.lblcanttotal.Caption = 0
Me.lbltotalNETO.Caption = 0



Me.DTPicker1.Value = Date - 40

Me.DTPicker2.Value = Date



    Call PieDeFormulario(Me)
End Sub














Private Sub combosorden()
Dim i As Integer
    For i = 0 To 2
        Me.cmbOrden(i).Clear
        Me.cmbOrden(i).AddItem "Ctacte.Fecha"
        Me.cmbOrden(i).AddItem "Ctacte.NroCompbte"
        Me.cmbOrden(i).AddItem "Ctacte.Nombre"
    Next i
End Sub




Private Sub Form_Unload(Cancel As Integer)

    On Error Resume Next
    conn.Close


End Sub












 

Private Sub loadbus()
        
    
    Dim rs As New ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    Dim sql1 As String
    Dim sql As String
    Dim i0 As Integer
    
    sql = ""
    
    lblcanttotal.Caption = 0
    lbltotalNETO.Caption = 0
    
    
    Dim sumtotal As Double
    Dim sumcancelado As Double
    Dim sumiva As Double
    Dim sumsaldoss As Double
    
    
    
    
    sumtotal = 0
    sumcancelado = 0
    sumiva = 0
    sumsaldoss = 0

    
 If IsNumeric(lblcodvendedor.Caption) Then
    
    sql1 = sql1 & " AND  Ctacte.VendFact = " & Me.lblcodvendedor.Caption
    
    
 End If
    
    
    
If Me.CheckMostrarND.Value = 1 Then
    
    sql = " SELECT Ctacte.Fecha, Ctacte.IDcliente, Ctacte.Codigo, Ctacte.Nombre, Ctacte.Tipo, Ctacte.Letra, Ctacte.Total, Sum(Factxreci.Pagado) AS SumaDePagado, Ctacte.flato, Ctacte.VendFact, Ctacte.Nrosuc, Ctacte.NroCompbte, Vendedor.Nombre, Ctacte.Autorizado, Ctacte.IVA21, Ctacte.[IVA10,5], IIf([ctacte].[flato]=1,[ctacte].[iva21]+[ctacte].[iva10,5 ],IIf([ctacte].[letra]='B',[ctacte].[total]-([ctacte].[total]/1.21),[ctacte].[iva21]+[ctacte].[iva10,5 ])) AS IVAFC  " & _
          " FROM (Ctacte LEFT JOIN Factxreci ON Ctacte.id = Factxreci.Idcompbte) LEFT JOIN Vendedor ON Ctacte.VendFact = Vendedor.Id " & _
          " GROUP BY Ctacte.Fecha, Ctacte.IDcliente, Ctacte.Codigo, Ctacte.Nombre, Ctacte.Tipo, Ctacte.Letra, Ctacte.Total, Ctacte.flato, Ctacte.VendFact, Ctacte.Nrosuc, Ctacte.NroCompbte, Vendedor.Nombre, Ctacte.Autorizado, Ctacte.IVA21, Ctacte.[IVA10,5],  IIf([ctacte].[flato]=1,[ctacte].[iva21]+[ctacte].[iva10,5 ],IIf([ctacte].[letra]='B',[ctacte].[total]-([ctacte].[total]/1.21),[ctacte].[iva21]+[ctacte].[iva10,5 ]))  " & _
          " HAVING (((Ctacte.Fecha) Between #" & Format(Me.DTPicker1.Value, "mm/dd/yyyy") & "#" & " and # " & Format(Me.DTPicker2.Value, "mm/dd/yyyy") & "#  )  AND ((Ctacte.Tipo)=1 Or (Ctacte.Tipo)=2 Or (Ctacte.Tipo)=3) AND ((Ctacte.flato)=0) " & IIf(sql1 <> "", sql1, "") & " AND ((Ctacte.Autorizado)=True)) OR (((Ctacte.Fecha) Between   #" & Format(Me.DTPicker1.Value, "mm/dd/yyyy") & "#" & " and # " & Format(Me.DTPicker2.Value, "mm/dd/yyyy") & "# ) AND ((Ctacte.Tipo)=1 Or (Ctacte.Tipo)=2 Or (Ctacte.Tipo)=3) " & _
          " AND ((Ctacte.flato)=1) " & IIf(sql1 <> "", sql1, "") & ")" & _
            IIf(Me.lblOrdenar.Caption <> "", " order by " & Me.lblOrdenar.Caption, " order by  Ctacte.Fecha ,  Ctacte.flato ,  Ctacte.tipo  , Ctacte.NroCompbte ")

    
Else
    
    sql = " SELECT Ctacte.Fecha, Ctacte.IDcliente, Ctacte.Codigo, Ctacte.Nombre, Ctacte.Tipo, Ctacte.Letra, Ctacte.Total, Sum(Factxreci.Pagado) AS SumaDePagado, Ctacte.flato, Ctacte.VendFact, Ctacte.Nrosuc, Ctacte.NroCompbte, Vendedor.Nombre, Ctacte.Autorizado, Ctacte.IVA21, Ctacte.[IVA10,5], IIf([ctacte].[flato]=1,[ctacte].[iva21]+[ctacte].[iva10,5 ],IIf([ctacte].[letra]='B',[ctacte].[total]-([ctacte].[total]/1.21),[ctacte].[iva21]+[ctacte].[iva10,5 ])) AS IVAFC  " & _
          " FROM (Ctacte LEFT JOIN Factxreci ON Ctacte.id = Factxreci.Idcompbte) LEFT JOIN Vendedor ON Ctacte.VendFact = Vendedor.Id " & _
          " GROUP BY Ctacte.Fecha, Ctacte.IDcliente, Ctacte.Codigo, Ctacte.Nombre, Ctacte.Tipo, Ctacte.Letra, Ctacte.Total, Ctacte.flato, Ctacte.VendFact, Ctacte.Nrosuc, Ctacte.NroCompbte, Vendedor.Nombre, Ctacte.Autorizado, Ctacte.IVA21, Ctacte.[IVA10,5],  IIf([ctacte].[flato]=1,[ctacte].[iva21]+[ctacte].[iva10,5 ],IIf([ctacte].[letra]='B',[ctacte].[total]-([ctacte].[total]/1.21),[ctacte].[iva21]+[ctacte].[iva10,5 ]))  " & _
          " HAVING (((Ctacte.Fecha) Between #" & Format(Me.DTPicker1.Value, "mm/dd/yyyy") & "#" & " and # " & Format(Me.DTPicker2.Value, "mm/dd/yyyy") & "#  )  AND ((Ctacte.Tipo)=1 Or (Ctacte.Tipo)=3) AND ((Ctacte.flato)=0) " & IIf(sql1 <> "", sql1, "") & " AND ((Ctacte.Autorizado)=True)) OR (((Ctacte.Fecha) Between   #" & Format(Me.DTPicker1.Value, "mm/dd/yyyy") & "#" & " and # " & Format(Me.DTPicker2.Value, "mm/dd/yyyy") & "# ) AND ((Ctacte.Tipo)=1  Or (Ctacte.Tipo)=3) " & _
          " AND ((Ctacte.flato)=1) " & IIf(sql1 <> "", sql1, "") & ")" & _
           IIf(Me.lblOrdenar.Caption <> "", " order by " & Me.lblOrdenar.Caption, " order by  Ctacte.Fecha ,  Ctacte.flato ,  Ctacte.tipo  , Ctacte.NroCompbte ")

End If
    
    rs.Open sql, conn, adOpenStatic, adLockOptimistic
    
    'rs.Open sql, conn, adLockOptimistic
    
    If (rs.BOF And rs.EOF) = False Then
        rs.MoveFirst
        Do While Not rs.EOF
            Me.Grd.AddItem ""
            i0 = i0 + 1
            Grd.TextMatrix(Grd.Rows - 1, 1) = "" 'i0
            Grd.TextMatrix(Grd.Rows - 1, 2) = rs.Fields!fecha
            
            If rs.Fields!flato = 1 Then
                Grd.TextMatrix(Grd.Rows - 1, 3) = "PRE"
            Else
                Grd.TextMatrix(Grd.Rows - 1, 3) = IIf(rs.Fields!tipo = 3, "NC", IIf(rs.Fields!tipo = 2, "ND", "FC"))
                Grd.TextMatrix(Grd.Rows - 1, 3) = Grd.TextMatrix(Grd.Rows - 1, 3) & rs.Fields!letra
            End If
            
            Grd.TextMatrix(Grd.Rows - 1, 4) = rs.Fields!NroCompbte
            Grd.TextMatrix(Grd.Rows - 1, 5) = rs.Fields!codigo
            Grd.TextMatrix(Grd.Rows - 1, 6) = rs.Fields("Ctacte.Nombre")
            
            If IsNull(rs.Fields("vendedor.nombre")) = False Then
            
            Grd.TextMatrix(Grd.Rows - 1, 7) = rs.Fields("Vendedor.Nombre")
            
            
            End If
            
            Grd.TextMatrix(Grd.Rows - 1, 8) = Format(IIf(rs.Fields!tipo = 3, rs.Fields!total * -1, rs.Fields!total), fmtIMPORTE2)
            sumtotal = sumtotal + IIf(rs.Fields!tipo = 3, rs.Fields!total * -1, rs.Fields!total)
            
            
            
            
            If IsNumeric(rs.Fields!SumaDePagado) Then
                Grd.TextMatrix(Grd.Rows - 1, 9) = Format(IIf(rs.Fields!tipo = 3, rs.Fields!SumaDePagado * -1, rs.Fields!SumaDePagado), fmtIMPORTE2)
                sumcancelado = sumcancelado + IIf(rs.Fields!tipo = 3, rs.Fields!SumaDePagado * -1, rs.Fields!SumaDePagado)
            Else
                Grd.TextMatrix(Grd.Rows - 1, 9) = Format(0, fmtIMPORTE2)
            End If
            
            
            
            
            
            Grd.TextMatrix(Grd.Rows - 1, 10) = Format(IIf(rs.Fields!tipo = 3, rs.Fields!IVAFC * -1, rs.Fields!IVAFC), fmtIMPORTE2)
            sumiva = sumiva + IIf(rs.Fields!tipo = 3, rs.Fields!IVAFC * -1, rs.Fields!IVAFC)
            
            
            
            
            Grd.TextMatrix(Grd.Rows - 1, 11) = Format(CDbl(Grd.TextMatrix(Grd.Rows - 1, 8)) - CDbl(Grd.TextMatrix(Grd.Rows - 1, 9)), fmtIMPORTE2)
            
            
            
            sumsaldoss = sumsaldoss + CDbl(Grd.TextMatrix(Grd.Rows - 1, 11))
            
            
            
            
            rs.MoveNext
        Loop
    End If
    rs.Close
    
    
    
    Me.Grd.AddItem ""
    
    Grd.TextMatrix(Grd.Rows - 1, 8) = Format(sumtotal, fmtIMPORTE2)
    Grd.TextMatrix(Grd.Rows - 1, 9) = Format(sumcancelado, fmtIMPORTE2)
    Grd.TextMatrix(Grd.Rows - 1, 10) = Format(sumiva, fmtIMPORTE2)
    Grd.TextMatrix(Grd.Rows - 1, 11) = Format(sumsaldoss, fmtIMPORTE2)
    
    
    
    
                
                    

End Sub
































Private Function ConfGrilla()
    Dim s As Integer
    With Me.Grd
        
        '.FixedCols = 0
        '.FixedCols = 1
        
        .CellFontSize = 8
        .Clear
        .Cols = 12
        
        '.FixedCols = 2

        .Rows = 1
        
        .ColWidth(0) = 0
        .ColWidth(1) = 0
        .ColWidth(2) = 1050
        .ColWidth(3) = 550
        .ColWidth(4) = 980
        .ColWidth(5) = 750
        .ColWidth(6) = 3450
        .ColWidth(7) = 1050
        .ColWidth(8) = 1020
        .ColWidth(9) = 1020
        .ColWidth(10) = 1100
        .ColWidth(11) = 1020
        
        .TextMatrix(0, 0) = ""
        .TextMatrix(0, 1) = ""
        .TextMatrix(0, 2) = "Fecha"
        .TextMatrix(0, 3) = "Tipo"
        .TextMatrix(0, 4) = "Nro."
        .TextMatrix(0, 5) = "Cod Cli"
        .TextMatrix(0, 6) = "Cliente"
        .TextMatrix(0, 7) = "Vendedor"
        .TextMatrix(0, 8) = "Total"
        .TextMatrix(0, 9) = "Cancelado"
        .TextMatrix(0, 10) = "IVA"
        .TextMatrix(0, 11) = "Saldo"
        
        '.TextMatrix(0, 12) = ""
        
        
        For s = 2 To 11
            .Row = 0
            .Col = s
            .CellFontBold = True
            .CellBackColor = vbCyan
        
        Next s
        
        
        .ColAlignment(8) = 7
        .ColAlignment(9) = 7
        .ColAlignment(10) = 7
        .ColAlignment(11) = 7
        
        
        
        
        '.MergeCol(2) = True
        '.MergeCol(3) = True
        '.MergeCol(4) = True
        '.MergeCol(5) = True
        
        '.MergeRow(0) = True

        
        
    End With
    
End Function









Private Sub IMPRIMIR()

Dim nDesp As Long
Dim sTemp As String
Dim lPrintHeader As Boolean

Printer.PaperSize = vbPRPSA4
Printer.ScaleMode = vbCentimeters


BL$ = "                                                                                            "



lPrintHeader = True
    
    
For nDesp = 1 To Grd.Rows - 1
    If lPrintHeader Then
        PrintHead
        lPrintHeader = False
    End If
    Printer.FontBold = False
    
    
    
    
    Printer.Font.Bold = False
    Printer.Font.Size = 8
    Printer.Font.Name = "Tahoma"
    
    
    '.TextMatrix(0, 0) = ""
    '.TextMatrix(0, 1) = ""
    '.TextMatrix(0, 2) = "Fecha"
    '.TextMatrix(0, 3) = "IDcliente"
    '.TextMatrix(0, 4) = "Codigo"
    '.TextMatrix(0, 5) = "Cliente"
    '.TextMatrix(0, 6) = "Tipo"
    '.TextMatrix(0, 7) = "Compbte"
    '.TextMatrix(0, 8) = "Neto"
    '.TextMatrix(0, 9) = "Total"
    '.TextMatrix(0, 10) = "Sum. Total"
    '.TextMatrix(0, 11) = ""

    
    
    
    
    sTemp = Grd.TextMatrix(nDesp, 2)     ' Left(Grd.TextMatrix(nDesp, 2), 20)
    Printer.CurrentX = 0.2
    Printer.Print sTemp;
        
        
        
    sTemp = Grd.TextMatrix(nDesp, 4) & " - " & Grd.TextMatrix(nDesp, 5)
    Printer.CurrentX = 2
    Printer.Print sTemp;
        
        
        
        
    sTemp = Grd.TextMatrix(nDesp, 7)
    Printer.CurrentX = 10
    Printer.Print sTemp;
    
    
    'aux = Right("00,000.00", Len(Format(gridDetalle.TextMatrix(nDesp, 6), "#,##0.00")))
    'Printer.CurrentX = 15.5 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
    'Printer.Print Format(gridDetalle.TextMatrix(nDesp, 6), "#,##0.00");

    
    
    
    
    aux = Right("00,000", Len(Format(Grd.TextMatrix(nDesp, 8), "#,##0")))
    Printer.CurrentX = 13 + Printer.TextWidth("00,000") - Printer.TextWidth(aux)
    Printer.Print Format(Grd.TextMatrix(nDesp, 8), "#,##0");

    aux = Right("00,000.00", Len(Format(Grd.TextMatrix(nDesp, 9), "##,##0.00")))
    Printer.CurrentX = 15 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
    Printer.Print Format(Grd.TextMatrix(nDesp, 9), "##,##0.00");
    
    aux = Right("00,000.00", Len(Format(Grd.TextMatrix(nDesp, 10), "##,##0.00")))
    Printer.CurrentX = 18 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
    Printer.Print Format(Grd.TextMatrix(nDesp, 10), "##,##0.00")
    
    
    'Printer.Print sTemp
    'sTemp = Grd.TextMatrix(nDesp, 9)
    'Printer.CurrentX = 17.5
    'Printer.Print sTemp
    
    If (Printer.Height - Printer.CurrentY) <= (4) Then
        Printer.Print
        Printer.Print
        lPrintHeader = True
        Printer.NewPage
    End If
    
Next

Printer.Print

Printer.Line (0.2, Printer.CurrentY + 0.2)-(19, Printer.CurrentY + 0.2)


Printer.CurrentY = Printer.CurrentY + 0.2

Printer.Font.Bold = True
Printer.Font.Size = 8
Printer.Font.Name = "Tahoma"



'sTemp = "Cantidad Total:"
'Printer.CurrentX = 0.2
'Printer.Print sTemp;
'Printer.CurrentX = 3
'Printer.Print Me.lblcant.Caption


'sTemp = "Importe total:"
'Printer.CurrentX = 0.2
'Printer.Print sTemp;
'Printer.CurrentX = 3
'Printer.Print Me.lblimporte.Caption

'sTemp = "Total:"
'Printer.CurrentX = 13
'Printer.Print sTemp;
'Printer.CurrentX = 16
'Printer.Print Me.lblTotal

'Printer.Line (1.5, Printer.CurrentY + 0.2)-(19, Printer.CurrentY + 0.2)
'Printer.CurrentY = Printer.CurrentY + 0.2


Printer.EndDoc
End Sub













Private Sub PrintHead()
Dim sTemp As String

Printer.PaperSize = vbPRPSA4
Printer.ScaleMode = vbCentimeters
Printer.Font.Underline = False

'ENCABEZADO

Printer.Font.Bold = False
Printer.Font.Size = 16
Printer.Font.Name = "Tahoma"

Printer.Font.Size = 12

sTemp = "Consulta de ventas por vendedor"
Printer.CurrentX = 0.2
Printer.Print sTemp

sTemp = "Fecha  " & Date
Printer.CurrentX = 0.2
Printer.Print sTemp
Printer.Print
    



sTemp = "Vendedor: " & Me.lblcodvendedor & " - " & Me.lblnombvendedor
Printer.CurrentX = 0.2
Printer.Print sTemp
Printer.Print



'.TextMatrix(0, 0) = ""
'.TextMatrix(0, 1) = ""
'.TextMatrix(0, 2) = "Fecha"
'.TextMatrix(0, 3) = "IDcliente"
'.TextMatrix(0, 4) = "Codigo"
'.TextMatrix(0, 5) = "Cliente"
'.TextMatrix(0, 6) = "Tipo"
'.TextMatrix(0, 7) = "Compbte"
'.TextMatrix(0, 8) = "Neto"
'.TextMatrix(0, 9) = "Total"
'.TextMatrix(0, 10) = "Sum. Total"
'.TextMatrix(0, 11) = ""




sTemp = "Fecha"
Printer.CurrentX = 0.2
Printer.Print sTemp;
    
sTemp = "Cliente"
Printer.CurrentX = 2
Printer.Print sTemp;
    
    
sTemp = "Comprobante"
Printer.CurrentX = 10
Printer.Print sTemp;
    

sTemp = "Neto"
Printer.CurrentX = 13
Printer.Print sTemp;

sTemp = "Total"
Printer.CurrentX = 15
Printer.Print sTemp;


sTemp = "Suma Total"
Printer.CurrentX = 17
Printer.Print sTemp



Printer.Print
    

End Sub





















Private Sub ImprimirListado()

Dim nDesp As Long
Dim gcol As Long
Dim Printcol As Double

Dim sTemp As String
Dim lPrintHeader As Boolean


Dim aux As String



'If printerpdfsn = False Then
'    printerqueuso = printeractual
'Else
'    printerqueuso = "MagicPDF"
'End If
    
'Dim Prt As Printer
'' Establece la impresora que se utilizará para imprimir
'For Each Prt In Printers
'    If Prt.DeviceName = printerqueuso Then
'        Set Printer = Prt
'    End If
'Next


Printer.Orientation = 1
Printer.PaperSize = vbPRPSA4
Printer.ScaleMode = vbCentimeters


BLSTR = "                                                                                            "

lPrintHeader = True
    
If lPrintHeader Then
    Call PrintHeadMAC
    lPrintHeader = False
End If
    

With Me.Grd
    For nDesp = 1 To .Rows - 1
        
        If lPrintHeader Then
            Call PrintHeadMAC
            lPrintHeader = False
        End If
        
        Printer.FontBold = False
        Printer.Font.Bold = False
        Printer.Font.Size = 8
        Printer.Font.Name = "Tahoma"
        
        
        
        
        
                'aux = Right("00,000.00", Len(Format(gridDetalle.TextMatrix(nDesp, 10), "#,##0.00")))
                'Printer.CurrentX = 17.5 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
                'Printer.Print Format(gridDetalle.TextMatrix(nDesp, 10), "#,##0.00")

        
        If nDesp = .Rows - 1 Then
        
            Printer.Line (0, Printer.CurrentY + 0.2)-(Printer.ScaleWidth, Printer.CurrentY + 0.2)
            Printer.CurrentY = Printer.CurrentY + 0.2
            Printer.Font.Bold = True
        End If
        
        
        
        For gcol = 2 To .Cols - 1
            
            If gcol = 2 Then
                Printer.CurrentX = 0
                Printer.Print .TextMatrix(nDesp, gcol);
                
                'Printer.Print Left$(.TextMatrix(nDesp, gcol) & "" & BL$, 25);
            
            ElseIf gcol = 6 Then
                Printer.CurrentX = Printcol
                Printer.Print Left$(.TextMatrix(nDesp, gcol) & "" & BL$, 25);
            
            
            ElseIf gcol > 7 And gcol < .Cols - 1 Then
            
                
                aux = Right("00,000.00", Len(Format(.TextMatrix(nDesp, gcol), "#,##0.00")))
                Printer.CurrentX = Printcol + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
                Printer.Print Format(.TextMatrix(nDesp, gcol), "#,##0.00");
                
            
            
            ElseIf gcol = .Cols - 1 Then
                
                'Printer.CurrentX = Printcol
                'Printer.Print  .TextMatrix(nDesp, gcol)
                
                aux = Right("00,000.00", Len(Format(.TextMatrix(nDesp, gcol), "#,##0.00")))
                Printer.CurrentX = Printcol + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
                Printer.Print Format(.TextMatrix(nDesp, gcol), "#,##0.00")
                
            
            
            
            
            
            
            Else
                Printer.CurrentX = Printcol
                Printer.Print .TextMatrix(nDesp, gcol);
            End If
            
            Printcol = Printcol + (.ColWidth(gcol) / 620)
        
        Next gcol
        
        Printcol = 0
        
        If (Printer.Height - Printer.CurrentY) <= (16810) Then
            lPrintHeader = True
            Printer.NewPage
        End If
    
    Next nDesp

End With




'Printer.Line (0, Printer.CurrentY + 0.2)-(Printer.ScaleWidth, Printer.CurrentY + 0.2)
'Printer.CurrentY = Printer.CurrentY + 0.2



'Printer.Font.Bold = True
'Printer.Font.Size = 8
'Printer.Font.Name = "Tahoma"



'Printer.CurrentX = 13
'Printer.Print "Neto negocio:";
'Printer.CurrentX = 16
'Printer.Print Me.lblNegocio.Caption


'Printer.CurrentX = 13
'Printer.Print "Neto exterior:";
'Printer.CurrentX = 16
'Printer.Print Me.lblExterior.Caption


'Printer.CurrentX = 13
'Printer.Print "Total:";
'Printer.CurrentX = 16
'Printer.Print Me.lbltotal



'Printer.Line (0, Printer.CurrentY + 0.2)-(Printer.ScaleWidth, Printer.CurrentY + 0.2)
'Printer.CurrentY = Printer.CurrentY + 0.2



Printer.EndDoc



End Sub













Private Sub PrintHeadMAC()


Dim sTitulo As String
    
Dim nDesp As Long
Dim gcol As Long
Dim Printcol As Double


Printer.PaperSize = vbPRPSA4
Printer.ScaleMode = vbCentimeters
Printer.Orientation = 1


Printer.FontName = "MS Sans Serif"
Printer.FontSize = 10
Printer.FontBold = True
    

Dim aux As String


'Printer.PaintPicture Picture1.Picture, 0, Printer.CurrentY, 1700, 700, , , 1500, 1000










Printer.CurrentY = Printer.CurrentY + 0.5

sTitulo = ""

Printer.CurrentX = (Printer.ScaleWidth - Printer.TextWidth(sTitulo)) / 2
Printer.FontUnderline = True
Printer.Print sTitulo;
    
Printer.FontUnderline = False


Printer.CurrentX = 17.5
Printer.Print "Pagina: " & Printer.Page





Printer.Print "Informe de Ventas y cobranzas"
Printer.Print "Fecha desde:  " & Me.DTPicker1.Value & "  " & " Hasta  " & Me.DTPicker2.Value


If lblcodvendedor.Caption <> "" Then
    Printer.CurrentX = 0
    Printer.Print "Vendedor: " & Me.lblcodvendedor.Caption & " - " & Me.lblnombvendedor.Caption
End If





Printer.FontSize = 8
Printer.CurrentY = Printer.CurrentY + 0.4
Printer.Line (0, Printer.CurrentY)-(Printer.ScaleWidth, Printer.CurrentY)

    
Printer.CurrentY = Printer.CurrentY + 0.2

With Me.Grd
    For nDesp = 0 To 0
        Printer.FontBold = False
        Printer.Font.Bold = False
        Printer.Font.Size = 8
        Printer.Font.Name = "Tahoma"
        
        
        
        
        
        
        
        
        
        
        For gcol = 2 To .Cols - 1
            
            If gcol = 2 Then
                Printer.CurrentX = 0
                Printer.Print UCase(.TextMatrix(nDesp, gcol));
                'Printer.Print Left$(.TextMatrix(nDesp, gcol) & "" & BL$, 25);
            
            
            
            ElseIf gcol > 7 And gcol < .Cols - 1 Then
                
                'Printer.CurrentX = Printcol
                'Printer.Print UCase(.TextMatrix(nDesp, gcol))
                
                
                
                aux = Right("00000000", Len(Format(.TextMatrix(nDesp, gcol), "########")))
                Printer.CurrentX = Printcol + Printer.TextWidth("00000000") - Printer.TextWidth(aux)
                Printer.Print Format(.TextMatrix(nDesp, gcol), "########");

            
            
            
            
            ElseIf gcol = .Cols - 1 Then
                
                'Printer.CurrentX = Printcol
                'Printer.Print UCase(.TextMatrix(nDesp, gcol))
                
                
                aux = Right("000000000", Len(Format(.TextMatrix(nDesp, gcol), "#########")))
                Printer.CurrentX = Printcol + Printer.TextWidth("000000000") - Printer.TextWidth(aux)
                Printer.Print Format(.TextMatrix(nDesp, gcol), "#########")

            
            
            
            
            
            Else
                Printer.CurrentX = Printcol
                Printer.Print UCase(.TextMatrix(nDesp, gcol));
            End If
            
            Printcol = Printcol + (.ColWidth(gcol) / 620)
        
        Next gcol
        
        Printcol = 0
    
    Next nDesp
End With

Printer.FontSize = 8
Printer.CurrentY = Printer.CurrentY + 0.2
Printer.Line (0, Printer.CurrentY)-(Printer.ScaleWidth, Printer.CurrentY)

Printer.CurrentY = Printer.CurrentY + 0.2


    
End Sub























Private Function Exportar_Excel(sOutputPath As String, FlexGrid As Object) As Boolean
      
        On Error GoTo Error_Handler
      
        Dim o_Excel     As Object
        Dim o_Libro     As Object
        Dim o_Hoja      As Object
        Dim Fila        As Long
        Dim Columna     As Long
          
        ' -- Crea el objeto Excel, el objeto workBook y el objeto sheet
        Set o_Excel = CreateObject("Excel.Application")
        Set o_Libro = o_Excel.Workbooks.Add
        Set o_Hoja = o_Libro.Worksheets.Add
          
        ' -- Bucle para Exportar los datos
        With FlexGrid
            For Fila = 1 To .Rows - 1
                For Columna = 0 To .Cols - 1
                    
                   
                    
                    o_Excel.Columns(Columna + 1).Select
                    o_Excel.Selection.NumberFormat = "@"
                    
                    o_Hoja.Cells(Fila, Columna + 1).Value = .TextMatrix(Fila, Columna)
                
                
                
                Next
            Next
        End With
        o_Libro.Close True, sOutputPath
        ' -- Cerrar Excel
        o_Excel.Quit
        ' -- Terminar instancias
        Call ReleaseObjects(o_Excel, o_Libro, o_Hoja)
        Exportar_Excel = True
    Exit Function
      
    ' -- Controlador de Errores
Error_Handler:
        ' -- Cierra la hoja y el la aplicación Excel
        If Not o_Libro Is Nothing Then: o_Libro.Close False
        If Not o_Excel Is Nothing Then: o_Excel.Quit
        Call ReleaseObjects(o_Excel, o_Libro, o_Hoja)
        If Err.Number <> 1004 Then MsgBox Err.Description, vbCritical
    End Function
    
    
    ' -------------------------------------------------------------------
    ' \\ -- Eliminar objetos para liberar recursos
    ' -------------------------------------------------------------------
    Private Sub ReleaseObjects(o_Excel As Object, o_Libro As Object, o_Hoja As Object)
        If Not o_Excel Is Nothing Then Set o_Excel = Nothing
        If Not o_Libro Is Nothing Then Set o_Libro = Nothing
        If Not o_Hoja Is Nothing Then Set o_Hoja = Nothing
    End Sub



























Private Sub loadbusVtaXVend()

    On Error GoTo ErrHandler

    Dim rs As ADODB.Recordset
    Dim cmd As ADODB.Command

    Dim i0 As Long

    Dim sumtotal As Double
    Dim sumcancelado As Double
    Dim sumiva As Double
    Dim sumsaldoss As Double

    Dim vVendedor As Variant
    Dim vMostrarND As Integer
    Dim vOrdenar As String

    '----------------------------------------
    ' INICIALIZAR
    '----------------------------------------

    lblcanttotal.Caption = 0
    lbltotalNETO.Caption = 0

    sumtotal = 0
    sumcancelado = 0
    sumiva = 0
    sumsaldoss = 0

    i0 = 0

    '----------------------------------------
    ' VENDEDOR
    '----------------------------------------

    vVendedor = Null

    If IsNumeric(Me.lblcodvendedor.Caption) Then

        vVendedor = CLng(Me.lblcodvendedor.Caption)

    End If

    '----------------------------------------
    ' MOSTRAR NOTAS DE DEBITO
    '----------------------------------------

    vMostrarND = 0

    If Me.CheckMostrarND.Value = 1 Then

        vMostrarND = 1

    End If

    '----------------------------------------
    ' ORDENAMIENTO
    '----------------------------------------

    vOrdenar = "Fecha"

    Select Case UCase$(Trim$(Me.lblOrdenar.Caption))

        Case "CTACTE.NOMBRE", "NOMBRE"
            vOrdenar = "Nombre"

        Case "VENDEDOR.NOMBRE", "VENDEDOR"
            vOrdenar = "Vendedor"

        Case "CTACTE.TOTAL", "TOTAL"
            vOrdenar = "Total"

        Case Else
            vOrdenar = "Fecha"

    End Select

    '----------------------------------------
    ' CONFIGURAR STORED PROCEDURE
    '----------------------------------------

    Set cmd = New ADODB.Command

    Set cmd.ActiveConnection = conn

    cmd.CommandType = adCmdStoredProc

    cmd.CommandText = "dbo.SP_ConsultaComprobantesVendedor"

    cmd.CommandTimeout = 120

    '----------------------------------------
    ' PARAMETROS
    '----------------------------------------

    cmd.Parameters.Append cmd.CreateParameter( _
        "@FechaDesde", adDBDate, adParamInput, , _
        DateValue(Me.DTPicker1.Value))

    cmd.Parameters.Append cmd.CreateParameter( _
        "@FechaHasta", adDBDate, adParamInput, , _
        DateValue(Me.DTPicker2.Value))

    cmd.Parameters.Append cmd.CreateParameter( _
        "@IdVendedor", adInteger, adParamInput, , _
        vVendedor)

    cmd.Parameters.Append cmd.CreateParameter( _
        "@MostrarND", adBoolean, adParamInput, , _
        CBool(vMostrarND))

    cmd.Parameters.Append cmd.CreateParameter( _
        "@Ordenar", adVarChar, adParamInput, 50, _
        vOrdenar)

    '----------------------------------------
    ' EJECUTAR SP
    '----------------------------------------

    Set rs = cmd.Execute

    '----------------------------------------
    ' CARGAR GRILLA
    '----------------------------------------

    Do While Not rs.EOF

        Me.Grd.AddItem ""

        i0 = i0 + 1

        With Me.Grd

            .TextMatrix(.Rows - 1, 1) = ""

            ' FECHA
            .TextMatrix(.Rows - 1, 2) = rs.Fields("Fecha").Value

            ' TIPO DE COMPROBANTE
            If rs.Fields("flato").Value = 1 Then

                .TextMatrix(.Rows - 1, 3) = "PRE"

            Else

                Select Case rs.Fields("Tipo").Value

                    Case 3
                        .TextMatrix(.Rows - 1, 3) = "NC"

                    Case 2
                        .TextMatrix(.Rows - 1, 3) = "ND"

                    Case Else
                        .TextMatrix(.Rows - 1, 3) = "FC"

                End Select

                .TextMatrix(.Rows - 1, 3) = _
                    .TextMatrix(.Rows - 1, 3) & _
                    rs.Fields("Letra").Value

            End If

            ' NUMERO COMPROBANTE
            .TextMatrix(.Rows - 1, 4) = _
                rs.Fields("NroCompbte").Value

            ' CODIGO CLIENTE
            .TextMatrix(.Rows - 1, 5) = _
                rs.Fields("Codigo").Value

            ' NOMBRE CLIENTE
            .TextMatrix(.Rows - 1, 6) = ""

            If Not IsNull(rs.Fields("NombreCliente").Value) Then

                .TextMatrix(.Rows - 1, 6) = _
                    rs.Fields("NombreCliente").Value

            End If

            ' VENDEDOR
            .TextMatrix(.Rows - 1, 7) = ""

            If Not IsNull(rs.Fields("NombreVendedor").Value) Then

                .TextMatrix(.Rows - 1, 7) = _
                    rs.Fields("NombreVendedor").Value

            End If

            ' TOTAL
            .TextMatrix(.Rows - 1, 8) = _
                Format(rs.Fields("TotalNeto").Value, fmtIMPORTE2)

            sumtotal = sumtotal + _
                CDbl(rs.Fields("TotalNeto").Value)

            ' PAGADO
            .TextMatrix(.Rows - 1, 9) = _
                Format(rs.Fields("PagadoNeto").Value, fmtIMPORTE2)

            sumcancelado = sumcancelado + _
                CDbl(rs.Fields("PagadoNeto").Value)

            ' IVA
            .TextMatrix(.Rows - 1, 10) = _
                Format(rs.Fields("IVANeto").Value, fmtIMPORTE2)

            sumiva = sumiva + _
                CDbl(rs.Fields("IVANeto").Value)

            ' SALDO
            .TextMatrix(.Rows - 1, 11) = _
                Format(rs.Fields("Saldo").Value, fmtIMPORTE2)

            sumsaldoss = sumsaldoss + _
                CDbl(rs.Fields("Saldo").Value)

        End With

        rs.MoveNext

    Loop

    '----------------------------------------
    ' TOTALES
    '----------------------------------------

    Me.Grd.AddItem ""

    With Me.Grd

        .TextMatrix(.Rows - 1, 8) = _
            Format(sumtotal, fmtIMPORTE2)

        .TextMatrix(.Rows - 1, 9) = _
            Format(sumcancelado, fmtIMPORTE2)

        .TextMatrix(.Rows - 1, 10) = _
            Format(sumiva, fmtIMPORTE2)

        .TextMatrix(.Rows - 1, 11) = _
            Format(sumsaldoss, fmtIMPORTE2)

    End With

    '----------------------------------------
    ' CERRAR RECORDSET
    '----------------------------------------

    If rs.State = adStateOpen Then
        rs.Close
    End If

    Set rs = Nothing
    Set cmd = Nothing

    Exit Sub

ErrHandler:

    MsgBox "Error en loadbus: " & Err.Description, _
           vbCritical, "Consulta de comprobantes"

    On Error Resume Next

    If Not rs Is Nothing Then
        If rs.State = adStateOpen Then rs.Close
    End If

    Set rs = Nothing
    Set cmd = Nothing

End Sub





