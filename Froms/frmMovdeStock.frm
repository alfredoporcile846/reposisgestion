VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmMovdeStock 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Movimientos de Productos(Stock)"
   ClientHeight    =   8340
   ClientLeft      =   3540
   ClientTop       =   1545
   ClientWidth     =   9945
   ControlBox      =   0   'False
   Icon            =   "frmMovdeStock.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8340
   ScaleWidth      =   9945
   Begin TabDlg.SSTab SSTab1 
      Height          =   6615
      Left            =   0
      TabIndex        =   4
      Top             =   0
      Width           =   9855
      _ExtentX        =   17383
      _ExtentY        =   11668
      _Version        =   393216
      Style           =   1
      Tabs            =   2
      TabHeight       =   520
      TabCaption(0)   =   "Detalles de Movimientos"
      TabPicture(0)   =   "frmMovdeStock.frx":0442
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "MSFlexGrid1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Sinicial"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Frame1"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).ControlCount=   3
      TabCaption(1)   =   "Salidas Totales por Clientes"
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Command2"
      Tab(1).Control(1)=   "MSFlexGrid2"
      Tab(1).ControlCount=   2
      Begin VB.CommandButton Command2 
         Caption         =   "&Excel"
         Height          =   855
         Left            =   -66120
         Picture         =   "frmMovdeStock.frx":045E
         Style           =   1  'Graphical
         TabIndex        =   25
         ToolTipText     =   "Exporta el listado a un archivo de Excel"
         Top             =   480
         Width           =   855
      End
      Begin VB.Frame Frame1 
         Height          =   975
         Left            =   120
         TabIndex        =   6
         Top             =   480
         Width           =   9600
         Begin VB.CommandButton cmdConsultar 
            Caption         =   "&Consultar"
            Default         =   -1  'True
            Height          =   615
            Left            =   8400
            Style           =   1  'Graphical
            TabIndex        =   22
            ToolTipText     =   "Realiza la consulta de estado de stock"
            Top             =   240
            Width           =   1095
         End
         Begin VB.CommandButton Command1 
            Caption         =   "....."
            Height          =   300
            Left            =   7680
            TabIndex        =   8
            Top             =   240
            Width           =   300
         End
         Begin VB.CommandButton btnaddcliente 
            Caption         =   "....."
            Height          =   300
            Left            =   7680
            TabIndex        =   7
            Top             =   600
            Width           =   300
         End
         Begin MSComCtl2.DTPicker DTPicker2 
            Height          =   300
            Left            =   720
            TabIndex        =   9
            Top             =   540
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   529
            _Version        =   393216
            Format          =   42139649
            CurrentDate     =   38836
         End
         Begin MSComCtl2.DTPicker DTPicker1 
            Height          =   300
            Left            =   720
            TabIndex        =   10
            Top             =   180
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   529
            _Version        =   393216
            Format          =   42139649
            CurrentDate     =   38836
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Producto:"
            Height          =   195
            Left            =   2280
            TabIndex        =   20
            Top             =   240
            Width           =   795
         End
         Begin VB.Label Label5 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            Height          =   300
            Left            =   4440
            TabIndex        =   19
            Top             =   240
            Width           =   3255
         End
         Begin VB.Label Label2 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            Height          =   300
            Left            =   3240
            TabIndex        =   18
            Top             =   240
            Width           =   1215
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Hasta"
            Height          =   195
            Left            =   120
            TabIndex        =   17
            Top             =   540
            Width           =   420
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "Desde"
            Height          =   195
            Left            =   120
            TabIndex        =   16
            Top             =   180
            Width           =   465
         End
         Begin VB.Label lblidproducto 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "0"
            Height          =   300
            Left            =   2160
            TabIndex        =   15
            Top             =   0
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label lblbuscodcliente 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            Height          =   300
            Left            =   3240
            TabIndex        =   14
            Top             =   600
            Width           =   1215
         End
         Begin VB.Label lblbusqnombrecliente 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            Height          =   300
            Left            =   4440
            TabIndex        =   13
            Top             =   600
            Width           =   3255
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Cliente:"
            Height          =   195
            Left            =   2280
            TabIndex        =   12
            Top             =   600
            Width           =   795
         End
         Begin VB.Label lblidcliente 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "0"
            Height          =   300
            Left            =   1560
            TabIndex        =   11
            Top             =   600
            Visible         =   0   'False
            Width           =   1095
         End
      End
      Begin VB.CheckBox Sinicial 
         Caption         =   "Ver saldos iniciales "
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   7800
         TabIndex        =   5
         Top             =   1440
         Value           =   1  'Checked
         Width           =   1935
      End
      Begin MSFlexGridLib.MSFlexGrid MSFlexGrid1 
         Height          =   4815
         Left            =   120
         TabIndex        =   21
         Top             =   1680
         Width           =   9600
         _ExtentX        =   16933
         _ExtentY        =   8493
         _Version        =   393216
         FixedCols       =   0
         AllowBigSelection=   0   'False
      End
      Begin MSFlexGridLib.MSFlexGrid MSFlexGrid2 
         Height          =   5295
         Left            =   -74880
         TabIndex        =   23
         Top             =   480
         Width           =   8760
         _ExtentX        =   15452
         _ExtentY        =   9340
         _Version        =   393216
         FixedCols       =   0
         AllowBigSelection=   0   'False
      End
   End
   Begin VB.Frame Frame2 
      Height          =   1095
      Left            =   0
      TabIndex        =   0
      Top             =   6600
      Width           =   9855
      Begin VB.CommandButton BtnexpExcel 
         Caption         =   "&Excel"
         Height          =   855
         Left            =   6000
         Picture         =   "frmMovdeStock.frx":08A0
         Style           =   1  'Graphical
         TabIndex        =   24
         ToolTipText     =   "Exporta el listado a un archivo de Excel"
         Top             =   120
         Width           =   855
      End
      Begin VB.CommandButton btnSalir 
         Caption         =   "Salir"
         Height          =   855
         Left            =   8880
         Picture         =   "frmMovdeStock.frx":0CE2
         Style           =   1  'Graphical
         TabIndex        =   3
         ToolTipText     =   "Sale de la consulta de Stock"
         Top             =   120
         Width           =   855
      End
      Begin VB.CommandButton btnImprimir 
         Caption         =   "&Imprimir"
         Height          =   855
         Left            =   6960
         Picture         =   "frmMovdeStock.frx":1124
         Style           =   1  'Graphical
         TabIndex        =   2
         ToolTipText     =   "Imprime el Listado de estado de stock mostrado en pantalla"
         Top             =   120
         Width           =   855
      End
      Begin VB.CommandButton btnLimpiar 
         Caption         =   "&Limpiar"
         Height          =   855
         Left            =   7920
         Picture         =   "frmMovdeStock.frx":19EE
         Style           =   1  'Graphical
         TabIndex        =   1
         ToolTipText     =   "Limpia los combos para filtrar datos"
         Top             =   120
         Width           =   855
      End
      Begin MSComDlg.CommonDialog Controles 
         Left            =   1320
         Top             =   360
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
      End
   End
End
Attribute VB_Name = "frmMovdeStock"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim conn As New ADODB.Connection
Dim a As Double

Dim NombreArchivo As String





Private Sub btnaddcliente_Click()


OPIMPRIMIR = "ADDAMOVSTOCK"
frmBUSCLIENTES.Show vbModal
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
If Exportar_Excel(NombreArchivo, MSFlexGrid1) Then
    MsgBox " Datos exportados en " & NombreArchivo, vbInformation
End If



cancelar:
Exit Sub



End Sub

Private Sub btnImprimir_Click()

Call Imprimir

End Sub

Private Sub btnLimpiar_Click()

Me.DTPicker1.Value = Date - 20
Me.DTPicker2.Value = Date
Call InitGrid

Label2.Caption = ""
Label5.Caption = ""
Me.lblidproducto.Caption = 0



Me.lblbuscodcliente.Caption = ""
Me.lblbusqnombrecliente.Caption = ""
Me.lblidcliente.Caption = 0


End Sub

Private Sub btnsalir_Click()

OPIMPRIMIR = ""
Unload Me


End Sub



Private Sub cmdConsultar_Click()


If Me.Label2.Caption <> "" Then
    Call FillGrid
    Call IntFillGridtotalXcliente
End If

End Sub





Private Sub Command1_Click()







OPIMPRIMIR = "MVPRODUCTOS"
frmBUSPRODUCTOS.Show vbModal
OPIMPRIMIR = ""



'ARTCARG = "MOVIMIENTOSTOCK"
'frmbusquedarep.Show vbModal
'nvar = "MovStock"
'frmBusqArt.Show vbModal

End Sub





Private Sub Command2_Click()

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
If Exportar_Excel(NombreArchivo, MSFlexGrid2) Then
    MsgBox " Datos exportados en " & NombreArchivo, vbInformation
End If



cancelar:
Exit Sub


End Sub

Private Sub Form_Load()




    'If OPIMPRIMIR = "MOVIMIENTODEPOSITO" Then
    '    Me.Caption = "Movimientos de Articulos en Deposito(Stock)"
    'ElseIf OPIMPRIMIR = "MOVIMIENTONEGOCIO" Then
    '    Me.Caption = "Movimientos de Articulos en Negocio(Stock)"
    'End If
    'Me.Caption = "Movimientos de Articulos en Negocio(Stock)"




    If Principal.lblFlato.BorderStyle = 0 Then
        Me.BackColor = &H8000000F
        conn.ConnectionString = Connect
    Else
        Me.BackColor = &H80&
        conn.ConnectionString = ConnectPRUEBA
    End If
    conn.Open






'Set Db = OpenDatabase(GetPathMDB())
'Set rsArt = Db.OpenRecordset("SELECT * FROM Articulos ORDER BY Des", dbOpenDynaset)
'Set rsstock2 = Db.OpenRecordset("SELECT * FROM Stock", dbOpenDynaset)
'Auxiliar
    


Call CenterWin(Me)
Me.DTPicker1.Value = Date - 20
Me.DTPicker2.Value = Date
Call InitGrid
Call InitGridtotalxcliente



    Call PieDeFormulario(Me)
End Sub





Private Sub FillGrid()
    
    Dim tipodes As String
    
    
    Dim Rs As New ADODB.Recordset
    Set Rs = New ADODB.Recordset
    
    
    Dim Sql11 As String
    
    Dim filas As Integer
    Dim Saldodebe As Double
    Dim Saldohaber As Double
    Dim Saldodebehaber As Double
    Dim Fecha As String
    
    Call InitGrid
    
    
    
  Sql11 = " SELECT Stock.Id, Stock.Idcomprobante, Stock.Fecha, Stock.Tipo, Stock.NroCpbte, Stock.ClienteID, Stock.CodCli, Stock.Cliente, Stock.CodArt, Stock.IdArticulo, Stock.Descripcion, Stock.Talle, Stock.Cantidad, Stock.EoS, Stock.ELIMINADO, Stock.flato, Stock.TPrendStock, Stock.DesTPrend, Stock.Ubicacion, Stock.Observaciones, Stock.Lote, Stock.Partida, Stock.UnidadVta, Stock.Anulado, Stock.CodBarras " & _
          " From stock " & _
          " Where stock.IdArticulo = " & lblidproducto.Caption & "  And  stock.Anulado = False " & IIf(Me.lblbuscodcliente.Caption = "", "", " And stock.ClienteID = " & Me.lblidcliente.Caption) & _
          " ORDER BY Stock.Fecha "

    
    Rs.Open Sql11, conn, adLockOptimistic
    
    If (Rs.BOF And Rs.EOF) = False Then
        Rs.MoveFirst
        With MSFlexGrid1
            Saldodebe = 0
            Saldohaber = 0
            Saldodebehaber = 0
'********************************************************** aca calcula el saldo anterior cuando es requerido
            If Sinicial.Value = 1 Then
                Rs.MoveFirst
                While Not Rs.EOF
                    If Rs("Fecha") < DTPicker1.Value Then
                        If Rs("EoS") = "E" Then
                            Saldodebe = Saldodebe + Rs("Cantidad").Value
                        ElseIf Rs("EoS") = "S" Then
                            Saldohaber = Saldohaber + Rs("Cantidad").Value
                        End If
                    End If
                    Rs.MoveNext
                Wend
                .Rows = 2
                .TextMatrix(1, 2) = "Saldo ant."
                .TextMatrix(1, 3) = Format(Saldodebe, "#,##0")
                .TextMatrix(1, 4) = Format(Saldohaber, "#,##0")
                Saldodebehaber = Saldodebe - Saldohaber
                .TextMatrix(1, 5) = Format(Saldodebehaber, "#,##0")
            End If

'**************************************************************************aca calcula el saldo anterior cuando es requerido
                filas = 2
                Rs.MoveFirst
                While Not Rs.EOF
                    If .Rows <= filas Then
                        .Rows = .Rows + 1000
                        DoEvents
                    End If
                    Fecha = Rs("Fecha")
                    If CVDate(Fecha) >= DTPicker1.Value And CVDate(Fecha) <= DTPicker2.Value Then
                        If Rs("EoS") = "E" Then
                            .TextMatrix(filas, 3) = Format(Rs("Cantidad").Value, "#,##0")
                            Saldodebe = Saldodebe + Rs("Cantidad").Value
                        ElseIf Rs("EoS") = "S" Then
                            .TextMatrix(filas, 4) = Format(Rs("Cantidad").Value, "#,##0")
                            Saldohaber = Saldohaber + Rs("Cantidad").Value
                        End If
                        .TextMatrix(filas, 1) = Fecha
                        
                        
                        
                        'Global Const TIPO_ING_PROD = 30
                        'Global Const TIPO_SAL_PROD = 31
                        'Global Const TIPO_INVENTARIO_PROD = 33
                        
                        'Global Const COMPRAS = 40
                        
                        'TIPO_INVENTARIO_PROD
                        
                        
                        
                        If Rs("Tipo").Value = 33 Then
                            tipodes = "Inventario de Stock"
                        ElseIf Rs("Tipo").Value = 1 Then
                            tipodes = "Venta"
                        ElseIf Rs("Tipo").Value = 40 Then
                            tipodes = "Compras"
                        End If
                        
                        .TextMatrix(filas, 2) = " " & Rs("NroCpbte").Value & "   -" & Rs.Fields("CodCli").Value & " " & Rs.Fields("Cliente").Value & " - " & IIf(IsNull(Rs("Observaciones").Value) = False, Rs("Observaciones").Value, "")
                        
                        Saldodebehaber = Saldodebe - Saldohaber
                        .TextMatrix(filas, 5) = Format(Saldodebehaber, "#,##0")
                        filas = filas + 1
    
                    End If
                    Rs.MoveNext
                Wend
                .Rows = filas
        End With
    
    
    
    
    ' aca va el contador de totales
    
    
    'S = 0
    'For S = 1 To Grd.Rows - 1
    '    If S = 1 And Sinicial.Value = 1 Then
    '        lbltotalhaber.Caption = IIf(Not Grd.TextMatrix(S, 3) = "", CDbl(lbltotalhaber.Caption) + CDbl(Grd.TextMatrix(S, 3)), 0)
    '        lbltotaldebe.Caption = IIf(Not Grd.TextMatrix(S, 2) = "", CDbl(lbltotaldebe.Caption) + CDbl(Grd.TextMatrix(S, 2)), 0)
    '    ElseIf S > 1 Then
    '
    ''       If Grd.TextMatrix(S, 3) = "" Then
    '            'lbltotalhaber.Caption = CDbl(lbltotalhaber.Caption) + IIf(Grd.TextMatrix(S, 4) = "", 0, CDbl(Grd.TextMatrix(S, 4)))
    '            lbltotalhaber.Caption = CDbl(lbltotalhaber.Caption) + CDbl(Grd.TextMatrix(S, 4))
    '        Else
    '            lbltotaldebe.Caption = CDbl(lbltotaldebe.Caption) + CDbl(Grd.TextMatrix(S, 3))
    '        End If
    '
    '    End If
    'Next
    
    'If Not Grd.TextMatrix(Grd.Rows - 1, 5) = "" Then
    '    lbltotalcuentas.Caption = CDbl(Grd.TextMatrix(Grd.Rows - 1, 5))
    'End If
    'lbltotalcuentas.Caption = Format(lbltotalcuentas.Caption, "#,##0.00")
    'lbltotalhaber.Caption = Format(lbltotalhaber.Caption, "#,##0.00")
    'lbltotaldebe.Caption = Format(lbltotaldebe.Caption, "#,##0.00")

    
    Else
     'MsgBox "La cuenta no pertenece al Activo,Pasivo,Ganancia o Perdida"
    Exit Sub
End If

Rs.Close

End Sub



Private Sub InitGrid()
    With MSFlexGrid1
        .Clear
        
        .Font.Bold = False
        
        .Cols = 6
        .Rows = 1
    
        .ColWidth(0) = 50
        .ColWidth(1) = 1200
        .ColWidth(2) = 4000
        .ColWidth(3) = 1000
        .ColWidth(4) = 1100
        .ColWidth(5) = 1200

        .TextMatrix(0, 1) = "Fecha"
        .TextMatrix(0, 2) = "Detalle"
        .TextMatrix(0, 3) = "Entradas"
        .TextMatrix(0, 4) = "Salidas"
        .TextMatrix(0, 5) = "Total"
        
    End With

End Sub







































Private Sub Imprimir()

Dim nDesp As Long
Dim sTemp As String
Dim lPrintHeader As Boolean

Printer.PaperSize = vbPRPSA4
Printer.ScaleMode = vbCentimeters

'BL$ = "                                                                                            "

lPrintHeader = True
    
    
    
'Me.MSFlexGrid1
    
For nDesp = 1 To MSFlexGrid1.Rows - 1
    If lPrintHeader Then
        PrintHead
        lPrintHeader = False
    End If
    Printer.FontBold = False
    
    ' .TextMatrix(0, 1) = "Fecha" x4
    ' .TextMatrix(0, 2) = "Detalle" x 12
    ' .TextMatrix(0, 3) = "Entradas" x15
    ' .TextMatrix(0, 4) = "Salidas" x17
    ' .TextMatrix(0, 5) = "Total" x19

    Printer.Font.Bold = False
    Printer.Font.Size = 8
    Printer.Font.Name = "Tahoma"

    
    sTemp = Right(MSFlexGrid1.TextMatrix(nDesp, 1), 25)
    Printer.CurrentX = 4 - Printer.TextWidth(sTemp)
    Printer.Print sTemp;
        
        
        
    sTemp = Left(MSFlexGrid1.TextMatrix(nDesp, 2), 50)
    Printer.CurrentX = 12 - Printer.TextWidth(sTemp)
    Printer.Print sTemp;
        
    
    sTemp = MSFlexGrid1.TextMatrix(nDesp, 3)
    Printer.CurrentX = 15 - Printer.TextWidth(sTemp)
    Printer.Print sTemp;
        
    sTemp = MSFlexGrid1.TextMatrix(nDesp, 4)
    Printer.CurrentX = 17 - Printer.TextWidth(sTemp)
    Printer.Print sTemp;
        
           
    sTemp = MSFlexGrid1.TextMatrix(nDesp, 5)
    Printer.CurrentX = 19 - Printer.TextWidth(sTemp)
    Printer.Print sTemp
            
    
    
    
    
    If (Printer.Height - Printer.CurrentY) <= (4) Then
        Printer.Print
        Printer.Print
        lPrintHeader = True
        Printer.NewPage
    End If
    
Next nDesp
Printer.Print

Printer.Line (1.5, Printer.CurrentY + 0.2)-(19, Printer.CurrentY + 0.2)
Printer.CurrentY = Printer.CurrentY + 0.2

'Printer.Font.Bold = True
'Printer.Font.Size = 10
'Printer.Font.Name = "Tahoma"

'sTemp = "Neto negocio:"
'Printer.CurrentX = 13
'Printer.Print sTemp;
'Printer.CurrentX = 16
'Printer.Print Me.lblNegocio.Caption

'sTemp = "Neto exterior:"
'Printer.CurrentX = 13
'Printer.Print sTemp;
'Printer.CurrentX = 16
'Printer.Print Me.lblExterior.Caption

'sTemp = "Total:"
'Printer.CurrentX = 13
'Printer.Print sTemp;
'Printer.CurrentX = 16
'Printer.Print Me.lblTotal

Printer.Line (1.5, Printer.CurrentY + 0.2)-(19, Printer.CurrentY + 0.2)
Printer.CurrentY = Printer.CurrentY + 0.2


Printer.EndDoc
End Sub







Private Sub PrintHead()
Dim sTemp As String

'Printer.Orientation = 2

Printer.PaperSize = vbPRPSA4
Printer.ScaleMode = vbCentimeters
Printer.Font.Underline = False

'ENCABEZADO

Printer.Font.Bold = False
Printer.Font.Size = 16
Printer.Font.Name = "Tahoma"

Printer.CurrentY = 0.5
Printer.CurrentX = 8


'Printer.FontBold = True
sTemp = ""
Printer.Print sTemp
    
Printer.Print


Printer.Font.Size = 12

sTemp = "Movimientos de Stock"
Printer.CurrentX = 1
Printer.Print sTemp

sTemp = "Fecha desde  " & Me.DTPicker1.Value & "  " & "Hasta " & "  " & Me.DTPicker2.Value
Printer.CurrentX = 1
Printer.Print sTemp
Printer.Print
    

        


       ' .TextMatrix(0, 1) = "Fecha" x4
       ' .TextMatrix(0, 2) = "Detalle" x 12
       ' .TextMatrix(0, 3) = "Entradas" x15
       ' .TextMatrix(0, 4) = "Salidas" x17
       ' .TextMatrix(0, 5) = "Total" x19





sTemp = Label2.Caption & "  -  " & Label5.Caption
Printer.CurrentX = 1
Printer.Print sTemp
Printer.Print






sTemp = "Fecha "
Printer.CurrentX = 4 - (Printer.TextWidth(sTemp) * 2)
Printer.Print sTemp;
    
sTemp = "Detalle"
Printer.CurrentX = 10 '- Printer.TextWidth(sTemp)
Printer.Print sTemp;
    
    
sTemp = "Entradas"
Printer.CurrentX = 15 - Printer.TextWidth(sTemp)
Printer.Print sTemp;
    

sTemp = "Salidas"
Printer.CurrentX = 17 - Printer.TextWidth(sTemp)
Printer.Print sTemp;

sTemp = "Total"
Printer.CurrentX = 19 - Printer.TextWidth(sTemp)
Printer.Print sTemp;



'sTemp = "Descripcion"
'Printer.CurrentX = 19 - (Printer.TextWidth(sTemp) * 2)
'Printer.Print sTemp;
    
'sTemp = "Stock"
'Printer.CurrentX = 20 - Printer.TextWidth(sTemp)
'Printer.Print sTemp
    
    
Printer.Print
    

End Sub




Private Sub Form_Unload(Cancel As Integer)
    On Error Resume Next
    conn.Close


End Sub











Public Function CLIENTEBUSQMOVSTOCK(nrocliente As Long)
    Dim sql As String
    Dim Rs As New ADODB.Recordset
    Set Rs = New ADODB.Recordset
    
    'rs.Open sql, Conn, adLockOptimistic
    'rs.Close
    
    sql = " SELECT  *  From Clientes WHERE  Clientes.id = " & nrocliente
    Rs.Open sql, conn, adLockOptimistic
    
    If (Rs.BOF And Rs.EOF) = False Then
        If Not IsNull(Rs.Fields("RazonSoc").Value) Then
            Me.lblidcliente.Caption = Rs.Fields("id").Value
            Me.lblbuscodcliente.Caption = Rs.Fields("CodCli").Value
            Me.lblbusqnombrecliente.Caption = Rs.Fields("RazonSoc").Value
        End If
    End If
    Rs.Close
End Function














Private Sub FillGridtotalesporcliente()
    
    Dim tipodes As String
    
    
    Dim Rs As New ADODB.Recordset
    Set Rs = New ADODB.Recordset
    
    
    Dim Sql11 As String
    
    Dim filas As Integer
    Dim Saldodebe As Double
    Dim Saldohaber As Double
    Dim Saldodebehaber As Double
    Dim Fecha As String
    
    
    Call InitGrid
    
    
    
  Sql11 = " SELECT Stock.Id, Stock.Idcomprobante, Stock.Fecha, Stock.Tipo, Stock.NroCpbte, Stock.ClienteID, Stock.CodCli, Stock.Cliente, Stock.CodArt, Stock.IdArticulo, Stock.Descripcion, Stock.Talle, Stock.Cantidad, Stock.EoS, Stock.ELIMINADO, Stock.flato, Stock.TPrendStock, Stock.DesTPrend, Stock.Ubicacion, Stock.Observaciones, Stock.Lote, Stock.Partida, Stock.UnidadVta, Stock.Anulado, Stock.CodBarras " & _
          " From stock " & _
          " Where stock.IdArticulo = " & lblidproducto.Caption & "  And  stock.Anulado = False " & IIf(Me.lblbuscodcliente.Caption = "", "", " And stock.ClienteID = " & Me.lblidcliente.Caption) & _
          " ORDER BY Stock.Fecha "

    
    Rs.Open Sql11, conn, adLockOptimistic
    
    If (Rs.BOF And Rs.EOF) = False Then
        Rs.MoveFirst
        With MSFlexGrid1
            Saldodebe = 0
            Saldohaber = 0
            Saldodebehaber = 0
'********************************************************** aca calcula el saldo anterior cuando es requerido
            If Sinicial.Value = 1 Then
                Rs.MoveFirst
                While Not Rs.EOF
                    If Rs("Fecha") < DTPicker1.Value Then
                        If Rs("EoS") = "E" Then
                            Saldodebe = Saldodebe + Rs("Cantidad").Value
                        ElseIf Rs("EoS") = "S" Then
                            Saldohaber = Saldohaber + Rs("Cantidad").Value
                        End If
                    End If
                    Rs.MoveNext
                Wend
                .Rows = 2
                .TextMatrix(1, 2) = "Saldo ant."
                .TextMatrix(1, 3) = Format(Saldodebe, "#,##0")
                .TextMatrix(1, 4) = Format(Saldohaber, "#,##0")
                Saldodebehaber = Saldodebe - Saldohaber
                .TextMatrix(1, 5) = Format(Saldodebehaber, "#,##0")
            End If

'**************************************************************************aca calcula el saldo anterior cuando es requerido
                filas = 2
                Rs.MoveFirst
                While Not Rs.EOF
                    If .Rows <= filas Then
                        .Rows = .Rows + 1000
                        DoEvents
                    End If
                    Fecha = Rs("Fecha")
                    If CVDate(Fecha) >= DTPicker1.Value And CVDate(Fecha) <= DTPicker2.Value Then
                        If Rs("EoS") = "E" Then
                            .TextMatrix(filas, 3) = Format(Rs("Cantidad").Value, "#,##0")
                            Saldodebe = Saldodebe + Rs("Cantidad").Value
                        ElseIf Rs("EoS") = "S" Then
                            .TextMatrix(filas, 4) = Format(Rs("Cantidad").Value, "#,##0")
                            Saldohaber = Saldohaber + Rs("Cantidad").Value
                        End If
                        .TextMatrix(filas, 1) = Fecha
                        
                        
                        
                        'Global Const TIPO_ING_PROD = 30
                        'Global Const TIPO_SAL_PROD = 31
                        'Global Const TIPO_INVENTARIO_PROD = 33
                        
                        'Global Const COMPRAS = 40
                        
                        'TIPO_INVENTARIO_PROD
                        
                        
                        
                        If Rs("Tipo").Value = 33 Then
                            tipodes = "Inventario de Stock"
                        ElseIf Rs("Tipo").Value = 1 Then
                            tipodes = "Venta"
                        ElseIf Rs("Tipo").Value = 40 Then
                            tipodes = "Compras"
                        End If
                        
                        .TextMatrix(filas, 2) = " " & Rs("NroCpbte").Value & "   -" & Rs.Fields("CodCli").Value & " " & Rs.Fields("Cliente").Value & " - " & IIf(IsNull(Rs("Observaciones").Value) = False, Rs("Observaciones").Value, "")
                        
                        Saldodebehaber = Saldodebe - Saldohaber
                        .TextMatrix(filas, 5) = Format(Saldodebehaber, "#,##0")
                        filas = filas + 1
    
                    End If
                    Rs.MoveNext
                Wend
                .Rows = filas
        End With
    
    
    
    
    ' aca va el contador de totales
    
    
    'S = 0
    'For S = 1 To Grd.Rows - 1
    '    If S = 1 And Sinicial.Value = 1 Then
    '        lbltotalhaber.Caption = IIf(Not Grd.TextMatrix(S, 3) = "", CDbl(lbltotalhaber.Caption) + CDbl(Grd.TextMatrix(S, 3)), 0)
    '        lbltotaldebe.Caption = IIf(Not Grd.TextMatrix(S, 2) = "", CDbl(lbltotaldebe.Caption) + CDbl(Grd.TextMatrix(S, 2)), 0)
    '    ElseIf S > 1 Then
    '
    ''       If Grd.TextMatrix(S, 3) = "" Then
    '            'lbltotalhaber.Caption = CDbl(lbltotalhaber.Caption) + IIf(Grd.TextMatrix(S, 4) = "", 0, CDbl(Grd.TextMatrix(S, 4)))
    '            lbltotalhaber.Caption = CDbl(lbltotalhaber.Caption) + CDbl(Grd.TextMatrix(S, 4))
    '        Else
    '            lbltotaldebe.Caption = CDbl(lbltotaldebe.Caption) + CDbl(Grd.TextMatrix(S, 3))
    '        End If
    '
    '    End If
    'Next
    
    'If Not Grd.TextMatrix(Grd.Rows - 1, 5) = "" Then
    '    lbltotalcuentas.Caption = CDbl(Grd.TextMatrix(Grd.Rows - 1, 5))
    'End If
    'lbltotalcuentas.Caption = Format(lbltotalcuentas.Caption, "#,##0.00")
    'lbltotalhaber.Caption = Format(lbltotalhaber.Caption, "#,##0.00")
    'lbltotaldebe.Caption = Format(lbltotaldebe.Caption, "#,##0.00")

    
    Else
     'MsgBox "La cuenta no pertenece al Activo,Pasivo,Ganancia o Perdida"
    Exit Sub
End If

Rs.Close

End Sub










Private Sub InitGridtotalxcliente()
    With MSFlexGrid2
        .Clear
        
        .Font.Bold = False
        
        .Cols = 6
        .Rows = 1
    
        .ColWidth(0) = 50
        .ColWidth(1) = 0
        .ColWidth(2) = 4000
        .ColWidth(3) = 1000
        .ColWidth(4) = 0
        .ColWidth(5) = 1200

        .TextMatrix(0, 1) = "Fecha"
        .TextMatrix(0, 2) = "Detalle"
        .TextMatrix(0, 3) = ""
        .TextMatrix(0, 4) = "Salidas"
        .TextMatrix(0, 5) = "Total"
        
    End With

End Sub





Private Sub IntFillGridtotalXcliente()
    
    
    
    
    Dim Rs As New ADODB.Recordset
    Set Rs = New ADODB.Recordset
    
    Dim filas As Long
    
    Dim Sql11 As String
    Call InitGridtotalxcliente
    
    Sql11 = " SELECT stock.ClienteID, stock.CodCli, stock.Cliente, stock.IdArticulo, Sum(stock.Cantidad) AS SumaDeCantidad, stock.Anulado " & _
          " From stock " & _
          " WHERE  stock.EoS= 'S' AND  (stock.Fecha   Between #" & Format(Me.DTPicker1.Value, "mm/dd/yyyy") & "#" & " and # " & Format(Me.DTPicker2.Value, "mm/dd/yyyy") & "#) " & _
          " GROUP BY stock.ClienteID, stock.CodCli, stock.Cliente, stock.IdArticulo, stock.Anulado " & _
          " HAVING (((stock.IdArticulo)= " & Me.lblidproducto.Caption & " ) AND ((stock.Anulado)=False)) " & _
          " ORDER BY Sum(stock.Cantidad) DESC"

    
    
    Rs.Open Sql11, conn, adLockOptimistic
    
    If (Rs.BOF And Rs.EOF) = False Then
        Rs.MoveFirst
        With MSFlexGrid2
            filas = 1
            Rs.MoveFirst
            While Not Rs.EOF
                If .Rows <= filas Then
                    .Rows = .Rows + 1000
                    DoEvents
                End If
                .TextMatrix(filas, 2) = "   -" & Rs.Fields("CodCli").Value & " " & Rs.Fields("Cliente").Value & " - "
                .TextMatrix(filas, 5) = Format(Rs.Fields("SumaDeCantidad").Value, "#,##0")
                filas = filas + 1
                Rs.MoveNext
            Wend
            .Rows = filas
        End With
    End If
    Rs.Close
    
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










