VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmBUSPRODUCTOS 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Busqueda de Productos"
   ClientHeight    =   7860
   ClientLeft      =   1440
   ClientTop       =   2775
   ClientWidth     =   12465
   Icon            =   "frmBUSPRODUCTOS.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7860
   ScaleWidth      =   12465
   Begin VB.Frame Frame2 
      Height          =   1575
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   12255
      Begin VB.ComboBox cmbSubTipo 
         Height          =   315
         Left            =   2760
         Style           =   2  'Dropdown List
         TabIndex        =   16
         Top             =   1200
         Width           =   2175
      End
      Begin VB.CommandButton btnbusqaddmedico 
         Caption         =   "...."
         Height          =   285
         Left            =   5400
         TabIndex        =   13
         Top             =   480
         Width           =   375
      End
      Begin VB.CommandButton btnbusqquitarmedico 
         Height          =   285
         Left            =   5760
         Picture         =   "frmBUSPRODUCTOS.frx":0442
         Style           =   1  'Graphical
         TabIndex        =   12
         Top             =   480
         Width           =   375
      End
      Begin VB.CommandButton Btnsalir 
         Cancel          =   -1  'True
         Caption         =   "&Salir"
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
         Left            =   11040
         Picture         =   "frmBUSPRODUCTOS.frx":09CC
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   120
         Width           =   1095
      End
      Begin VB.CommandButton btnBuscar 
         Caption         =   "Buscar"
         Default         =   -1  'True
         Height          =   825
         Left            =   9360
         Picture         =   "frmBUSPRODUCTOS.frx":0CD6
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   120
         Width           =   780
      End
      Begin VB.CommandButton Command1 
         Height          =   825
         Left            =   10200
         Picture         =   "frmBUSPRODUCTOS.frx":1260
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   120
         Width           =   780
      End
      Begin VB.ComboBox CmbBUSTIPOS 
         Height          =   315
         Left            =   120
         Style           =   2  'Dropdown List
         TabIndex        =   6
         Top             =   1200
         Width           =   2535
      End
      Begin VB.TextBox txtBusdescripcion 
         Height          =   285
         Left            =   6840
         TabIndex        =   2
         Top             =   1200
         Width           =   3735
      End
      Begin VB.TextBox txtbuscodigo 
         Height          =   285
         Left            =   5040
         TabIndex        =   1
         Top             =   1200
         Width           =   1695
      End
      Begin VB.Label lblcodigoproveedor 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   120
         TabIndex        =   18
         Top             =   480
         Width           =   975
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Proveedor"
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
         Left            =   120
         TabIndex        =   17
         Top             =   240
         Width           =   885
      End
      Begin VB.Label lblIDProveedor 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0"
         Height          =   285
         Left            =   1680
         TabIndex        =   15
         Top             =   120
         Visible         =   0   'False
         Width           =   855
      End
      Begin VB.Label lblbusproveedor 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   1200
         TabIndex        =   14
         Top             =   480
         Width           =   4215
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Descripcion:"
         Height          =   195
         Left            =   6840
         TabIndex        =   4
         Top             =   960
         Width           =   1005
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Codigo:"
         Height          =   195
         Left            =   5040
         TabIndex        =   3
         Top             =   960
         Width           =   540
      End
   End
   Begin MSAdodcLib.Adodc AdoControlBus 
      Height          =   330
      Left            =   1920
      Top             =   7080
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Height          =   4935
      Left            =   0
      TabIndex        =   24
      Top             =   1680
      Width           =   12255
      _ExtentX        =   21616
      _ExtentY        =   8705
      _Version        =   393216
      AllowUpdate     =   0   'False
      AllowArrows     =   -1  'True
      Enabled         =   -1  'True
      ColumnHeaders   =   -1  'True
      HeadLines       =   1
      RowHeight       =   15
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   ""
         Caption         =   ""
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   "#,##0"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   11274
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   ""
         Caption         =   ""
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   11274
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin VB.Label LblBusrubro 
      BorderStyle     =   1  'Fixed Single
      DataSource      =   "AdoControlBus"
      Height          =   255
      Left            =   5040
      TabIndex        =   23
      Top             =   7920
      Visible         =   0   'False
      Width           =   3615
   End
   Begin VB.Label lblIDCliente 
      BorderStyle     =   1  'Fixed Single
      Caption         =   "0"
      DataSource      =   "AdoControlBus"
      Height          =   255
      Left            =   9120
      TabIndex        =   22
      Top             =   7080
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.Label lblflato 
      BorderStyle     =   1  'Fixed Single
      DataSource      =   "AdoControlBus"
      Height          =   375
      Left            =   11280
      TabIndex        =   21
      Top             =   7080
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.Label lblcantidadregistros 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      Caption         =   "0"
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
      Left            =   12120
      TabIndex        =   20
      Top             =   6120
      Width           =   120
   End
   Begin VB.Label lbldestino 
      BorderStyle     =   1  'Fixed Single
      DataSource      =   "AdoControlBus"
      Height          =   255
      Left            =   3600
      TabIndex        =   19
      Top             =   7200
      Visible         =   0   'False
      Width           =   3615
   End
   Begin VB.Label Lblbusdescripcion 
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Label9"
      DataField       =   "Detalle"
      DataSource      =   "AdoControlBus"
      Height          =   255
      Left            =   1920
      TabIndex        =   11
      Top             =   6720
      Visible         =   0   'False
      Width           =   4935
   End
   Begin VB.Label Lblbuscodigo 
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Label9"
      DataField       =   "Codigo"
      DataSource      =   "AdoControlBus"
      Height          =   255
      Left            =   120
      TabIndex        =   10
      Top             =   7080
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.Label Lblidbus 
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Label9"
      DataField       =   "IDprod"
      DataSource      =   "AdoControlBus"
      Height          =   255
      Left            =   120
      TabIndex        =   5
      Top             =   6720
      Visible         =   0   'False
      Width           =   1695
   End
End
Attribute VB_Name = "frmBUSPRODUCTOS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim conn As New ADODB.Connection
Const fmtNro = "######0.00"


Dim xtipo As Long


Dim lFirstActivate As Boolean











'Dim rs As New ADODB.Recordset
'Dim lNew As Boolean









Private Sub btnBuscar_Click()

Call Busquedadatos

End Sub

Private Sub btnbusqaddmedico_Click()


With frmBUSPROVEEDORES
    .lblDestino.Caption = "BUSPtos"
    .Show vbModal
End With



'Call Busquedadatos



End Sub

Private Sub btnbusqquitarmedico_Click()

lblidproveedor.Caption = 0
lblcodigoproveedor.Caption = ""
lblbusproveedor.Caption = ""

Call Busquedadatos










End Sub

Private Sub BtnSalir_Click()
    'Unload Me

    Me.Visible = False

End Sub

Private Function Busquedadatos()




    Dim ssql As String
    
    
    Dim txtprecios As String
    
    
    
    MousePointer = vbHourglass
    
    
    
    On Error GoTo HayError
    
    
    If LblBusrubro.Caption <> "" Then
        CmbBUSTIPOS.Text = LblBusrubro.Caption
        LblBusrubro.Caption = ""
    End If
    
    
    'MsgBox Err.Number & Err.Description
    
HayError:
    
    If Err.Number = 383 Then
        
        Me.CmbBUSTIPOS.Text = "Todos"
    
    End If
    
    
    
    ssql = ""
    
    If Len(Trim$(Me.txtBusCodigo.Text)) > 0 Then
        ssql = "   Codigoart LIKE '" & Trim$(txtBusCodigo.Text) & "'"
    End If
    
    
    If Len(Trim$(Me.txtBusDescripcion.Text)) > 0 Then
        ssql = IIf(Len(ssql) > 0, ssql & " AND ", "")
        ssql = ssql & "  Productos.Descripcion LIKE '" & Trim$(txtBusDescripcion.Text) & "' "
    End If
    
    
    
    
    
    
    If Len(Trim$(Me.CmbBUSTIPOS.Text)) > 0 And CmbBUSTIPOS.Text <> "Todos" Then
        ssql = IIf(Len(ssql) > 0, ssql & " AND ", "")
        ssql = ssql & "  Tipodeproductos.Descripcion  LIKE '" & Trim$(CmbBUSTIPOS.Text) & "'"
    End If
    
    
    
    
    If lblidproveedor.Caption > 0 Then
        ssql = IIf(Len(ssql) > 0, ssql & " AND  ", "")
        ssql = ssql & " Productos.Proveedor = " & CLng(lblidproveedor.Caption) & " "
    End If
    
    
    
    If Len(Trim$(Me.cmbSubTipo.Text)) > 0 And cmbSubTipo.Text <> "Todos" Then
        ssql = IIf(Len(ssql) > 0, ssql & " AND ", "")
        ssql = ssql & " subtiposdeproductos.Descripcion LIKE '" & Trim$(Me.cmbSubTipo.Text) & "'"
    End If
    
    
    
    
    
    AdoControlBus.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0; " & _
                                     Connect

    
    
    
    
    If lblDestino.Caption = "COMPAS" Then
        txtprecios = ""
    Else
        txtprecios = "  , ([PrecioBase]*(1+([Utilidad]/100))) AS P_Venta  , Productos.PVtaAnterior as P_Ant         "
    End If

    
    
    
        
    
    
    
    
    
    ssql = " SELECT Productos.ID AS  IDprod  , Tipodeproductos.Descripcion AS Rubro , subtiposdeproductos.Descripcion AS Sub_Rubro , Productos.Codigoart AS Codigo, Productos.Descripcion AS Detalle  " & txtprecios & _
           " FROM (Productos INNER JOIN Tipodeproductos ON Productos.Tipo = Tipodeproductos.Codigo) INNER JOIN subtiposdeproductos ON Productos.subtipo = subtiposdeproductos.Codigo " & _
           " Where (((Productos.ELIMINADO) = 0  ) " & IIf(Len(ssql) > 0, " AND " & ssql, "") & ")" & _
           " ORDER BY Tipodeproductos.Descripcion, subtiposdeproductos.Descripcion, Productos.Descripcion  "
    
    
    
    
    
    
    Me.AdoControlBus.RecordSource = ssql
    AdoControlBus.Refresh
    Set DataGrid1.DataSource = AdoControlBus.Recordset
    
    
    
    DataGrid1.Columns(0).Width = 0 ' iD
    DataGrid1.Columns(4).Width = 3500 ' iD
    
    
    
    If lblDestino.Caption <> "COMPAS" Then
        DataGrid1.Columns(5).Width = 900 ' iD
        DataGrid1.Columns(6).Width = 900 ' iD
        
        DataGrid1.Columns(5).Alignment = dbgRight
        DataGrid1.Columns(5).NumberFormat = fmtIMPORTE2
        DataGrid1.Columns(6).Alignment = dbgRight
        DataGrid1.Columns(6).NumberFormat = fmtIMPORTE2
        
    End If
    
    
    Me.lblcantidadregistros.Caption = AdoControlBus.Recordset.RecordCount
    
    
    MousePointer = vbNormal
    
    
    'DataGrid1.Col = 2
    'DataGrid1.TabIndex = 0

    
    
    



End Function


Private Sub CmbBUSTIPOS_Click()




xtipo = Me.CmbBUSTIPOS.ItemData(Me.CmbBUSTIPOS.ListIndex)
Call SubTiposscargo(xtipo)

'Call Busquedadatos








End Sub

Private Sub cmbSubTipo_Click()


'Call Busquedadatos

End Sub

Private Sub Command1_Click()


txtBusCodigo.Text = ""
txtBusDescripcion.Text = ""

CmbBUSTIPOS.Text = "Todos"
'cmbSubTipo.Text = "Todos"



Call Busquedadatos



End Sub

Private Sub DataGrid1_DblClick()
    
    If lblDestino.Caption = "COMPAS" Then
        
        With frmCANTIDADXINGRESOCOMP
            .lblDestino.Caption = "COMPAS"
            Call .mostrardatosproducto(Me.lblIDBUS.Caption)
            .Show vbModal
        End With
        
        
    ElseIf lblDestino = "MVPRODUCTOS" Then
        frmMovdeStock.lblidproducto.Caption = lblIDBUS.Caption
        frmMovdeStock.Label2.Caption = Lblbuscodigo.Caption
        frmMovdeStock.Label5.Caption = Lblbusdescripcion.Caption
    
    ElseIf lblDestino.Caption = "FACTURABUSQ" Then

        With frmDETALLEDEITEMFACTCAPERCO
            
            If IsNumeric(lblIDBUS.Caption) Then
                .lblflato.BorderStyle = lblflato.BorderStyle
                .lblDestino.Caption = "FACTURABUSQ"
                Call .mostrardatosXXID(Me.lblIDBUS.Caption, Me.lblidcliente.Caption)
                
                If OPIMPRIMIR <> "NOencontrado" Then
                    .Show vbModal
                End If
                
                
                
                
                
            End If
            
        End With
    
    
    
    ElseIf lblDestino.Caption = "NOTADECREDITOBUSQ" Then
        
        With frmDETALLEDEITEMFACTCAPERCO
            If IsNumeric(lblIDBUS.Caption) Then
                .lblflato.BorderStyle = lblflato.BorderStyle
                .lblDestino.Caption = "NOTADECREDITOBUSQ"
                Call .mostrardatosXXID(Me.lblIDBUS.Caption, lblidcliente.Caption)
                .Show vbModal
            End If
        End With
    
    
    
    ElseIf lblDestino.Caption = "NOTADEDEBITOBUSQ" Then
        
        With frmDETALLEDEITEMFACTCAPERCO
            If IsNumeric(lblIDBUS.Caption) Then
                .lblflato.BorderStyle = lblflato.BorderStyle
                .lblDestino.Caption = "NOTADEDEBITOBUSQ"
                Call .mostrardatosXXID(Me.lblIDBUS.Caption, lblidcliente.Caption)
                .Show vbModal
            End If
        End With
        
        
    
    
    
    
    Else
        
        'If frmINSUMOSPORPRODUCTOS.Visible = True Then
        '    frmINSUMOSPORPRODUCTOS.lblCodprod.Caption = Lblbuscodigo.Caption
        '    frmINSUMOSPORPRODUCTOS.LblIDProd.Caption = Lblidbus.Caption
        '    frmINSUMOSPORPRODUCTOS.lbldesproductos.Caption = Lblbusdescripcion.Caption
        'ElseIf frmABMCLIENTES.Visible = True Then
        '    Call prodprecios(Me.Lblidbus.Caption)
        '    frmPRECIOPRODPORCLIENTE.Show vbModal
        'End If
    
    
    End If
    
    
    
    
    Me.Visible = False

End Sub

Private Sub DataGrid1_KeyPress(KeyAscii As Integer)


If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    
    If Me.lblDestino.Caption = "COMPAS" Then
        
        With frmCANTIDADXINGRESOCOMP
            .lblDestino.Caption = "COMPAS"
            Call .mostrardatosproducto(Me.lblIDBUS.Caption)
            .Show vbModal
        End With
        

    ElseIf lblDestino.Caption = "MVPRODUCTOS" Then
        
        frmMovdeStock.lblidproducto.Caption = lblIDBUS.Caption
        frmMovdeStock.Label2.Caption = Lblbuscodigo.Caption
        frmMovdeStock.Label5.Caption = Lblbusdescripcion.Caption
    
    
    
    ElseIf lblDestino.Caption = "FACTURABUSQ" Then
        
        With frmDETALLEDEITEMFACTCAPERCO
            If IsNumeric(lblIDBUS.Caption) Then
                .lblflato.BorderStyle = lblflato.BorderStyle
                .lblDestino.Caption = "FACTURABUSQ"
                
                Call .mostrardatosXXID(Me.lblIDBUS.Caption, lblidcliente.Caption)
                
                'lblIDBUS.Caption = 0
                'lblidcliente.Caption = 1
                
                If OPIMPRIMIR <> "NOencontrado" Then
                    .Show vbModal
                End If
                
            End If
        End With

        
        
        
    ElseIf lblDestino.Caption = "NOTADECREDITOBUSQ" Then
        
        With frmDETALLEDEITEMFACTCAPERCO
            If IsNumeric(lblIDBUS.Caption) Then
                .lblflato.BorderStyle = lblflato.BorderStyle
                .lblDestino.Caption = "NOTADECREDITOBUSQ"
                Call .mostrardatosXXID(Me.lblIDBUS.Caption, lblidcliente.Caption)
                .Show vbModal
            End If
        End With
        
        
        
    ElseIf lblDestino.Caption = "NOTADEDEBITOBUSQ" Then
        
        With frmDETALLEDEITEMFACTCAPERCO
            If IsNumeric(lblIDBUS.Caption) Then
                .lblflato.BorderStyle = lblflato.BorderStyle
                .lblDestino.Caption = "NOTADEDEBITOBUSQ"
                Call .mostrardatosXXID(Me.lblIDBUS.Caption, lblidcliente.Caption)
                .Show vbModal
            End If
        End With
        
        
        
        
    
    
    
    Else
        
        'If frmINSUMOSPORPRODUCTOS.Visible = True Then
        '    frmINSUMOSPORPRODUCTOS.lblCodprod.Caption = Lblbuscodigo.Caption
        '    frmINSUMOSPORPRODUCTOS.LblIDProd.Caption = Lblidbus.Caption
        '    frmINSUMOSPORPRODUCTOS.lbldesproductos.Caption = Lblbusdescripcion.Caption
        'ElseIf frmABMCLIENTES.Visible = True Then
        '    Call prodprecios(Me.Lblidbus.Caption)
        '    frmPRECIOPRODPORCLIENTE.Show vbModal
        'End If
    
    End If
    
    
    
    Me.Visible = False
    

End If

End Sub

Private Sub Form_Activate()

If lFirstActivate Then
    lFirstActivate = False
    Call cargotipos
    
    
    
End If




Call Busquedadatos

End Sub

Private Sub Form_Load()


Call CenterWin(Me)


Set conn = New ADODB.Connection

conn.ConnectionString = Connect
conn.Open

'Set rs = New ADODB.Recordset


lFirstActivate = True
    







    Call PieDeFormulario(Me)
End Sub









Private Function cargotipos()





Dim sql As String

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset


sql = " SELECT Codigo, Descripcion From Tipodeproductos ORDER BY  Descripcion "

rs.Open sql, conn, adLockOptimistic
If (rs.BOF And rs.EOF) = False Then
    rs.MoveFirst
    CmbBUSTIPOS.Clear
    Me.CmbBUSTIPOS.AddItem "Todos"
    Do While Not rs.EOF
        CmbBUSTIPOS.AddItem rs.Fields("Descripcion").Value
        CmbBUSTIPOS.ItemData(CmbBUSTIPOS.ListCount - 1) = rs.Fields!Codigo
        rs.MoveNext
    Loop
    
    
    Me.CmbBUSTIPOS.Text = "Todos"

End If
rs.Close





End Function




Private Function prodprecios(i As Long)
Dim rs As New ADODB.Recordset

'rs.Open " SELECT Tipodeproductos.Descripcion From Tipodeproductos ORDER BY Tipodeproductos.Descripcion ", Conn, adLockOptimistic

rs.Open " SELECT Productos.ID, Productos.Codigoart, Productos.Descripcion, Productos.tipo, Productos.Utilidad, Productos.UnidadVta, Productos.PrecioVta, Productos.Activo " & _
        " From Productos WHERE  Productos.ID= " & i & " ", conn, adLockOptimistic

rs.Requery

If (rs.BOF And rs.EOF) = False Then
    frmPRECIOPRODPORCLIENTE.Lblcodigo.Caption = rs.Fields("Codigoart").Value
    frmPRECIOPRODPORCLIENTE.Lbldetalle.Caption = rs.Fields("Descripcion").Value
    frmPRECIOPRODPORCLIENTE.Lblunidad.Caption = rs.Fields("UnidadVta").Value
    frmPRECIOPRODPORCLIENTE.lblid.Caption = rs.Fields("ID").Value
    frmPRECIOPRODPORCLIENTE.Txtprecio.Text = Format(rs.Fields("PrecioVta").Value, fmtNro)
    frmPRECIOPRODPORCLIENTE.newgrid = True
End If

rs.Close
End Function
















Private Sub txtbuscodigo_Change()

If Me.lblDestino.Caption <> "" Then

'Call Busquedadatos

End If

End Sub

Private Sub txtbuscodigo_KeyPress(KeyAscii As Integer)


If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    
    DataGrid1.SetFocus

    'DataGrid1.Col = 1
    'DataGrid1.TabIndex = 0





End If



End Sub

Private Sub txtBusdescripcion_Change()

'Call Busquedadatos


End Sub

Private Sub txtBusdescripcion_KeyPress(KeyAscii As Integer)

Dim f As String
f = UCase(Chr(KeyAscii))
KeyAscii = Asc(f)

If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    
    DataGrid1.SetFocus

    'DataGrid1.Col = 1
    'DataGrid1.TabIndex = 0





End If

End Sub














Private Function SubTiposscargo(idtipo As Long)


Dim sql As String

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset


sql = " SELECT SubtipoXtipo.Idtipo, subtiposdeproductos.Codigo, subtiposdeproductos.Descripcion " & _
      " FROM SubtipoXtipo INNER JOIN subtiposdeproductos ON SubtipoXtipo.Idsubtipo = subtiposdeproductos.Codigo " & _
      " Where (((SubtipoXtipo.idtipo) = " & idtipo & ")) " & _
      " ORDER BY subtiposdeproductos.Descripcion "


rs.Open sql, conn, adLockOptimistic
If (rs.BOF And rs.EOF) = False Then
    rs.MoveFirst
    
    
    With cmbSubTipo
        .Clear
        
        .AddItem "Todos"
        Do While Not rs.EOF
            .AddItem rs.Fields("Descripcion").Value
            .ItemData(.ListCount - 1) = rs.Fields!Codigo
            rs.MoveNext
        Loop
    
    
    End With
    
    
End If
rs.Close





End Function























Public Function ProveeBUS(n As Long)

Dim ssql As String
Dim rs As New ADODB.Recordset




ssql = "  SELECT  * From Proveedores  WHERE  Proveedores.Id = " & n

rs.Open ssql, conn, adOpenStatic, adLockOptimistic

If (rs.BOF And rs.EOF) = False Then
    lblidproveedor.Caption = rs.Fields!Id
    lblcodigoproveedor.Caption = rs.Fields!Codigo
    lblbusproveedor.Caption = rs.Fields!RazonSoc
End If

rs.Close




End Function













