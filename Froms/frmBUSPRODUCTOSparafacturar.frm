VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmBUSPRODUCTOSparafacturar 
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   6630
   ClientLeft      =   4290
   ClientTop       =   3240
   ClientWidth     =   11955
   Icon            =   "frmBUSPRODUCTOSparafacturar.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   6630
   ScaleWidth      =   11955
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton Command2 
      Cancel          =   -1  'True
      Caption         =   "Command2"
      Height          =   495
      Left            =   7200
      TabIndex        =   9
      Top             =   7080
      Width           =   1575
   End
   Begin VB.Frame Frame2 
      Height          =   1455
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9255
      Begin VB.ComboBox Combo1 
         Height          =   315
         Left            =   4080
         Style           =   2  'Dropdown List
         TabIndex        =   14
         Top             =   360
         Width           =   3015
      End
      Begin VB.CommandButton btnBuscar 
         Caption         =   "Buscar"
         Height          =   585
         Left            =   8160
         Picture         =   "frmBUSPRODUCTOSparafacturar.frx":0442
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   120
         Width           =   780
      End
      Begin VB.TextBox txtbuscodigo 
         Height          =   285
         Left            =   120
         TabIndex        =   4
         Top             =   1080
         Width           =   1935
      End
      Begin VB.TextBox txtBusdescripcion 
         Height          =   285
         Left            =   2160
         TabIndex        =   3
         Top             =   1080
         Width           =   2775
      End
      Begin VB.ComboBox CmbBUSTIPOS 
         Height          =   315
         Left            =   120
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   360
         Width           =   3855
      End
      Begin VB.CommandButton Command1 
         Height          =   585
         Left            =   8160
         Picture         =   "frmBUSPRODUCTOSparafacturar.frx":09CC
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   840
         Width           =   780
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Codigo:"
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
         TabIndex        =   7
         Top             =   840
         Width           =   660
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Descripcion:"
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
         Left            =   2160
         TabIndex        =   6
         Top             =   840
         Width           =   1065
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Tipo:"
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
         TabIndex        =   5
         Top             =   120
         Width           =   450
      End
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Height          =   4335
      Left            =   0
      TabIndex        =   13
      Top             =   1680
      Width           =   9015
      _ExtentX        =   15901
      _ExtentY        =   7646
      _Version        =   393216
      AllowUpdate     =   0   'False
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
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   2058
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
            LCID            =   2058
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
   Begin MSAdodcLib.Adodc AdoControlBus 
      Height          =   330
      Left            =   9840
      Top             =   4680
      Visible         =   0   'False
      Width           =   1440
      _ExtentX        =   2540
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
   Begin VB.Label lblflato 
      BorderStyle     =   1  'Fixed Single
      Height          =   255
      Left            =   9840
      TabIndex        =   12
      Top             =   3000
      Width           =   1095
   End
   Begin VB.Label lblDestino 
      BorderStyle     =   1  'Fixed Single
      Height          =   255
      Left            =   9840
      TabIndex        =   11
      Top             =   2640
      Width           =   1575
   End
   Begin VB.Label lblIDcliente 
      BorderStyle     =   1  'Fixed Single
      Caption         =   "0"
      Height          =   255
      Left            =   9840
      TabIndex        =   10
      Top             =   2280
      Width           =   1695
   End
End
Attribute VB_Name = "frmBUSPRODUCTOSparafacturar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Dim conn As New ADODB.Connection
Const fmtNro = "######0.00"

Dim lFirstActivate As Boolean




Private Sub btnBuscar_Click()

Call Busquedadatos

End Sub

Private Sub CmbBUSTIPOS_Click()
    Call Busquedadatos
    Me.ListView1.SetFocus

End Sub

Private Sub Command1_Click()


txtbuscodigo.Text = ""
txtBusdescripcion.Text = ""
CmbBUSTIPOS.Clear
Call cargotipos
Call Busquedadatos




End Sub

Private Sub Command2_Click()
Unload Me
End Sub

Private Sub Form_Activate()


If lFirstActivate Then
    lFirstActivate = False
    
    Set conn = New ADODB.Connection
    conn.ConnectionString = Connect
    conn.Open
    
    
    Call cargotipos

    If OPIMPRIMIR = "FACTURABUSQ" Then
        'Me.txtbuscodigo.Text = FormFac.txtbusquedaxcodigo.Text
    ElseIf OPIMPRIMIR = "REMITOSBUSQ" Then
        'Me.txtbuscodigo.Text = FormREMITOS.txtbusquedaxcodigo.Text
    ElseIf OPIMPRIMIR = "NOTADECREDITOBUSQ" Then
        'Me.txtbuscodigo.Text = FormNOTASDECREDITOS.txtbusquedaxcodigo.Text
    ElseIf OPIMPRIMIR = "NOTADEDEBITOBUSQ" Then
        'Me.txtbuscodigo.Text = FormNOTASDEDEBITO.txtbusquedaxcodigo.Text
    ElseIf OPIMPRIMIR = "REMITOSPROVISORIOSBUSQ" Then
        'Me.txtbuscodigo.Text = FormREMITOSPROVISORIOS.txtbusquedaxcodigo.Text
    End If

    If txtbuscodigo.Text = "00000000000" Then
        txtbuscodigo.Text = ""
    End If

    Call Busquedadatos

End If



End Sub



Private Sub Form_Load()





lFirstActivate = True



CenterWin Me


    Call PieDeFormulario(Me)
End Sub




Private Sub Form_Unload(Cancel As Integer)
conn.Close
End Sub






Private Sub Busquedadatos()
    
    
    Dim indice As Integer
    Dim sSql As String
    
    Dim rs As New ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    
    MousePointer = vbHourglass
    
    sSql = ""
    
    If Len(Trim$(Me.txtbuscodigo.Text)) > 0 Then
        sSql = "  Ucase(Codigoart) LIKE '%" & UCase(Me.txtbuscodigo.Text) & "%'"
    End If
    
    
    If Len(Trim$(Me.txtBusdescripcion.Text)) > 0 Then
        sSql = IIf(Len(sSql) > 0, sSql & " AND ", "")
        sSql = sSql & "  UCASE(Productos.Descripcion) LIKE   '%" & UCase(Trim(Me.txtBusdescripcion.Text)) & "%'"
    End If
    

    If Len(Trim$(Me.CmbBUSTIPOS.Text)) > 0 Then
        sSql = IIf(Len(sSql) > 0, sSql & " AND ", "")
        sSql = sSql & " TRIM(UCASE(Tipodeproductos.Descripcion )) =   '" & UCase(Trim(Me.CmbBUSTIPOS.Text)) & "' "
    End If

    
    
    
    AdoControlBus.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0; " & _
                                     Connect

    
    sSql = " SELECT Productos.ID AS ID , Tipodeproductos.Descripcion AS Tipo , subtiposdeproductos.Descripcion AS Subtipo, Productos.Codigoart AS Codigo, Productos.Descripcion AS Detalle, Productos.ELIMINADO,  Productos.Proveedor AS Prov  " & _
            " FROM (Productos INNER JOIN Tipodeproductos ON Productos.Tipo = Tipodeproductos.Codigo) INNER JOIN subtiposdeproductos ON Productos.subtipo = subtiposdeproductos.Codigo " & _
            " Where (  ((Productos.ELIMINADO) = False) " & IIf(Len(sSql) > 0, " AND " & sSql, "") & ")" & _
            " ORDER BY Tipodeproductos.Descripcion, subtiposdeproductos.Descripcion, Productos.Descripcion "
    
    
    
    
    AdoControlBus.RecordSource = sSql
    AdoControlBus.Refresh
    Set DataGrid1.DataSource = AdoControlBus.Recordset
    
    DataGrid1.Columns(0).Width = 0 ' iD
    DataGrid1.Columns(1).Width = 2300 ' tipo
    DataGrid1.Columns(2).Width = 1500  ' SubTipo
    DataGrid1.Columns(3).Width = 1500  ' codigo
    DataGrid1.Columns(4).Width = 4000   ' Detalle
    DataGrid1.Columns(5).Width = 0   ' localidad
    DataGrid1.Columns(6).Width = 0   ' localidad
    
    'DataGrid1.Columns(4).Width = 0   ' localidad
    
    
    'DataGrid1.Columns(5).Width = 0   ' Eliminado
    'DataGrid1.Columns(6).Width = 1600   'provincia
    'DataGrid1.Columns(7).Width = 1200   'combustible
    
    
    
    'Me.lblcantidadregistros.Caption = AdoControlBus.Recordset.RecordCount
    
    
    
    
    MousePointer = vbNormal
    
    
    DataGrid1.Col = 1
    DataGrid1.TabIndex = 0

    
    
    
    
    
    'MousePointer = vbDefault

       
                 
End Sub









Private Function cargotipos()

Dim rs As New ADODB.Recordset
rs.Open " SELECT Tipodeproductos.Descripcion From Tipodeproductos ORDER BY Tipodeproductos.Descripcion ", conn, adLockOptimistic
rs.Requery
If (rs.BOF And rs.EOF) = False Then
    rs.MoveFirst
    CmbBUSTIPOS.Clear
    Do While Not rs.EOF
        Me.CmbBUSTIPOS.AddItem rs.Fields("Descripcion").Value
        rs.MoveNext
    Loop
End If
rs.Close

End Function









Private Sub txtbuscodigo_Change()

Call Busquedadatos


End Sub

Private Sub txtbuscodigo_GotFocus()
    txtbuscodigo.SelStart = 0
    txtbuscodigo.SelLength = Len(txtbuscodigo.Text)
End Sub

Private Sub txtbuscodigo_KeyPress(KeyAscii As Integer)

Dim f As String

If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    Call Busquedadatos
    Me.ListView1.SetFocus
End If


f = UCase(Chr(KeyAscii))
KeyAscii = Asc(f)



End Sub

Private Sub txtBusdescripcion_Change()

Call Busquedadatos


End Sub

Private Sub txtBusdescripcion_GotFocus()

    txtBusdescripcion.SelStart = 0
    txtBusdescripcion.SelLength = Len(txtBusdescripcion.Text)



End Sub

Private Sub txtBusdescripcion_KeyPress(KeyAscii As Integer)

Dim f As String

If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    Call Busquedadatos
    Me.ListView1.SetFocus

End If


f = UCase(Chr(KeyAscii))
KeyAscii = Asc(f)


End Sub
