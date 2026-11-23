VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmBUSINSUMOS 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Busqueda de Insumos"
   ClientHeight    =   7635
   ClientLeft      =   6285
   ClientTop       =   2820
   ClientWidth     =   8265
   Icon            =   "frmBUSINSUMOS.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7635
   ScaleWidth      =   8265
   Begin VB.CommandButton Btnsalir 
      Cancel          =   -1  'True
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   705
      Left            =   7200
      Picture         =   "frmBUSINSUMOS.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   6480
      Width           =   900
   End
   Begin VB.Frame Frame2 
      Height          =   1095
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   8175
      Begin VB.TextBox txtbuscodigo 
         Height          =   285
         Left            =   120
         TabIndex        =   4
         Top             =   480
         Width           =   1215
      End
      Begin VB.TextBox txtBusdescripcion 
         Height          =   285
         Left            =   1440
         TabIndex        =   3
         Top             =   480
         Width           =   4455
      End
      Begin VB.CommandButton Command1 
         Height          =   705
         Left            =   6240
         Picture         =   "frmBUSINSUMOS.frx":074C
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   240
         Width           =   900
      End
      Begin VB.CommandButton btnBuscar 
         Caption         =   "Buscar"
         Height          =   705
         Left            =   7200
         Picture         =   "frmBUSINSUMOS.frx":199A
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   240
         Width           =   900
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Codigo:"
         Height          =   195
         Left            =   120
         TabIndex        =   6
         Top             =   240
         Width           =   540
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Descripcion:"
         Height          =   195
         Left            =   1440
         TabIndex        =   5
         Top             =   240
         Width           =   885
      End
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Height          =   5175
      Left            =   0
      TabIndex        =   7
      Top             =   1200
      Width           =   8175
      _ExtentX        =   14420
      _ExtentY        =   9128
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
      Left            =   0
      Top             =   7200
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
   Begin VB.Label Lblunidad 
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Label9"
      DataField       =   "Unidad"
      DataSource      =   "AdoControlBus"
      Height          =   255
      Left            =   1800
      TabIndex        =   12
      Top             =   6840
      Visible         =   0   'False
      Width           =   3255
   End
   Begin VB.Label Lblidbus 
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Label9"
      DataField       =   "ID"
      DataSource      =   "AdoControlBus"
      Height          =   255
      Left            =   0
      TabIndex        =   10
      Top             =   6480
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.Label Lblbuscodigo 
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Label9"
      DataField       =   "Codigo"
      DataSource      =   "AdoControlBus"
      Height          =   255
      Left            =   0
      TabIndex        =   9
      Top             =   6840
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.Label Lblbusdescripcion 
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Label9"
      DataField       =   "Descripcion"
      DataSource      =   "AdoControlBus"
      Height          =   255
      Left            =   1800
      TabIndex        =   8
      Top             =   6480
      Visible         =   0   'False
      Width           =   3255
   End
End
Attribute VB_Name = "frmBUSINSUMOS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Option Explicit

Dim conn As New ADODB.Connection

'Dim rs As New ADODB.Recordset
'Dim lNew As Boolean


Private Sub btnBuscar_Click()
Call Busquedadatos
End Sub

Private Sub btnsalir_Click()
    Unload Me
End Sub

Private Function Busquedadatos()




    Dim sSql As String
    
    MousePointer = vbHourglass
    
    sSql = ""
    
    If Len(Trim$(Me.txtbuscodigo.Text)) > 0 Then
        sSql = " trim(Ucase(CODIGO)) LIKE '%" & UCase(Me.txtbuscodigo.Text) & "%'"
    End If
    
    
    If Len(Trim$(Me.txtBusdescripcion.Text)) > 0 Then
        sSql = IIf(Len(sSql) > 0, sSql & " AND ", "")
        sSql = sSql & " TRIM(UCASE(INSUMOS.DESC)) LIKE   '%" & UCase(Trim(Me.txtBusdescripcion.Text)) & "%'"
    End If
    
    
    
    AdoControlBus.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0; " & _
                                     Connect

    
    
    AdoControlBus.RecordSource = " SELECT INSUMOS.ID, INSUMOS.CODIGO as Codigo , INSUMOS.DESC  as Descripcion  ,  INSUMOS.UNIDADES  as Unidad  , INSUMOS.Activo " & _
                                   " From INSUMOS " & _
                                   " WHERE  INSUMOS.Activo = True  " & IIf(Len(sSql) > 0, " AND " & sSql, "") & "  ORDER BY  INSUMOS.DESC  "

    
    
    AdoControlBus.Refresh
    Set DataGrid1.DataSource = AdoControlBus.Recordset
    DataGrid1.Columns(0).Width = 0 ' iD
    DataGrid1.Columns(1).Width = 1500 ' codigo
    DataGrid1.Columns(2).Width = 4000  ' Descripcion
    DataGrid1.Columns(3).Width = 1500   ' Unidad
    DataGrid1.Columns(4).Width = 0   ' localidad
    
    MousePointer = vbNormal
    
    
    DataGrid1.Col = 1
    DataGrid1.TabIndex = 0

    



End Function


Private Sub Command1_Click()
txtbuscodigo.Text = ""
txtBusdescripcion.Text = ""
'Call cargotipos

Call Busquedadatos



End Sub

Private Sub DataGrid1_DblClick()




    If OPIMPRIMIR = "COMPAS" Then
        Call frmCANTIDADXINGRESOCOMP.mostrardatosInsumos(Me.Lblidbus.Caption)
        frmCANTIDADXINGRESOCOMP.Show vbModal

    ElseIf OPIMPRIMIR = "MVINSUMOS" Then
        With frmMovdeINSUMOS
            .lblidproducto.Caption = Me.Lblidbus.Caption
            .Label2.Caption = Me.Lblbuscodigo.Caption
            .Label5.Caption = Me.Lblbusdescripcion.Caption
        End With

    Else

        frmCANTIDADINSUMOSPORPROD.Lblbusidinsumo.Caption = Me.Lblidbus.Caption
        frmCANTIDADINSUMOSPORPROD.Lblcodigo.Caption = Me.Lblbuscodigo.Caption
        frmCANTIDADINSUMOSPORPROD.Lbldetalle.Caption = Me.Lblbusdescripcion.Caption
        frmCANTIDADINSUMOSPORPROD.Lblunidad.Caption = Me.Lblunidad.Caption
        frmCANTIDADINSUMOSPORPROD.Show vbModal

    End If
    Unload Me

End Sub

Private Sub DataGrid1_KeyPress(KeyAscii As Integer)



If KeyAscii = vbKeyReturn Then
    KeyAscii = 0

    If OPIMPRIMIR = "COMPAS" Then
        Call frmCANTIDADXINGRESOCOMP.mostrardatosInsumos(Me.Lblidbus.Caption)
        frmCANTIDADXINGRESOCOMP.Show vbModal
    ElseIf OPIMPRIMIR = "MVINSUMOS" Then
        With frmMovdeINSUMOS
            .lblidproducto.Caption = Me.Lblidbus.Caption
            .Label2.Caption = Me.Lblbuscodigo.Caption
            .Label5.Caption = Me.Lblbusdescripcion.Caption
        End With
    Else
        frmCANTIDADINSUMOSPORPROD.Lblbusidinsumo.Caption = Me.Lblidbus.Caption
        frmCANTIDADINSUMOSPORPROD.Lblcodigo.Caption = Me.Lblbuscodigo.Caption
        frmCANTIDADINSUMOSPORPROD.Lbldetalle.Caption = Me.Lblbusdescripcion.Caption
        frmCANTIDADINSUMOSPORPROD.Lblunidad.Caption = Me.Lblunidad.Caption
        frmCANTIDADINSUMOSPORPROD.Show vbModal
    End If

    Unload Me
End If




End Sub

Private Sub Form_Load()


CenterWin Me

'Set Conn = New ADODB.Connection
'Conn.ConnectionString = Connect
'Conn.Open

Call Busquedadatos



    Call PieDeFormulario(Me)
End Sub











Private Sub txtBusdescripcion_KeyPress(KeyAscii As Integer)

Dim f As String
f = UCase(Chr(KeyAscii))
KeyAscii = Asc(f)

End Sub
