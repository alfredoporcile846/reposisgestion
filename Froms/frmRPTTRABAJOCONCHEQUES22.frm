VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmRPTTRABAJOCONCHEQUES22 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Listado de Trabajo con cheques"
   ClientHeight    =   8115
   ClientLeft      =   915
   ClientTop       =   2370
   ClientWidth     =   11640
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8115
   ScaleWidth      =   11640
   Begin VB.CommandButton Command1 
      Cancel          =   -1  'True
      Caption         =   "Command1"
      Height          =   615
      Left            =   12720
      TabIndex        =   3
      Top             =   1320
      Width           =   735
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Height          =   7335
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11535
      _ExtentX        =   20346
      _ExtentY        =   12938
      _Version        =   393216
      AllowUpdate     =   0   'False
      HeadLines       =   1
      RowHeight       =   19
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
         Size            =   9.75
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
         MarqueeStyle    =   3
         AllowFocus      =   0   'False
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc AdoControlBus 
      Height          =   330
      Left            =   10320
      Top             =   7440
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
   Begin VB.Label Label1 
      Caption         =   "Cheques registrados"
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
      Left            =   120
      TabIndex        =   2
      Top             =   7560
      Width           =   2175
   End
   Begin VB.Label lblcantche 
      Caption         =   "0"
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
      Left            =   2400
      TabIndex        =   1
      Top             =   7560
      Width           =   1335
   End
End
Attribute VB_Name = "frmRPTTRABAJOCONCHEQUES22"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit




Private Sub btnBuscar_Click()
Call Busquedadatos

End Sub



Private Function Busquedadatos()




    Dim sSql As String
    
    MousePointer = vbHourglass
    
    sSql = ""
    
    
    
    AdoControlBus.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0; " & _
                                    IIf(Principal.lblflato.BorderStyle = 0, Connect, ConnectPRUEBA)
    
    
    
    
    
    
    
    AdoControlBus.RecordSource = " SELECT Chequexreci.Fecha as Fecha , Chequexreci.FechaPagDif as  FechaDif , Chequexreci.NroReci  as Recibo  , Chequexreci.Banco as Banco  , Chequexreci.NroCheque as Cheque , Chequexreci.Importe as Importe  " & _
                                 " From Chequexreci Where  Chequexreci.Utilizado = 'N'  ORDER BY Chequexreci.FechaPagDif "
    
    
    
    
    
    
    
    AdoControlBus.Refresh
    
    
     'Me.DBGrid1.DataSource = AdoControlBus
    
    Set DataGrid1.DataSource = AdoControlBus.Recordset
    
    
    
    
    'allowMultipleSelection
    
    
    
    DataGrid1.Columns(0).Width = 1500
    DataGrid1.Columns(1).Width = 1500
    DataGrid1.Columns(2).Width = 1300
    DataGrid1.Columns(3).Width = 1500
    DataGrid1.Columns(4).Width = 1500
    DataGrid1.Columns(5).Width = 1500
    'DataGrid1.Columns(6).Width = 0
    'DataGrid1.Columns(7).Width = 0
    
    DataGrid1.Columns(4).Alignment = dbgRight
    DataGrid1.Columns(5).NumberFormat = "###,##0.00"
    DataGrid1.Columns(5).Alignment = dbgRight
    
    
    
    
    MousePointer = vbNormal
    
    
    'DataGrid1.Col = 1
    'DataGrid1.TabIndex = 0
    
    
    Me.lblcantche.Caption = Me.AdoControlBus.Recordset.RecordCount

    



End Function




Private Sub Command1_Click()

Unload Me

End Sub

Private Sub Form_Load()




If Principal.lblflato.BorderStyle = 0 Then
    
    Me.BackColor = &H8000000F
    
 
Else
    Me.BackColor = &H80&
    
 
End If




CenterWin Me

'Set Conn = New ADODB.Connection
'Conn.ConnectionString = Connect
'Conn.Open

Call Busquedadatos



    Call PieDeFormulario(Me)
End Sub

