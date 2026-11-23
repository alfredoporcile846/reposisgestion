VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmPersonal 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Ficha de Personal"
   ClientHeight    =   6375
   ClientLeft      =   2100
   ClientTop       =   3150
   ClientWidth     =   8865
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6375
   ScaleWidth      =   8865
   ShowInTaskbar   =   0   'False
   Begin TabDlg.SSTab SSTab1 
      Height          =   5175
      Left            =   480
      TabIndex        =   0
      Top             =   120
      Width           =   7485
      _ExtentX        =   13203
      _ExtentY        =   9128
      _Version        =   393216
      Tabs            =   2
      TabHeight       =   520
      TabCaption(0)   =   "Datos del Personal"
      TabPicture(0)   =   "frmPersonal.frx":0000
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Label8"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Label7"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Label6"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Label5"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Label4"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Label3"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "Label2"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "Label1"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "btnABMEquiposCategorias"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "btnComandos(8)"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "btnComandos(7)"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).Control(11)=   "btnComandos(6)"
      Tab(0).Control(11).Enabled=   0   'False
      Tab(0).Control(12)=   "btnComandos(4)"
      Tab(0).Control(12).Enabled=   0   'False
      Tab(0).Control(13)=   "btnComandos(2)"
      Tab(0).Control(13).Enabled=   0   'False
      Tab(0).Control(14)=   "btnComandos(1)"
      Tab(0).Control(14).Enabled=   0   'False
      Tab(0).Control(15)=   "btnComandos(5)"
      Tab(0).Control(15).Enabled=   0   'False
      Tab(0).Control(16)=   "btnComandos(0)"
      Tab(0).Control(16).Enabled=   0   'False
      Tab(0).Control(17)=   "btnComandos(3)"
      Tab(0).Control(17).Enabled=   0   'False
      Tab(0).Control(18)=   "txtCUIL"
      Tab(0).Control(18).Enabled=   0   'False
      Tab(0).Control(19)=   "txtNroDoc"
      Tab(0).Control(19).Enabled=   0   'False
      Tab(0).Control(20)=   "txtTipoDoc"
      Tab(0).Control(20).Enabled=   0   'False
      Tab(0).Control(21)=   "chkActivo"
      Tab(0).Control(21).Enabled=   0   'False
      Tab(0).Control(22)=   "txtNombres"
      Tab(0).Control(22).Enabled=   0   'False
      Tab(0).Control(23)=   "cmbCargo"
      Tab(0).Control(23).Enabled=   0   'False
      Tab(0).Control(24)=   "txtNacimiento"
      Tab(0).Control(24).Enabled=   0   'False
      Tab(0).Control(25)=   "txtApellido"
      Tab(0).Control(25).Enabled=   0   'False
      Tab(0).Control(26)=   "txtlegajo"
      Tab(0).Control(26).Enabled=   0   'False
      Tab(0).ControlCount=   27
      TabCaption(1)   =   "Busqueda"
      TabPicture(1)   =   "frmPersonal.frx":001C
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Label15"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).Control(1)=   "AdoControlBus"
      Tab(1).Control(1).Enabled=   0   'False
      Tab(1).Control(2)=   "DataGrid1"
      Tab(1).Control(2).Enabled=   0   'False
      Tab(1).Control(3)=   "Frame2"
      Tab(1).Control(3).Enabled=   0   'False
      Tab(1).Control(4)=   "btnBuscar"
      Tab(1).Control(4).Enabled=   0   'False
      Tab(1).Control(5)=   "Command1"
      Tab(1).Control(5).Enabled=   0   'False
      Tab(1).ControlCount=   6
      Begin VB.CommandButton Command1 
         Height          =   585
         Left            =   -68520
         Picture         =   "frmPersonal.frx":0038
         Style           =   1  'Graphical
         TabIndex        =   52
         Top             =   1200
         Width           =   780
      End
      Begin VB.CommandButton btnBuscar 
         Caption         =   "Buscar"
         Height          =   585
         Left            =   -68520
         Picture         =   "frmPersonal.frx":1286
         Style           =   1  'Graphical
         TabIndex        =   45
         Top             =   480
         Width           =   780
      End
      Begin VB.Frame Frame2 
         Height          =   1455
         Left            =   -74880
         TabIndex        =   28
         Top             =   360
         Width           =   6255
         Begin VB.TextBox txtBusNombre 
            Height          =   285
            Left            =   960
            TabIndex        =   50
            Top             =   360
            Width           =   2295
         End
         Begin VB.TextBox txtBusDocumento 
            Height          =   285
            Left            =   120
            TabIndex        =   48
            Top             =   960
            Width           =   2295
         End
         Begin VB.TextBox txtBusLegajo 
            Height          =   285
            Left            =   120
            TabIndex        =   36
            Top             =   360
            Width           =   735
         End
         Begin VB.TextBox txtmedida2 
            Height          =   285
            Left            =   6840
            TabIndex        =   35
            Top             =   4800
            Width           =   1695
         End
         Begin VB.TextBox txtmedida1 
            Height          =   285
            Left            =   1440
            TabIndex        =   34
            Top             =   3480
            Width           =   3135
         End
         Begin VB.ComboBox cmbpartedemotor 
            Height          =   315
            Left            =   6840
            TabIndex        =   33
            Top             =   4320
            Width           =   1695
         End
         Begin VB.ComboBox Combo1 
            Height          =   315
            Left            =   6840
            TabIndex        =   32
            Top             =   3360
            Width           =   1695
         End
         Begin VB.ComboBox cmbfabricante 
            DataField       =   "fabricante"
            Height          =   315
            Left            =   1680
            TabIndex        =   31
            Tag             =   "idfabricante"
            Top             =   4200
            Width           =   2655
         End
         Begin VB.ComboBox cmbmodelo 
            DataField       =   "modelo"
            Height          =   315
            Left            =   1440
            TabIndex        =   30
            Tag             =   "id"
            Top             =   4920
            Width           =   2655
         End
         Begin VB.TextBox txtBusApellido 
            Height          =   285
            Left            =   3360
            TabIndex        =   29
            Top             =   360
            Width           =   2415
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            Caption         =   "Nombre:"
            Height          =   195
            Left            =   960
            TabIndex        =   51
            Top             =   120
            Width           =   600
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Documento:"
            Height          =   195
            Left            =   120
            TabIndex        =   49
            Top             =   720
            Width           =   870
         End
         Begin VB.Label Label14 
            Caption         =   "Medida 2"
            Height          =   255
            Left            =   5760
            TabIndex        =   44
            Top             =   4800
            Width           =   855
         End
         Begin VB.Label Label11 
            Caption         =   "Medida 1"
            Height          =   255
            Left            =   480
            TabIndex        =   43
            Top             =   3480
            Width           =   735
         End
         Begin VB.Label Label12 
            Caption         =   "Parte de Motor"
            Height          =   255
            Left            =   5760
            TabIndex        =   42
            Top             =   4320
            Width           =   1095
         End
         Begin VB.Label Label13 
            Caption         =   "Combustible"
            Height          =   375
            Left            =   5880
            TabIndex        =   41
            Top             =   3360
            Width           =   975
         End
         Begin VB.Label Label16 
            Caption         =   "Modelo"
            Height          =   255
            Left            =   480
            TabIndex        =   40
            Top             =   4920
            Width           =   615
         End
         Begin VB.Label Label17 
            Caption         =   "Fabricante"
            Height          =   255
            Left            =   720
            TabIndex        =   39
            Top             =   4200
            Width           =   855
         End
         Begin VB.Label Label18 
            AutoSize        =   -1  'True
            Caption         =   "Legajo:"
            Height          =   195
            Left            =   120
            TabIndex        =   38
            Top             =   120
            Width           =   525
         End
         Begin VB.Label Label19 
            AutoSize        =   -1  'True
            Caption         =   "Apellido:"
            Height          =   195
            Left            =   3360
            TabIndex        =   37
            Top             =   120
            Width           =   600
         End
      End
      Begin VB.TextBox txtlegajo 
         DataField       =   "Id_Leg"
         Height          =   315
         Left            =   240
         TabIndex        =   19
         Top             =   1080
         Width           =   1695
      End
      Begin VB.TextBox txtApellido 
         DataField       =   "Apellido"
         Height          =   315
         Left            =   240
         TabIndex        =   18
         Top             =   1680
         Width           =   3495
      End
      Begin VB.TextBox txtNacimiento 
         DataField       =   "F_Nac"
         Height          =   315
         Left            =   240
         TabIndex        =   17
         Top             =   4200
         Width           =   1695
      End
      Begin VB.ComboBox cmbCargo 
         Height          =   315
         Left            =   840
         TabIndex        =   16
         Top             =   5400
         Visible         =   0   'False
         Width           =   2655
      End
      Begin VB.TextBox txtNombres 
         DataField       =   "Nombres"
         Height          =   315
         Left            =   240
         TabIndex        =   15
         Top             =   2280
         Width           =   3495
      End
      Begin VB.CheckBox chkActivo 
         Caption         =   "Activo"
         Height          =   255
         Left            =   2040
         TabIndex        =   14
         Top             =   1080
         Width           =   975
      End
      Begin VB.TextBox txtTipoDoc 
         DataField       =   "T_Doc"
         Height          =   315
         Left            =   3000
         TabIndex        =   13
         Top             =   2880
         Width           =   735
      End
      Begin VB.TextBox txtNroDoc 
         DataField       =   "Nro_Doc"
         Height          =   315
         Left            =   240
         TabIndex        =   12
         Top             =   2880
         Width           =   2655
      End
      Begin VB.TextBox txtCUIL 
         DataField       =   "CIUL"
         Height          =   315
         Left            =   240
         TabIndex        =   11
         Top             =   3480
         Width           =   2655
      End
      Begin VB.CommandButton btnComandos 
         Caption         =   "Guardar"
         Height          =   375
         Index           =   3
         Left            =   5880
         TabIndex        =   10
         Top             =   3480
         Width           =   855
      End
      Begin VB.CommandButton btnComandos 
         Caption         =   "Modificar"
         Height          =   375
         Index           =   0
         Left            =   5880
         TabIndex        =   9
         Top             =   1560
         Width           =   855
      End
      Begin VB.CommandButton btnComandos 
         Caption         =   "<<"
         Height          =   375
         Index           =   5
         Left            =   240
         TabIndex        =   8
         Top             =   4680
         Width           =   495
      End
      Begin VB.CommandButton btnComandos 
         Caption         =   "Alta"
         Height          =   375
         Index           =   1
         Left            =   5880
         TabIndex        =   7
         Top             =   2040
         Width           =   855
      End
      Begin VB.CommandButton btnComandos 
         Caption         =   "Baja"
         Height          =   375
         Index           =   2
         Left            =   5880
         TabIndex        =   6
         Top             =   2520
         Width           =   855
      End
      Begin VB.CommandButton btnComandos 
         Caption         =   "Cancelar"
         Height          =   375
         Index           =   4
         Left            =   5880
         TabIndex        =   5
         Top             =   3960
         Width           =   855
      End
      Begin VB.CommandButton btnComandos 
         Caption         =   "<"
         Height          =   375
         Index           =   6
         Left            =   720
         TabIndex        =   4
         Top             =   4680
         Width           =   495
      End
      Begin VB.CommandButton btnComandos 
         Caption         =   ">"
         Height          =   375
         Index           =   7
         Left            =   1200
         TabIndex        =   3
         Top             =   4680
         Width           =   495
      End
      Begin VB.CommandButton btnComandos 
         Caption         =   ">>"
         Height          =   375
         Index           =   8
         Left            =   1680
         TabIndex        =   2
         Top             =   4680
         Width           =   495
      End
      Begin VB.CommandButton btnABMEquiposCategorias 
         Caption         =   "..."
         Height          =   315
         Left            =   2640
         TabIndex        =   1
         Top             =   5400
         Visible         =   0   'False
         Width           =   315
      End
      Begin MSDataGridLib.DataGrid DataGrid1 
         Height          =   3015
         Left            =   -74880
         TabIndex        =   46
         Top             =   1920
         Width           =   7215
         _ExtentX        =   12726
         _ExtentY        =   5318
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
         Left            =   -74520
         Top             =   6000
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
      Begin VB.Label Label15 
         Caption         =   "Label9"
         DataField       =   "Id_Leg"
         DataSource      =   "AdoControlBus"
         Height          =   255
         Left            =   -74520
         TabIndex        =   47
         Top             =   6720
         Width           =   2055
      End
      Begin VB.Label Label1 
         Caption         =   "Legajo"
         Height          =   315
         Left            =   240
         TabIndex        =   27
         Top             =   840
         Width           =   1215
      End
      Begin VB.Label Label2 
         Caption         =   "Apellido"
         Height          =   315
         Left            =   240
         TabIndex        =   26
         Top             =   1440
         Width           =   1215
      End
      Begin VB.Label Label3 
         Caption         =   "Cargo"
         Height          =   315
         Left            =   840
         TabIndex        =   25
         Top             =   5400
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.Label Label4 
         Caption         =   "Fecha Nacimiento"
         Height          =   315
         Left            =   240
         TabIndex        =   24
         Top             =   3960
         Width           =   1455
      End
      Begin VB.Label Label5 
         Caption         =   "Nombre"
         Height          =   315
         Left            =   240
         TabIndex        =   23
         Top             =   2040
         Width           =   1215
      End
      Begin VB.Label Label6 
         Caption         =   "Tipo Doc"
         Height          =   315
         Left            =   3000
         TabIndex        =   22
         Top             =   2640
         Width           =   735
      End
      Begin VB.Label Label7 
         Caption         =   "Nº Documento"
         Height          =   315
         Left            =   240
         TabIndex        =   21
         Top             =   2640
         Width           =   1215
      End
      Begin VB.Label Label8 
         Caption         =   "Nº CUIL"
         Height          =   315
         Left            =   240
         TabIndex        =   20
         Top             =   3240
         Width           =   1215
      End
   End
End
Attribute VB_Name = "frmPersonal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim lInEdit As Boolean
Dim lFirstActivate As Boolean


Dim Db As New ADODB.Connection
Dim rsEmp As New ADODB.Recordset


Private Sub btnBuscar_Click()

Dim ssql As String
    
    MousePointer = vbHourglass
    
    ssql = ""
    
    
    
    
    
    'If Len(Trim$(Me.txt)) > 0 Then
    '    ssql = " trim(Ucase(Id_Leg)) LIKE '%" & UCase(Me.txtBusLegajo.Text) & "%' "
    'End If
    
    
    If Len(Trim$(Me.txtBusNombre.Text)) > 0 Then
        ssql = IIf(Len(ssql) > 0, ssql & " AND ", "")
        ssql = ssql & " TRIM(UCASE(Nombres)) LIKE   '%" & UCase(Trim(Me.txtBusNombre.Text)) & "%'"
    End If
    
    
    If Len(Trim$(Me.txtBusApellido.Text)) > 0 Then
        ssql = IIf(Len(ssql) > 0, ssql & " AND ", "")
        ssql = ssql & " TRIM(UCASE(Apellido)) LIKE   '%" & UCase(Trim(Me.txtBusApellido.Text)) & "%'"
    End If
    
    
    
    
    
    
    
    
    
    
    
    
    
    
    
    
    
    
    'If Len(Trim$(Me.txtBusCodigo.Text)) > 0 Then
    '    sSql = " trim(Ucase(Id_Leg)) LIKE %" & UCase(Me.txtBusCodigo.Text) & "% "
    'End If
    
    
    
    
    
    
    'If Len(Trim$(Me.txtBusDescripcion.Text)) > 0 Then
    '    sSql = IIf(Len(sSql) > 0, sSql & " AND ", "")
    '    sSql = sSql & " TRIM(UCASE(Nomb)) LIKE   '%" & UCase(Trim(Me.txtBusDescripcion.Text)) & "%'"
    'End If
    
    
    
    
    'AdoControlBus.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0; " & _
                                     "Data Source=" & sPathBase & "\base.mdb; " & _
                                     "Persist Security Info=False"
    
    
    
    
    
    AdoControlBus.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0; " & _
                                      Connect
    
    
    
'Function Connect() As String
'  Connect = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source= " & App.Path & "\tejada.mdb;Persist Security Info=False"
'End Function

    
    
    
    
    'Me.AdoControlBus.RecordSource = "SELECT Proveedores.Cod_Pro, Proveedores.Nomb, Proveedores.CIUT, Proveedores.Domicilio, Proveedores.Localidad " & _
                                    "FROM Proveedores " & IIf(Len(sSql) > 0, " WHERE " & sSql, "") & " ORDER BY Proveedores.Nomb  "

    
    
    
    
    
    
    
    
    Me.AdoControlBus.RecordSource = " SELECT Vendedor.Codigo, Vendedor.Nombre, Vendedor.Apellido " & _
                                    " FROM Vendedor  " & IIf(Len(ssql) > 0, " WHERE " & ssql, "") & " ORDER BY  Vendedor.Codigo  "
    
    
    
    
    
    
    
    
    
    
    AdoControlBus.Refresh
    Set DataGrid1.DataSource = AdoControlBus.Recordset
    
    'DataGrid1.Columns(0).Width = 0
    
    DataGrid1.Columns(0).Width = 1000 ' codigo
    DataGrid1.Columns(1).Width = 2400 ' nombre
    DataGrid1.Columns(2).Width = 1400  ' apellido
    
    MousePointer = vbNormal
    
    
    DataGrid1.Col = 1
    DataGrid1.SetFocus




End Sub

Private Sub btnComandos_Click(Index As Integer)
    Select Case Index
        Case MODIFICAR
            If ADOEdit(rsEmp) Then
                EnableEdit True
            End If
        
        Case ALTA
            If ADONew(rsEmp) Then
                ResetData
                EnableEdit True
            End If
            
        Case BAJA
            If ADODel(rsEmp) Then
            End If
            
        Case GUARDAR
            GuardarRegistro
            If ADOSave(rsEmp) Then
                EnableEdit False
            End If
       
        Case CANCELAR
            If lInEdit Then
                ADOCancel rsEmp
                EnableEdit False
                MostrarRegistro
            Else
                Unload Me
            End If
        
        Case MOVFIRST
            If ADOFirst(rsEmp) Then
                MostrarRegistro
            End If
        
        Case MOVPREV
            If ADOPrev(rsEmp) Then
                MostrarRegistro
            End If
        
        Case MOVNEXT
            If ADONext(rsEmp) Then
                MostrarRegistro
            End If
        
        Case MOVLAST
            If ADOLast(rsEmp) Then
                MostrarRegistro
            End If
    End Select

End Sub

Private Sub DataGrid1_DblClick()

rsEmp.Close

rsEmp.Open " SELECT * From Empleados Where  Empleados.Id_Leg  = '" & Me.Label15.Caption & "' ORDER BY Empleados.Apellido ", sConBDSolicitudes, adOpenDynamic, adLockOptimistic





Call MostrarRegistro

Me.SSTab1.Tab = 0


rsEmp.Close
'sRs.Open "SELECT * FROM Proveedores  ORDER BY  Cod_Pro ", sConBDSolicitudes, adOpenDynamic, adLockOptimistic


rsEmp.Open " SELECT * From Empleados ORDER BY Empleados.Apellido ", sConBDSolicitudes, adOpenDynamic, adLockOptimistic







End Sub

Private Sub DataGrid1_KeyPress(KeyAscii As Integer)

If KeyAscii = vbKeyReturn Then
    rsEmp.Close
    rsEmp.Open " SELECT * From Empleados Where  Empleados.Id_Leg  = '" & Me.Label15.Caption & "' ORDER BY Empleados.Apellido ", sConBDSolicitudes, adOpenDynamic, adLockOptimistic

    Call MostrarRegistro
    Me.SSTab1.Tab = 0
    rsEmp.Close
    
    rsEmp.Open " SELECT * From Empleados ORDER BY Empleados.Apellido ", sConBDSolicitudes, adOpenDynamic, adLockOptimistic

End If


End Sub

Private Sub Form_Activate()
    If lFirstActivate Then
        lFirstActivate = False
        EnableEdit False
        LoadComboCargos cmbCargo
        
        MostrarRegistro
    End If
End Sub

Private Sub Form_Load()
    lFirstActivate = True
    CenterWin Me
    ''CONEXION TABLA
    
    
    
   ' CenterWin Me
'Set Conn = New ADODB.Connection
'Conn.ConnectionString = Connect
'Conn.Open
'Set rstInsumos = New ADODB.Recordset
'rstInsumos.Open tipoinsumos, Conn, adOpenDynamic, adLockOptimistic

    
    
    Db.Open sConBDSolicitudes
    rsEmp.Open "SELECT * FROM Empleados ORDER BY Apellido,nombres", Db, adOpenKeyset, adLockOptimistic, adCmdText
    Call PieDeFormulario(Me)
End Sub

Private Sub EnableEdit(lEdit As Boolean)
    lInEdit = lEdit
    
    txtlegajo.Enabled = lEdit
    txtApellido.Enabled = lEdit
    txtNombres.Enabled = lEdit
    txtTipoDoc.Enabled = lEdit
    txtNroDoc.Enabled = lEdit
    txtCUIL.Enabled = lEdit
    txtNacimiento.Enabled = lEdit
    cmbCargo.Enabled = lEdit
    chkActivo.Enabled = lEdit
    

    'HABILITAR - DESHABILITAR COMANDOS
    btnComandos(MODIFICAR).Enabled = Not lEdit                          'Modificar
    btnComandos(ALTA).Enabled = Not lEdit                               'Alta
    btnComandos(BAJA).Enabled = Not lEdit                               'Baja
    btnComandos(GUARDAR).Enabled = lEdit                                'Guardar
    btnComandos(CANCELAR).Caption = IIf(lEdit, "Cancelar", "Cerrar")    'Cancelar
    
    btnComandos(MOVFIRST).Enabled = Not lEdit     '<<
    btnComandos(MOVPREV).Enabled = Not lEdit      ' <
    btnComandos(MOVNEXT).Enabled = Not lEdit      ' >
    btnComandos(MOVLAST).Enabled = Not lEdit      '>>
End Sub

Private Sub Form_Unload(Cancel As Integer)
    On Error Resume Next
    rsEmp.Close
    Db.Close
End Sub

Private Sub GuardarRegistro()
    rsEmp!Id_Leg = txtlegajo.Text
    rsEmp!Apellido = txtApellido.Text
    rsEmp!Nombres = txtNombres.Text
    rsEmp!T_doc = txtTipoDoc.Text
    rsEmp!nro_doc = txtNroDoc.Text
    rsEmp!ciul = txtCUIL.Text
    rsEmp!f_Nac = txtNacimiento.Text
    'cmbCargo.Text = ""
    rsEmp!V = (chkActivo.Value = 1)
End Sub

Private Sub MostrarRegistro()
    txtlegajo.Text = rsEmp!Id_Leg
    txtApellido.Text = IIf(IsNull(rsEmp!Apellido), "", rsEmp!Apellido)
    txtNombres.Text = IIf(IsNull(rsEmp!Nombres), "", rsEmp!Nombres)
    txtTipoDoc.Text = IIf(IsNull(rsEmp!T_doc), "", rsEmp!T_doc)
    txtNroDoc.Text = IIf(IsNull(rsEmp!nro_doc), "", rsEmp!nro_doc)
    txtCUIL.Text = IIf(IsNull(rsEmp!ciul), "", rsEmp!ciul)
    txtNacimiento.Text = IIf(IsNull(rsEmp!f_Nac), "", rsEmp!f_Nac)
    cmbCargo.Text = ""
    chkActivo.Value = IIf(rsEmp!V, 1, 0)
End Sub

Private Sub ResetData()
    txtlegajo.Text = ""
    txtApellido.Text = ""
    txtNombres.Text = ""
    txtTipoDoc.Text = ""
    txtNroDoc.Text = ""
    txtCUIL.Text = ""
    txtNacimiento.Text = ""
    cmbCargo.Text = ""
    chkActivo.Value = 1
End Sub








