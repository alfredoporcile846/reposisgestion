VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmInsumos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Insumos"
   ClientHeight    =   6750
   ClientLeft      =   1410
   ClientTop       =   2730
   ClientWidth     =   10290
   Icon            =   "frmInsumos.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   MouseIcon       =   "frmInsumos.frx":0442
   Picture         =   "frmInsumos.frx":0884
   ScaleHeight     =   6750
   ScaleWidth      =   10290
   Begin TabDlg.SSTab SSTab1 
      Height          =   6495
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   10125
      _ExtentX        =   17859
      _ExtentY        =   11456
      _Version        =   393216
      Style           =   1
      Tabs            =   2
      TabHeight       =   520
      TabCaption(0)   =   "Datos"
      TabPicture(0)   =   "frmInsumos.frx":0CC6
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Frame1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Frame3"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Framecomandos"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).ControlCount=   3
      TabCaption(1)   =   "Busqueda"
      TabPicture(1)   =   "frmInsumos.frx":0CE2
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "lblbusid"
      Tab(1).Control(1)=   "AdoControlBus"
      Tab(1).Control(2)=   "DataGrid1"
      Tab(1).Control(3)=   "Frame2"
      Tab(1).ControlCount=   4
      Begin VB.Frame Framecomandos 
         Height          =   495
         Left            =   240
         TabIndex        =   40
         Top             =   360
         Width           =   1935
         Begin VB.CommandButton MOVERS 
            Height          =   315
            Index           =   2
            Left            =   1020
            Picture         =   "frmInsumos.frx":0CFE
            Style           =   1  'Graphical
            TabIndex        =   44
            ToolTipText     =   "Proximo registro"
            Top             =   130
            Width           =   435
         End
         Begin VB.CommandButton MOVERS 
            Height          =   315
            Index           =   0
            Left            =   60
            Picture         =   "frmInsumos.frx":0E48
            Style           =   1  'Graphical
            TabIndex        =   43
            ToolTipText     =   "Primer registro"
            Top             =   130
            Width           =   435
         End
         Begin VB.CommandButton MOVERS 
            Height          =   315
            Index           =   3
            Left            =   1440
            Picture         =   "frmInsumos.frx":0F92
            Style           =   1  'Graphical
            TabIndex        =   42
            ToolTipText     =   "Ultimo registro"
            Top             =   130
            Width           =   435
         End
         Begin VB.CommandButton MOVERS 
            Height          =   315
            Index           =   1
            Left            =   480
            Picture         =   "frmInsumos.frx":10DC
            Style           =   1  'Graphical
            TabIndex        =   41
            ToolTipText     =   "Anterior registro"
            Top             =   130
            Width           =   435
         End
      End
      Begin VB.Frame Frame3 
         Height          =   5415
         Left            =   240
         TabIndex        =   13
         Top             =   840
         Width           =   8415
         Begin VB.CheckBox checkinsumoactivo 
            Caption         =   "Activo"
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
            Left            =   3840
            TabIndex        =   35
            Top             =   240
            Width           =   1095
         End
         Begin VB.TextBox txtobservaciones 
            DataField       =   "Apellido"
            Height          =   795
            Left            =   1440
            TabIndex        =   31
            Top             =   2040
            Width           =   6855
         End
         Begin VB.PictureBox Picture1 
            Height          =   2055
            Left            =   120
            ScaleHeight     =   1995
            ScaleWidth      =   8115
            TabIndex        =   30
            Top             =   3240
            Width           =   8175
            Begin VB.CommandButton btnAgregarproveedor 
               Caption         =   "Agregar"
               Height          =   375
               Left            =   7080
               TabIndex        =   37
               Top             =   120
               Width           =   975
            End
            Begin VB.CommandButton btnQuitarproveedor 
               Caption         =   "Quitar"
               Height          =   375
               Left            =   7080
               TabIndex        =   36
               Top             =   600
               Width           =   975
            End
            Begin MSFlexGridLib.MSFlexGrid Grid 
               Height          =   1695
               Left            =   120
               TabIndex        =   34
               Top             =   120
               Width           =   6855
               _ExtentX        =   12091
               _ExtentY        =   2990
               _Version        =   393216
            End
         End
         Begin VB.TextBox txtptodepedido 
            DataField       =   "Apellido"
            Height          =   315
            Left            =   4560
            TabIndex        =   20
            Top             =   960
            Width           =   1455
         End
         Begin VB.TextBox txtcantidad 
            DataField       =   "Apellido"
            Height          =   315
            Left            =   1440
            TabIndex        =   19
            Top             =   1320
            Width           =   1695
         End
         Begin VB.TextBox txtminimocantidad 
            DataField       =   "Apellido"
            Height          =   315
            Left            =   1440
            TabIndex        =   18
            Top             =   960
            Width           =   1695
         End
         Begin VB.TextBox txtcodigo 
            DataField       =   "Nombres"
            Height          =   315
            Left            =   1440
            TabIndex        =   17
            Top             =   240
            Width           =   2175
         End
         Begin VB.TextBox txtdescripcion 
            DataField       =   "Apellido"
            Height          =   315
            Left            =   1440
            TabIndex        =   16
            Top             =   600
            Width           =   6855
         End
         Begin VB.TextBox txtpreciovta 
            DataField       =   "Apellido"
            Height          =   315
            Left            =   4560
            TabIndex        =   15
            Top             =   1320
            Width           =   1455
         End
         Begin VB.ComboBox cmbunidades 
            Height          =   315
            Left            =   1440
            TabIndex        =   14
            Text            =   "cmbunidades"
            Top             =   1680
            Width           =   1695
         End
         Begin VB.Label Label1 
            Caption         =   "Proveedores:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   120
            TabIndex        =   33
            Top             =   2880
            Width           =   1815
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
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
            Left            =   60
            TabIndex        =   32
            Top             =   2040
            Width           =   1200
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Unidad:"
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
            Left            =   60
            TabIndex        =   27
            Top             =   1680
            Width           =   1200
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Pto. Pedido"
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
            Left            =   3120
            TabIndex        =   26
            Top             =   960
            Width           =   1200
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Cantidad:"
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
            Left            =   60
            TabIndex        =   25
            Top             =   1320
            Width           =   1200
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Minimo:"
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
            Left            =   60
            TabIndex        =   24
            Top             =   960
            Width           =   1200
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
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
            Left            =   60
            TabIndex        =   23
            Top             =   285
            Width           =   1200
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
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
            Left            =   60
            TabIndex        =   22
            Top             =   600
            Width           =   1200
         End
         Begin VB.Label Label18 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Precio Vta."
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
            Left            =   3120
            TabIndex        =   21
            Top             =   1320
            Width           =   1200
         End
      End
      Begin VB.Frame Frame1 
         Height          =   5415
         Left            =   8760
         TabIndex        =   6
         Top             =   840
         Width           =   1095
         Begin VB.CommandButton btnCancelar 
            Cancel          =   -1  'True
            Caption         =   "Cerrar"
            Height          =   600
            Left            =   120
            Picture         =   "frmInsumos.frx":1226
            Style           =   1  'Graphical
            TabIndex        =   11
            Top             =   2640
            Width           =   870
         End
         Begin VB.CommandButton btnGuardar 
            Caption         =   "Guardar"
            Height          =   600
            Left            =   120
            Picture         =   "frmInsumos.frx":1370
            Style           =   1  'Graphical
            TabIndex        =   10
            Top             =   2040
            Width           =   870
         End
         Begin VB.CommandButton btnModificacion 
            Caption         =   "Modificar"
            Height          =   600
            Left            =   120
            Picture         =   "frmInsumos.frx":14BA
            Style           =   1  'Graphical
            TabIndex        =   9
            Top             =   840
            Width           =   870
         End
         Begin VB.CommandButton btnBaja 
            Caption         =   "Eliminar"
            Height          =   600
            Left            =   120
            Picture         =   "frmInsumos.frx":1604
            Style           =   1  'Graphical
            TabIndex        =   8
            Top             =   1440
            Width           =   870
         End
         Begin VB.CommandButton btnAlta 
            Caption         =   "Alta"
            Height          =   600
            Left            =   120
            Picture         =   "frmInsumos.frx":174E
            Style           =   1  'Graphical
            TabIndex        =   7
            Top             =   240
            Width           =   870
         End
         Begin VB.Label lblFlato 
            BackStyle       =   0  'Transparent
            Height          =   255
            Left            =   7200
            TabIndex        =   12
            Top             =   480
            Width           =   975
         End
      End
      Begin VB.Frame Frame2 
         Height          =   975
         Left            =   -74760
         TabIndex        =   1
         Top             =   360
         Width           =   9615
         Begin VB.CommandButton Command1 
            Height          =   585
            Left            =   7800
            Picture         =   "frmInsumos.frx":1CD8
            Style           =   1  'Graphical
            TabIndex        =   39
            Top             =   240
            Width           =   780
         End
         Begin VB.CommandButton btnBuscar 
            Caption         =   "Buscar"
            Height          =   585
            Left            =   8640
            Picture         =   "frmInsumos.frx":2F26
            Style           =   1  'Graphical
            TabIndex        =   38
            Top             =   240
            Width           =   780
         End
         Begin VB.TextBox txtBusdescripcion 
            Height          =   285
            Left            =   1440
            TabIndex        =   3
            Top             =   480
            Width           =   5535
         End
         Begin VB.TextBox txtbuscodigo 
            Height          =   285
            Left            =   120
            TabIndex        =   2
            Top             =   480
            Width           =   1215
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
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Codigo:"
            Height          =   195
            Left            =   120
            TabIndex        =   4
            Top             =   240
            Width           =   540
         End
      End
      Begin MSDataGridLib.DataGrid DataGrid1 
         Height          =   4695
         Left            =   -74760
         TabIndex        =   28
         Top             =   1440
         Width           =   9615
         _ExtentX        =   16960
         _ExtentY        =   8281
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
         Left            =   -74880
         Top             =   6240
         Visible         =   0   'False
         Width           =   1320
         _ExtentX        =   2328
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
      Begin VB.Label lblbusid 
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Label9"
         DataField       =   "ID"
         DataSource      =   "AdoControlBus"
         Height          =   255
         Left            =   -73440
         TabIndex        =   29
         Top             =   6240
         Visible         =   0   'False
         Width           =   6255
      End
   End
End
Attribute VB_Name = "frmInsumos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False



Option Explicit

Dim lInEdit As Boolean
Dim lFirstActivate As Boolean


Dim conn As New ADODB.Connection
Dim rsInsumos As New ADODB.Recordset
Dim modif As Boolean

Dim Id As Long





Private Sub btnAgregarproveedor_Click()
    frmProveedores.Show vbModal
End Sub

Private Sub btnAlta_Click()
modif = False
EnableEdit True
Call limpiarcontroles
cmbunidades.Clear
Call unidades

    
    
    



End Sub

Private Sub btnBaja_Click()
    
Dim ssql As String
    
    ssql = " DELETE *  From insumosxproveedor WHERE  insumosxproveedor.codinsumo= " & Id
    conn.Execute ssql
    
    rsInsumos.Close
    rsInsumos.Open " SELECT *  From INSUMOS WHERE ID = " & Id, conn, adOpenDynamic, adLockOptimistic
    If (rsInsumos.BOF And rsInsumos.EOF) = False Then
        rsInsumos.Delete
    End If
    Call limpiarcontroles
    rsInsumos.Close
    rsInsumos.Open " SELECT  * From INSUMOS ORDER BY INSUMOS.DESC ", conn, adOpenDynamic, adLockOptimistic
    If (rsInsumos.BOF And rsInsumos.EOF) = False Then
        rsInsumos.MoveFirst
    End If
    Call MostrarRegistro
    Call busquedavista

    
        
        
End Sub

Private Sub btnBuscar_Click()
    Call busquedavista
End Sub

Private Sub btnCancelar_Click()
If lInEdit Then
    modif = False
    ADOCancel rsInsumos
    EnableEdit False
    Call MostrarRegistro
    
Else
    Unload Me
End If


End Sub




Private Sub btnGuardar_Click()




    Dim sMsg As String
    
    
    If modif = False Then
        If altaduplicadoSN(Me.txtCodigo.Text) = True Then
            MsgBox "El codigo ingresado ya existe ", vbInformation, "Atencion"
            Exit Sub
        End If
    End If
    
    
    sMsg = ""
    
    
    If Not Len(Trim$(txtCodigo.Text)) > 0 Then
        sMsg = sMsg & Chr(13) & "- Codigo "
    End If
    
    
    If Not Len(Trim$(txtDescripcion.Text)) > 0 Then
        sMsg = sMsg & Chr(13) & "- Descripcion "
    End If
    
    If Not Len(Trim$(cmbunidades.Text)) > 0 Then
        sMsg = sMsg & Chr(13) & "- Unidad "
    End If
    
    
    If sMsg <> "" Then
        sMsg = "Faltan  datos " & sMsg
        MsgBox sMsg, vbInformation, "Atencion"
        Exit Sub
    Else
        Call GuardarRegistro
        Call SavegridPROVEEDORESXINSUMOS
        EnableEdit False
    End If
    
    
    
    
    If modif = True Then
        rsInsumos.Close
        rsInsumos.Open " SELECT  * From INSUMOS ORDER BY INSUMOS.DESC ", conn, adOpenDynamic, adLockOptimistic
    Else
        MsgBox "Insumo Ingresado correctamente ", vbInformation
    End If







End Sub

Private Sub btnModificacion_Click()

modif = True
EnableEdit True






End Sub

Private Sub btnQuitarproveedor_Click()


Dim strMsg As String
Dim nDesp As Long
Dim nDesp2 As Long


If Me.Grid.Rows - 1 >= 1 Then

For nDesp = 1 To Grid.Cols - 1
    Grid.TextMatrix(Grid.RowSel, nDesp) = ""
Next
    
For nDesp2 = 1 To Grid.Rows - 1
    If Grid.TextMatrix(nDesp2, 3) = "" Then
        If nDesp2 + 1 <= Grid.Rows - 1 Then
            If Grid.TextMatrix(nDesp2 + 1, 3) <> "" Then
                For nDesp = 1 To Grid.Cols - 1
                    Grid.TextMatrix(nDesp2, nDesp) = Grid.TextMatrix(nDesp2 + 1, nDesp)
                    Grid.TextMatrix(nDesp2 + 1, nDesp) = ""
                Next nDesp
            End If
        End If
    End If
Next nDesp2

Me.Grid.Rows = Me.Grid.Rows - 1
Call numerargrid

End If


End Sub

Private Sub cmbunidades_KeyPress(KeyAscii As Integer)

KeyAscii = 0


End Sub

Private Sub Command1_Click()
    
    txtBusCodigo.Text = ""
    Me.txtBusDescripcion.Text = ""
    Call busquedavista

End Sub

Private Sub DataGrid1_DblClick()


rsInsumos.Close
rsInsumos.Open " SELECT *  From INSUMOS WHERE  ID = " & Int(Me.lblbusid.Caption), conn, adOpenDynamic, adLockOptimistic
Call limpiarcontroles
Call MostrarRegistro
Me.SSTab1.Tab = 0
rsInsumos.Close
rsInsumos.Open " SELECT  * From INSUMOS ORDER BY INSUMOS.DESC ", conn, adOpenDynamic, adLockOptimistic



'Call limpiarcontroles
'Call unidades
'RSinsumos.Find " Codigo = " & Int(lblcodigovendedor.Caption)
'Call MostrarRegistro
'Me.SSTab1.Tab = 0
'RSinsumos.Requery


End Sub

Private Sub DataGrid1_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
    rsInsumos.Close
    rsInsumos.Open " SELECT *  From INSUMOS WHERE  ID = " & Int(Me.lblbusid.Caption), conn, adOpenDynamic, adLockOptimistic
    Call limpiarcontroles
    Call MostrarRegistro
    Me.SSTab1.Tab = 0
    rsInsumos.Close
    rsInsumos.Open " SELECT  * From INSUMOS ORDER BY INSUMOS.DESC ", conn, adOpenDynamic, adLockOptimistic
End If

End Sub

Private Sub Form_Activate()
    If lFirstActivate Then
        lFirstActivate = False
        EnableEdit False
    End If
End Sub

Private Sub Form_Load()
    lFirstActivate = True
    CenterWin Me
    
    Set conn = New ADODB.Connection
    conn.ConnectionString = Connect
    conn.Open
    
    
    Set rsInsumos = New ADODB.Recordset
    Call unidades
    Call ConfGrid

    rsInsumos.Open " SELECT  * From INSUMOS ORDER BY INSUMOS.DESCRIPCION ", conn, adOpenDynamic, adLockOptimistic
    If (rsInsumos.BOF And rsInsumos.EOF) = False Then
        rsInsumos.MoveFirst
    End If
    Call MostrarRegistro
    

    Call PieDeFormulario(Me)
End Sub

Private Sub EnableEdit(lEdit As Boolean)
    lInEdit = lEdit
    
    
    
    'Me.Lblcodvendedor.Enabled = lEdit
    
    'txtApellido.Enabled = lEdit
    'txtNombres.Enabled = lEdit
    
    'txtdomicilio
    'txtlocalidad
    'txtcodigopostal
    'txttelefono
    'txtcomision
    
    
    Framecomandos.Enabled = Not lEdit
    
    
    Frame3.Enabled = lEdit
    
    
    
    Me.SSTab1.TabVisible(1) = Not lEdit

    
    
        
        
    Me.btnAlta.Enabled = Not lEdit
    Me.btnBaja.Enabled = Not lEdit
    Me.btnModificacion.Enabled = Not lEdit
    Me.btnGuardar.Enabled = lEdit
    Me.btnCancelar.Caption = IIf(lEdit, "Cancelar", "Cerrar")
    
    
    
    
    
    
    
    
    
    'btnComandos(MOVFIRST).Enabled = Not lEdit     '<<
    'btnComandos(MOVPREV).Enabled = Not lEdit      ' <
    'btnComandos(MOVNEXT).Enabled = Not lEdit      ' >
    'btnComandos(MOVLAST).Enabled = Not lEdit      '>>




End Sub

Private Sub Form_Unload(Cancel As Integer)
    On Error Resume Next
    rsInsumos.Close
    conn.Close
    
End Sub

Private Sub GuardarRegistro()


If modif = False Then
    rsInsumos.AddNew
    
    


Else
    rsInsumos.Close
    rsInsumos.Open " SELECT *  From INSUMOS WHERE  ID  = " & Id, conn, adOpenDynamic, adLockOptimistic

End If



'txtcodigo.Text = ""
'txtdescripcion.Text = ""
'txtcantidad.Text = "0"
'txtpreciovta.Text = "0"
'txtminimocantidad.Text = "0"
'txtptodepedido.Text = "0"
'cmbunidades.Text = ""
'txtobservaciones.Text = ""


        'ID
        'CODIGO
        'Desc
        'CANTIDAD
        'PRECIO
        'LLEVA
        'MINIMO
        'PTOPED
        'PEDIDOS
        'PEDIDOSCUMPLI
        'UNIDADES
        'NOVAINFO
        'Exist_inic
        'Inactivo




Id = rsInsumos.Fields("ID").Value


If Not Len(Trim$(Me.txtCodigo.Text)) = 0 Then
    rsInsumos.Fields("CODIGO").Value = txtCodigo.Text
End If

If Not Len(Trim$(Me.txtDescripcion.Text)) = 0 Then
    rsInsumos.Fields("Desc").Value = Me.txtDescripcion.Text
End If

If Not Len(Trim$(Me.txtcantidad.Text)) = 0 Then
    rsInsumos.Fields("CANTIDAD").Value = Me.txtcantidad.Text
End If

If Not Len(Trim$(Me.txtpreciovta.Text)) = 0 Then
    rsInsumos.Fields("PRECIO").Value = Me.txtpreciovta.Text
End If

If Not Len(Trim$(Me.txtminimocantidad.Text)) = 0 Then
    rsInsumos.Fields("MINIMO").Value = Me.txtminimocantidad.Text
End If

If Not Len(Trim$(Me.txtptodepedido.Text)) = 0 Then
    rsInsumos.Fields("PTOPED").Value = Me.txtptodepedido.Text
End If

If Not Len(Trim$(Me.cmbunidades.Text)) = 0 Then
    rsInsumos.Fields("UNIDADES").Value = Me.cmbunidades.Text
End If

If Not Len(Trim$(txtobservaciones.Text)) = 0 Then
    rsInsumos.Fields("Ob").Value = Me.txtobservaciones.Text
End If

If Me.checkinsumoactivo.Value = 1 Then
    rsInsumos.Fields("Activo").Value = True
Else
    rsInsumos.Fields("Activo").Value = False
End If



rsInsumos.Update


End Sub

Private Sub MostrarRegistro()
    
    
    If (rsInsumos.BOF And rsInsumos.EOF) = False Then
        
        
        'Lblidinsumo.Caption = rsInsumos.Fields("ID").Value
        
        
        
        Id = rsInsumos.Fields("ID").Value
        
        
        'ID
        'CODIGO
        'Desc
        'CANTIDAD
        'PRECIO
        'LLEVA
        'MINIMO
        'PTOPED
        'PEDIDOS
        'PEDIDOSCUMPLI
        'UNIDADES
        'NOVAINFO
        'Exist_inic
        'Inactivo
        
        
        If IsNull(rsInsumos.Fields("CODIGO").Value) = False Then
             Me.txtCodigo.Text = rsInsumos.Fields("CODIGO").Value
        End If
        
        If IsNull(rsInsumos.Fields("Descripcion").Value) = False Then
             Me.txtDescripcion.Text = rsInsumos.Fields("Descripcion").Value
        End If
        
        If IsNull(rsInsumos.Fields("CANTIDAD").Value) = False Then
            Me.txtcantidad.Text = rsInsumos.Fields("CANTIDAD").Value
        End If
        
        If IsNull(rsInsumos.Fields("PRECIO").Value) = False Then
            Me.txtpreciovta.Text = rsInsumos.Fields("PRECIO").Value
        End If
        
        If IsNull(rsInsumos.Fields("MINIMO").Value) = False Then
            Me.txtminimocantidad.Text = rsInsumos.Fields("MINIMO").Value
        End If
        
        If IsNull(rsInsumos.Fields("PTOPED").Value) = False Then
            Me.txtptodepedido.Text = rsInsumos.Fields("PTOPED").Value
        
        End If
        
        If IsNull(rsInsumos.Fields("UNIDADES").Value) = False Then
            Me.cmbunidades.Text = rsInsumos.Fields("UNIDADES").Value
        End If
        
        If IsNull(rsInsumos.Fields("Ob").Value) = False Then
            Me.txtobservaciones.Text = rsInsumos.Fields("Ob").Value
        End If
        
        If rsInsumos.Fields("Activo").Value = True Then
            Me.checkinsumoactivo.Value = 1
        Else
            Me.checkinsumoactivo.Value = 0
        End If
        
        Call ConfGrid
        Call cargogrilproveeXinsumos
    
    
    
    End If
    
End Sub





Private Sub limpiarcontroles()
txtCodigo.Text = ""
txtDescripcion.Text = ""
txtcantidad.Text = "0"
txtpreciovta.Text = "0"
txtminimocantidad.Text = "0"
txtptodepedido.Text = "0"
txtobservaciones.Text = ""
Call ConfGrid
End Sub








Private Function unidades()

Dim rs As New ADODB.Recordset
rs.Open " SELECT unidades.Descripcion From unidades ORDER BY unidades.Descripcion ", conn, adLockOptimistic
rs.Requery
If (rs.BOF And rs.EOF) = False Then
    rs.MoveFirst
    Do While Not rs.EOF
        Me.cmbunidades.AddItem rs.Fields("Descripcion").Value
        rs.MoveNext
    Loop
End If
rs.Close

End Function



Private Function busquedavista()

Dim ssql As String
    
    MousePointer = vbHourglass
    
    ssql = ""
    
    If Len(Trim$(Me.txtBusCodigo.Text)) > 0 Then
        ssql = "   CODIGO like '%" & txtBusCodigo.Text & "%'"
    End If
    
    
    
    
    If Len(Trim$(txtBusDescripcion.Text)) > 0 Then
        ssql = IIf(Len(ssql) > 0, ssql & " AND ", "")
        ssql = ssql & " TRIM(UCASE(DESC)) LIKE   '%" & UCase(Trim(Me.txtBusDescripcion.Text)) & "%'"
    End If
    
                                     
    AdoControlBus.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0; " & _
                                     Connect

     Me.AdoControlBus.RecordSource = " SELECT INSUMOS.ID, INSUMOS.CODIGO, INSUMOS.DESC " & _
                                     " From INSUMOS    " & IIf(Len(ssql) > 0, " WHERE " & ssql, "") & " ORDER BY INSUMOS.DESC   "

    
    
    
    
    
    AdoControlBus.Refresh
    Set DataGrid1.DataSource = AdoControlBus.Recordset
    
    
    
    
    DataGrid1.Columns(0).Width = 0 ' id
    DataGrid1.Columns(1).Width = 1800 ' Codigo
    DataGrid1.Columns(2).Width = 4500  ' descripcion
    
    MousePointer = vbNormal
    
    
    DataGrid1.Col = 1
    DataGrid1.SetFocus




End Function






Private Function altaduplicadoSN(SS As String) As Boolean

Dim ssql As String
Dim sRsA As New ADODB.Recordset
ssql = " SELECT INSUMOS.CODIGO, INSUMOS.ID From INSUMOS WHERE  INSUMOS.CODIGO= '" & SS & "' "
sRsA.Open ssql, conn, adOpenStatic, adLockOptimistic
If (sRsA.BOF And sRsA.EOF) = False Then
    altaduplicadoSN = True
Else
    altaduplicadoSN = False
End If
sRsA.Close

End Function



Private Sub MOVERS_Click(Index As Integer)


    Select Case Index
        Case 0
            If ADOFirst(rsInsumos) Then
                Call limpiarcontroles
                Call MostrarRegistro
            End If
        Case 1
            If ADOPrev(rsInsumos) Then
                Call limpiarcontroles
                Call MostrarRegistro
            End If
        Case 2
            If ADONext(rsInsumos) Then
                Call limpiarcontroles
                Call MostrarRegistro
            End If
        Case 3
            If ADOLast(rsInsumos) Then
                Call limpiarcontroles
                Call MostrarRegistro
            End If
    
    End Select


End Sub

Private Sub SSTab1_Click(PreviousTab As Integer)


If SSTab1.Tab = 1 Then
    If Me.btnGuardar.Enabled = False Then
        Call busquedavista
    Else
        MsgBox "Cancele la Operacion en la ficha antes de hacer una Busqueda", vbCritical, "Atencion"
        Me.SSTab1.Tab = 0
        Exit Sub
    End If
'ElseIf SSTab1.Tab = 1 Then
'    Call ConfGrid
'    Call cargogrillaprecios
End If


End Sub

Private Sub txtbuscodigo_KeyPress(KeyAscii As Integer)
Dim f As String
f = UCase(Chr(KeyAscii))
KeyAscii = Asc(f)


End Sub

Private Sub txtBusdescripcion_KeyPress(KeyAscii As Integer)

Dim f As String
f = UCase(Chr(KeyAscii))
KeyAscii = Asc(f)

End Sub

Private Sub txtcantidad_KeyPress(KeyAscii As Integer)
    If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then
    Else
        KeyAscii = 0
    End If
End Sub

Private Sub txtminimocantidad_KeyPress(KeyAscii As Integer)
    If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then
    Else
        KeyAscii = 0
    End If
End Sub

Private Sub txtpreciovta_KeyPress(KeyAscii As Integer)
    If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then
    Else
        KeyAscii = 0
    End If
End Sub

Private Sub txtptodepedido_KeyPress(KeyAscii As Integer)
    If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then
    Else
        KeyAscii = 0
    End If
End Sub








Private Function ConfGrid()

Dim s As Integer

    With Grid
        .Clear
        .Cols = 6
        .Rows = 1
        
        .TextMatrix(0, 0) = ""
        .TextMatrix(0, 1) = "" ' idproveddor
        .TextMatrix(0, 2) = "##"
        .TextMatrix(0, 3) = "Codigo"
        .TextMatrix(0, 4) = "Razón Soc."
        .TextMatrix(0, 5) = "Domicilio"
        
        
        
        .ColWidth(0) = 0
        .ColWidth(1) = 0
        .ColWidth(2) = 800
        .ColWidth(3) = 1200
        .ColWidth(4) = 3800
        .ColWidth(5) = 0
        
        
        
        For s = 0 To 5
            .Row = 0
            .Col = s
            .CellFontBold = True
            .CellBackColor = vbCyan
        Next s

        
        '.ColAlignment(4) = 1
        '.ColAlignment(4) = 1
        
        
    End With
End Function









Private Function SavegridPROVEEDORESXINSUMOS()



        '.TextMatrix(0, 0) = ""
        '.TextMatrix(0, 1) = "" ' idproveddor
        '.TextMatrix(0, 2) = "##"
        '.TextMatrix(0, 3) = "Codigo"
        '.TextMatrix(0, 4) = "Razón Soc."
        '.TextMatrix(0, 5) = "Domicilio"





Dim ssql As String
Dim i As Integer
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

ssql = " DELETE *  From insumosxproveedor WHERE  insumosxproveedor.codinsumo= " & Id
conn.Execute ssql

rs.Open " SELECT * FROM insumosxproveedor ", conn, adOpenDynamic, adLockOptimistic
For i = 1 To Me.Grid.Rows - 1
    rs.AddNew
        rs.Fields("codinsumo").Value = Id
        rs.Fields("codproveedor").Value = CLng(Grid.TextMatrix(i, 1))
    rs.Update
Next i

End Function







Private Function cargogrilproveeXinsumos()

Dim rs As New ADODB.Recordset

'.TextMatrix(0, 0) = ""
'.TextMatrix(0, 1) = "" ' idproveddor
'.TextMatrix(0, 2) = "##"
'.TextMatrix(0, 3) = "Codigo"
'.TextMatrix(0, 4) = "Razón Soc."
'.TextMatrix(0, 5) = "Domicilio"

rs.Open " SELECT insumosxproveedor.codproveedor, Proveedores.Codigo, Proveedores.RazonSoc, Proveedores.DomCom, insumosxproveedor.codinsumo " & _
        " FROM Proveedores INNER JOIN (INSUMOS INNER JOIN insumosxproveedor ON INSUMOS.ID = insumosxproveedor.codinsumo) ON Proveedores.Id = insumosxproveedor.codproveedor " & _
        " Where  insumosxproveedor.codinsumo= " & Id & " ORDER BY Proveedores.RazonSoc ", conn, adOpenDynamic, adLockOptimistic

'WHERE  ID  = " & Id , Conn, adOpenDynamic, adLockOptimistic

If (rs.BOF And rs.EOF) = False Then
    rs.MoveFirst
    Do While Not rs.EOF
        Me.Grid.AddItem "" & vbTab & ""
        Me.Grid.TextMatrix(Me.Grid.Rows - 1, 1) = rs.Fields("codproveedor").Value
        Me.Grid.TextMatrix(Me.Grid.Rows - 1, 2) = Me.Grid.Rows - 1
        Me.Grid.TextMatrix(Me.Grid.Rows - 1, 3) = rs.Fields("Codigo").Value
        Me.Grid.TextMatrix(Me.Grid.Rows - 1, 4) = rs.Fields("RazonSoc").Value
        
        If IsNull(rs.Fields("DomCom").Value) = False Then
            Me.Grid.TextMatrix(Me.Grid.Rows - 1, 5) = rs.Fields("DomCom").Value
        End If
        
        rs.MoveNext
    Loop
End If

rs.Close
End Function


Private Function numerargrid()
Dim i0 As Integer
    For i0 = 1 To Me.Grid.Rows - 1
        If Len(Trim$(Grid.TextMatrix(i0, 3))) > 0 Then
            Grid.TextMatrix(i0, 2) = i0
        End If
    Next i0
End Function





