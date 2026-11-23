VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmABMVENDEDORES 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Vendedores"
   ClientHeight    =   6120
   ClientLeft      =   3900
   ClientTop       =   3375
   ClientWidth     =   7980
   ControlBox      =   0   'False
   Icon            =   "frmABMVENDEDORES.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6120
   ScaleWidth      =   7980
   Begin TabDlg.SSTab SSTab1 
      Height          =   5295
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   7605
      _ExtentX        =   13414
      _ExtentY        =   9340
      _Version        =   393216
      Style           =   1
      Tabs            =   2
      TabHeight       =   520
      TabCaption(0)   =   "Datos"
      TabPicture(0)   =   "frmABMVENDEDORES.frx":0442
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Frame3"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Frame1"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).ControlCount=   2
      TabCaption(1)   =   "Busqueda"
      TabPicture(1)   =   "frmABMVENDEDORES.frx":045E
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "lblcodigovendedor"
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
         Left            =   -69480
         Picture         =   "frmABMVENDEDORES.frx":047A
         Style           =   1  'Graphical
         TabIndex        =   24
         Top             =   1080
         Width           =   780
      End
      Begin VB.CommandButton btnBuscar 
         Caption         =   "Buscar"
         Height          =   585
         Left            =   -69480
         Picture         =   "frmABMVENDEDORES.frx":16C8
         Style           =   1  'Graphical
         TabIndex        =   23
         Top             =   480
         Width           =   780
      End
      Begin VB.Frame Frame2 
         Height          =   1455
         Left            =   -74880
         TabIndex        =   20
         Top             =   360
         Width           =   6375
         Begin VB.TextBox txtbuscodigo 
            Height          =   285
            Left            =   120
            TabIndex        =   27
            Top             =   480
            Width           =   1215
         End
         Begin VB.TextBox txtBusNombre 
            Height          =   285
            Left            =   1440
            TabIndex        =   21
            Top             =   480
            Width           =   3495
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Codigo:"
            Height          =   195
            Left            =   120
            TabIndex        =   28
            Top             =   240
            Width           =   540
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            Caption         =   "Nombre:"
            Height          =   195
            Left            =   1440
            TabIndex        =   22
            Top             =   240
            Width           =   600
         End
      End
      Begin VB.Frame Frame1 
         Height          =   4695
         Left            =   6120
         TabIndex        =   13
         Top             =   360
         Width           =   1095
         Begin VB.CommandButton btnAlta 
            Caption         =   "Alta"
            Height          =   600
            Left            =   120
            Picture         =   "frmABMVENDEDORES.frx":1C52
            Style           =   1  'Graphical
            TabIndex        =   18
            Top             =   360
            Width           =   870
         End
         Begin VB.CommandButton btnBaja 
            Caption         =   "Eliminar"
            Height          =   600
            Left            =   120
            Picture         =   "frmABMVENDEDORES.frx":21DC
            Style           =   1  'Graphical
            TabIndex        =   17
            Top             =   1560
            Width           =   870
         End
         Begin VB.CommandButton btnModificacion 
            Caption         =   "Modificar"
            Height          =   600
            Left            =   120
            Picture         =   "frmABMVENDEDORES.frx":2326
            Style           =   1  'Graphical
            TabIndex        =   16
            Top             =   960
            Width           =   870
         End
         Begin VB.CommandButton btnGuardar 
            Caption         =   "Guardar"
            Height          =   600
            Left            =   120
            Picture         =   "frmABMVENDEDORES.frx":2470
            Style           =   1  'Graphical
            TabIndex        =   15
            Top             =   3360
            Width           =   870
         End
         Begin VB.CommandButton btnCancelar 
            Cancel          =   -1  'True
            Caption         =   "Cerrar"
            Height          =   600
            Left            =   120
            Picture         =   "frmABMVENDEDORES.frx":25BA
            Style           =   1  'Graphical
            TabIndex        =   14
            Top             =   3960
            Width           =   870
         End
         Begin VB.Label lblFlato 
            BackStyle       =   0  'Transparent
            Height          =   255
            Left            =   7200
            TabIndex        =   19
            Top             =   480
            Width           =   975
         End
      End
      Begin VB.Frame Frame3 
         Height          =   4695
         Left            =   240
         TabIndex        =   1
         Top             =   360
         Width           =   5775
         Begin VB.TextBox txtcodigo 
            Alignment       =   1  'Right Justify
            DataField       =   "Apellido"
            Height          =   315
            Left            =   120
            Locked          =   -1  'True
            TabIndex        =   34
            Top             =   480
            Width           =   1335
         End
         Begin VB.TextBox txtNombres 
            DataField       =   "Nombres"
            Height          =   315
            Left            =   120
            TabIndex        =   32
            Top             =   1080
            Width           =   2535
         End
         Begin VB.ComboBox cmbprovincias 
            Height          =   315
            Left            =   2760
            Style           =   2  'Dropdown List
            TabIndex        =   31
            Top             =   2280
            Width           =   2535
         End
         Begin VB.TextBox txtcomision 
            Alignment       =   1  'Right Justify
            DataField       =   "Apellido"
            Height          =   315
            Left            =   2760
            TabIndex        =   29
            Top             =   2880
            Width           =   2535
         End
         Begin VB.TextBox txtApellido 
            DataField       =   "Apellido"
            Height          =   315
            Left            =   2760
            TabIndex        =   6
            Top             =   1080
            Width           =   2535
         End
         Begin VB.TextBox txtdomicilio 
            DataField       =   "Apellido"
            Height          =   315
            Left            =   120
            TabIndex        =   5
            Top             =   1680
            Width           =   3975
         End
         Begin VB.TextBox txtlocalidad 
            DataField       =   "Apellido"
            Height          =   315
            Left            =   120
            TabIndex        =   4
            Top             =   2280
            Width           =   2535
         End
         Begin VB.TextBox txtcodigopostal 
            DataField       =   "Apellido"
            Height          =   315
            Left            =   4200
            TabIndex        =   3
            Top             =   1680
            Width           =   1095
         End
         Begin VB.TextBox txttelefono 
            DataField       =   "Apellido"
            Height          =   315
            Left            =   120
            TabIndex        =   2
            Top             =   2880
            Width           =   2535
         End
         Begin VB.Label Label1 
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
            TabIndex        =   35
            Top             =   240
            Width           =   660
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Nombre"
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
            TabIndex        =   33
            Top             =   840
            Width           =   660
         End
         Begin VB.Label Label18 
            AutoSize        =   -1  'True
            Caption         =   "Comision de Vta."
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
            Left            =   2760
            TabIndex        =   30
            Top             =   2640
            Width           =   1440
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Apellido"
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
            Left            =   2760
            TabIndex        =   12
            Top             =   840
            Width           =   690
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Domicilio:"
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
            TabIndex        =   11
            Top             =   1440
            Width           =   840
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "Localidad:"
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
            TabIndex        =   10
            Top             =   2040
            Width           =   900
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "Cod. Postal:"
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
            Left            =   4200
            TabIndex        =   9
            Top             =   1440
            Width           =   1050
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "Provincia:"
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
            Left            =   2760
            TabIndex        =   8
            Top             =   2040
            Width           =   870
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            Caption         =   "Tel.:"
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
            Top             =   2640
            Width           =   405
         End
      End
      Begin MSDataGridLib.DataGrid DataGrid1 
         Height          =   2295
         Left            =   -74880
         TabIndex        =   25
         Top             =   1920
         Width           =   6375
         _ExtentX        =   11245
         _ExtentY        =   4048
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
         Top             =   4800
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
      Begin VB.Label lblcodigovendedor 
         Caption         =   "Label9"
         DataField       =   "Id"
         DataSource      =   "AdoControlBus"
         Height          =   255
         Left            =   -74880
         TabIndex        =   26
         Top             =   4320
         Width           =   6255
      End
   End
End
Attribute VB_Name = "frmABMVENDEDORES"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Option Explicit

Dim lInEdit As Boolean
Dim lFirstActivate As Boolean


Dim conn As New ADODB.Connection
Dim rsvendedores As New ADODB.Recordset
Dim modif As Boolean

Dim Id As Long




Private Sub btnAlta_Click()
modif = False
EnableEdit True
Call limpiarcontroles
Call provinciass

Me.txtcodigo.Text = UltimoCodigo

    
    
    



End Sub

Private Sub btnBaja_Click()
        
    rsvendedores.Close
    rsvendedores.Open " SELECT *  From Vendedor WHERE  Id = " & Id, conn, adOpenDynamic, adLockOptimistic
        
    If (rsvendedores.BOF And rsvendedores.EOF) = False Then
        rsvendedores.Delete
    End If
    
    Call limpiarcontroles
    Call provinciass
    
    rsvendedores.Close
    rsvendedores.Open " SELECT  *  From Vendedor ORDER BY Vendedor.Codigo ", conn, adOpenDynamic, adLockOptimistic
    If (rsvendedores.BOF And rsvendedores.EOF) = False Then
        rsvendedores.MoveFirst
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
    ADOCancel rsvendedores
    EnableEdit False
    Call MostrarRegistro
    
Else
    conn.Close
    Unload Me
End If


End Sub




Private Sub btnGuardar_Click()


Call GuardarRegistro
EnableEdit False


End Sub

Private Sub btnModificacion_Click()

modif = True
EnableEdit True






End Sub

Private Sub Command1_Click()
    
    txtbuscodigo.Text = ""
    txtBusNombre.Text = ""
    Call busquedavista

End Sub

Private Sub DataGrid1_DblClick()

If OPBusqueda = "VENDEDORXCLIENTE" Then
    rsvendedores.Close
    rsvendedores.Open " SELECT *  From Vendedor WHERE  Id = " & Int(lblcodigovendedor.Caption), conn, adOpenDynamic, adLockOptimistic
    Call MostrarRegistroclientes
    Unload Me




ElseIf OPBusqueda = "VENXCLIECOMI" Then
    rsvendedores.Close
    rsvendedores.Open " SELECT *  From Vendedor WHERE  Id = " & Int(lblcodigovendedor.Caption), conn, adOpenDynamic, adLockOptimistic
    Call MostrarRegistroclientes
    Unload Me





Else
    rsvendedores.Close
    rsvendedores.Open " SELECT *  From Vendedor WHERE  Id = " & Int(lblcodigovendedor.Caption), conn, adOpenDynamic, adLockOptimistic
    Call limpiarcontroles
    Call provinciass
    Call MostrarRegistro
    Me.SSTab1.Tab = 0
    rsvendedores.Close
    rsvendedores.Open " SELECT  *  From Vendedor ORDER BY Vendedor.Codigo ", conn, adOpenDynamic, adLockOptimistic
End If


'Call limpiarcontroles
'Call provinciass
'rsvendedores.Find " Codigo = " & Int(lblcodigovendedor.Caption)
'Call MostrarRegistro
'Me.SSTab1.Tab = 0
'rsvendedores.Requery


End Sub

Private Sub DataGrid1_KeyPress(KeyAscii As Integer)

If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    If OPBusqueda = "VENDEDORXCLIENTE" Then
        rsvendedores.Close
        rsvendedores.Open " SELECT *  From Vendedor WHERE  Id = " & Int(lblcodigovendedor.Caption), conn, adOpenDynamic, adLockOptimistic
        Call MostrarRegistroclientes
        Unload Me
    
    ElseIf OPBusqueda = "VENXCLIECOMI" Then
        rsvendedores.Close
        rsvendedores.Open " SELECT *  From Vendedor WHERE  Id = " & Int(lblcodigovendedor.Caption), conn, adOpenDynamic, adLockOptimistic
        Call MostrarRegistroclientes
        Unload Me
    
    Else
        rsvendedores.Close
        rsvendedores.Open " SELECT *  From Vendedor WHERE  Id = " & Int(lblcodigovendedor.Caption), conn, adOpenDynamic, adLockOptimistic
        Call limpiarcontroles
        Call provinciass
        Call MostrarRegistro
        Me.SSTab1.Tab = 0
        rsvendedores.Close
        rsvendedores.Open " SELECT  *  From Vendedor ORDER BY Vendedor.Codigo ", conn, adOpenDynamic, adLockOptimistic
    End If
End If


End Sub

Private Sub Form_Activate()
    If lFirstActivate Then
        lFirstActivate = False
        Call EnableEdit(False)
        
        If OPBusqueda = "VENDEDORXCLIENTE" Then
            SSTab1.Tab = 1
            Call busquedavista
        ElseIf OPBusqueda = "VENXCLIECOMI" Then
            SSTab1.Tab = 1
            Call busquedavista
        Else
            SSTab1.Tab = 0
        End If
    
    End If
End Sub

Private Sub Form_Load()
    lFirstActivate = True
    CenterWin Me
    
    Set conn = New ADODB.Connection
    conn.ConnectionString = Connect
    conn.Open
    
    
    Set rsvendedores = New ADODB.Recordset
    Call provinciass
    rsvendedores.Open " SELECT  *  From Vendedor ORDER BY Vendedor.Codigo ", conn, adOpenDynamic, adLockOptimistic
    If (rsvendedores.BOF And rsvendedores.EOF) = False Then
        rsvendedores.MoveFirst
    End If
    Call MostrarRegistro
    
    Call PieDeFormulario(Me)
End Sub

Private Sub EnableEdit(lEdit As Boolean)
    lInEdit = lEdit
    
    Frame3.Enabled = lEdit
    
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
    rsvendedores.Close
    conn.Close
    
End Sub

Private Sub GuardarRegistro()


If modif = False Then
    rsvendedores.AddNew
Else
    rsvendedores.Close
    rsvendedores.Open " SELECT *  From Vendedor WHERE  Id = " & Id, conn, adOpenDynamic, adLockOptimistic
End If



    rsvendedores.Fields!Codigo = Me.txtcodigo.Text

If Not Len(Trim$(Me.txtNombres.Text)) = 0 Then
    rsvendedores.Fields("Nombre").Value = txtNombres.Text
End If


If Not Len(Trim$(Me.txtApellido.Text)) = 0 Then
    rsvendedores.Fields("Apellido").Value = Me.txtApellido
End If

If Not Len(Trim$(Me.txtdomicilio.Text)) = 0 Then
    rsvendedores.Fields("Domicilio").Value = Me.txtdomicilio.Text
End If

If Not Len(Trim$(Me.txtlocalidad.Text)) = 0 Then
    rsvendedores.Fields("Localidad").Value = Me.txtlocalidad.Text
End If

If Not Len(Trim$(Me.txtcodigopostal.Text)) = 0 Then
    rsvendedores.Fields("CodPos").Value = Me.txtcodigopostal.Text
End If

If Not Len(Trim$(Me.txtdomicilio.Text)) = 0 Then
    rsvendedores.Fields("provincia").Value = Me.cmbprovincias.Text
End If

If Not Len(Trim$(Me.txttelefono.Text)) = 0 Then
    rsvendedores.Fields("TE").Value = Me.txttelefono.Text
End If


If Not Len(Trim$(Me.txtcomision.Text)) = 0 Then
    rsvendedores.Fields("comisionvta").Value = Me.txtcomision.Text
End If



rsvendedores.Update


End Sub

Private Sub MostrarRegistro()
    
    
    If (rsvendedores.BOF And rsvendedores.EOF) = False Then
        
        
        
        Id = rsvendedores.Fields!Id
        
        
        If IsNull(rsvendedores.Fields!Codigo) = False Then
            Me.txtcodigo.Text = rsvendedores.Fields!Codigo
        End If
        
        
        If IsNull(rsvendedores.Fields("Nombre").Value) = False Then
            Me.txtNombres.Text = rsvendedores.Fields("Nombre").Value
        End If
        
        If IsNull(rsvendedores.Fields("Apellido").Value) = False Then
            Me.txtApellido.Text = rsvendedores.Fields("Apellido").Value
        End If
        
        If IsNull(rsvendedores.Fields("Domicilio").Value) = False Then
            Me.txtdomicilio.Text = rsvendedores.Fields("Domicilio").Value
        End If
        
        If IsNull(rsvendedores.Fields("Localidad").Value) = False Then
            Me.txtlocalidad.Text = rsvendedores.Fields("Localidad").Value
        End If
        
        If IsNull(rsvendedores.Fields("CodPos").Value) = False Then
            Me.txtcodigopostal.Text = rsvendedores.Fields("CodPos").Value
        End If
        
        If IsNull(rsvendedores.Fields("provincia").Value) = False Then
            Me.cmbprovincias.Text = rsvendedores.Fields("provincia").Value
        
        End If
        
        If IsNull(rsvendedores.Fields("TE").Value) = False Then
            Me.txttelefono.Text = rsvendedores.Fields("TE").Value
        End If
        
        'If IsNull(rsvendedores.Fields("Fax").Value) = False Then
            '= rsvendedores.Fields("Fax").Value
        'End If
        
        If IsNull(rsvendedores.Fields("CondIva").Value) = False Then
              '= rsvendedores.Fields("CondIva").Value
        End If
        
        If IsNull(rsvendedores.Fields("Cuit").Value) = False Then
            'Me.txtNombres.Text = rsvendedores.Fields("Cuit").Value
        End If
        
        If IsNull(rsvendedores.Fields("PorcInic").Value) = False Then
            'Me.txtNombres.Text = rsvendedores.Fields("PorcInic").Value
        End If
        
        If IsNull(rsvendedores.Fields("comisionvta").Value) = False Then
            Me.txtcomision.Text = rsvendedores.Fields("comisionvta").Value
        End If
    
    End If
    
End Sub





Private Sub limpiarcontroles()
    
    Me.txtcodigo.Text = ""
    txtNombres.Text = ""
    txtApellido.Text = ""
    txtdomicilio.Text = ""
    txtlocalidad.Text = ""
    txtcodigopostal.Text = ""
    cmbprovincias.Clear
    txttelefono.Text = ""
    txtcomision.Text = 0
End Sub









Private Function provinciass()

Dim rs As New ADODB.Recordset
rs.Open " SELECT Provincias.Descripcion FROM Provincias order by  Descripcion ", conn, adLockOptimistic
rs.Requery
If (rs.BOF And rs.EOF) = False Then
    rs.MoveFirst
    Do While Not rs.EOF
        Me.cmbprovincias.AddItem rs.Fields("Descripcion").Value
        rs.MoveNext
    Loop
End If
rs.Close

End Function



Private Function busquedavista()

Dim ssql As String
    
    MousePointer = vbHourglass
    
    ssql = ""
    
    If Len(Trim$(Me.txtbuscodigo.Text)) > 0 Then
        ssql = "  Vendedor.Codigo =   " & Int(txtbuscodigo.Text)
    End If
    
    
    If Len(Trim$(Me.txtBusNombre.Text)) > 0 Then
        ssql = IIf(Len(ssql) > 0, ssql & " AND ", "")
        ssql = ssql & " TRIM(UCASE(Nombre)) LIKE   '%" & UCase(Trim(Me.txtBusNombre.Text)) & "%'"
    End If
    
                                     
    AdoControlBus.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0; " & _
                                     Connect

                                     
    
                                     
    Me.AdoControlBus.RecordSource = " SELECT  Vendedor.Id, Vendedor.Codigo, Vendedor.Nombre, Vendedor.Apellido " & _
                                     " FROM Vendedor  " & IIf(Len(ssql) > 0, " WHERE " & ssql, "") & " ORDER BY  Vendedor.Codigo "

    
    
    
    
    
    AdoControlBus.Refresh
    Set DataGrid1.DataSource = AdoControlBus.Recordset
    
    
    
    DataGrid1.Columns(0).Width = 0 ' Id
    DataGrid1.Columns(1).Width = 1000 ' codigo
    DataGrid1.Columns(2).Width = 2400 ' nombre
    DataGrid1.Columns(3).Width = 1400  ' apellido
    
    MousePointer = vbNormal
    
    
    DataGrid1.Col = 1
    DataGrid1.SetFocus




End Function




Private Sub SSTab1_Click(PreviousTab As Integer)

If SSTab1.Tab = 1 Then
    If Me.btnGuardar.Enabled = False Then
        Call busquedavista
        'btnBuscar_Click
    Else
        MsgBox "Cancele la Operacion en la ficha antes de hacer una Busqueda", vbCritical, "Atencion"
        Me.SSTab1.Tab = 0
        Exit Sub
    End If
End If



End Sub





Private Sub MostrarRegistroclientes()
    If (rsvendedores.BOF And rsvendedores.EOF) = False Then
        If OPBusqueda = "VENXCLIECOMI" Then
            frmCOMISIONES.txtcodprov.Text = rsvendedores.Fields("Codigo").Value
            If IsNull(rsvendedores.Fields("Nombre").Value) = False Then
                frmCOMISIONES.txtBusNombre.Text = rsvendedores.Fields("Nombre").Value
            End If
            If IsNull(rsvendedores.Fields("Apellido").Value) = False Then
                frmCOMISIONES.txtBusNombre.Text = frmCOMISIONES.txtBusNombre.Text & " " & rsvendedores.Fields("Apellido").Value
            End If
        
        ElseIf OPBusqueda = "VENDEDORXCLIENTE" Then
            frmABMCLIENTES.LBLIDVENDEDOR.Caption = rsvendedores.Fields("Codigo").Value
            If IsNull(rsvendedores.Fields("Nombre").Value) = False Then
                frmABMCLIENTES.lblvendedor.Caption = rsvendedores.Fields("Nombre").Value
            End If
            If IsNull(rsvendedores.Fields("Apellido").Value) = False Then
                frmABMCLIENTES.lblvendedor.Caption = frmABMCLIENTES.lblvendedor.Caption & " " & rsvendedores.Fields("Apellido").Value
            End If
        End If
    End If
End Sub









Private Sub txtcomision_GotFocus()
    txtcomision.SelStart = 0
    txtcomision.SelLength = Len(txtcomision.Text)

End Sub

Private Sub txtcomision_KeyPress(KeyAscii As Integer)


  If KeyAscii >= 44 And KeyAscii <= 57 Or KeyAscii = 8 Then
    
    ElseIf KeyAscii = 13 Then
        KeyAscii = 0
    Else
        KeyAscii = 0
    End If


End Sub






Private Function UltimoCodigo() As Long
Dim ssql As String
Dim sRsA As New ADODB.Recordset
ssql = "SELECT Codigo From Vendedor ORDER BY Codigo "
'sRsA.Open ssql, sConn, adOpenDynamic, adLockOptimistic
sRsA.Open ssql, conn, adOpenStatic, adLockOptimistic
If (sRsA.BOF And sRsA.EOF) = False Then
    sRsA.MoveLast
    UltimoCodigo = CLng(sRsA.Fields("Codigo").Value) + 1
End If
sRsA.Close

End Function

