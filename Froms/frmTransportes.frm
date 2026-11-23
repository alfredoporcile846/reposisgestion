VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmTransportes 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Transportes"
   ClientHeight    =   5580
   ClientLeft      =   5445
   ClientTop       =   2895
   ClientWidth     =   9165
   Icon            =   "frmTransportes.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5580
   ScaleWidth      =   9165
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
      Tab             =   1
      TabHeight       =   520
      TabCaption(0)   =   "Datos"
      TabPicture(0)   =   "frmTransportes.frx":0442
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "Frame1"
      Tab(0).Control(1)=   "Frame3"
      Tab(0).ControlCount=   2
      TabCaption(1)   =   "Busqueda"
      TabPicture(1)   =   "frmTransportes.frx":045E
      Tab(1).ControlEnabled=   -1  'True
      Tab(1).Control(0)=   "lblcodigovendedor"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).Control(1)=   "AdoControlBus"
      Tab(1).Control(1).Enabled=   0   'False
      Tab(1).Control(2)=   "DataGrid1"
      Tab(1).Control(2).Enabled=   0   'False
      Tab(1).Control(3)=   "Command1"
      Tab(1).Control(3).Enabled=   0   'False
      Tab(1).Control(4)=   "btnBuscar"
      Tab(1).Control(4).Enabled=   0   'False
      Tab(1).Control(5)=   "Frame2"
      Tab(1).Control(5).Enabled=   0   'False
      Tab(1).ControlCount=   6
      Begin VB.Frame Frame3 
         Height          =   4695
         Left            =   -74760
         TabIndex        =   15
         Top             =   360
         Width           =   5775
         Begin VB.TextBox txtpersonatratar 
            DataField       =   "Apellido"
            Height          =   315
            Left            =   120
            TabIndex        =   30
            Top             =   3480
            Width           =   5175
         End
         Begin VB.TextBox txttelefono 
            DataField       =   "Apellido"
            Height          =   315
            Left            =   120
            TabIndex        =   21
            Top             =   2880
            Width           =   3495
         End
         Begin VB.TextBox txtcodigopostal 
            DataField       =   "Apellido"
            Height          =   315
            Left            =   3720
            TabIndex        =   20
            Top             =   1680
            Width           =   1455
         End
         Begin VB.TextBox txtlocalidad 
            DataField       =   "Apellido"
            Height          =   315
            Left            =   120
            TabIndex        =   19
            Top             =   1680
            Width           =   3495
         End
         Begin VB.TextBox txtdomicilio 
            DataField       =   "Apellido"
            Height          =   315
            Left            =   120
            TabIndex        =   18
            Top             =   1080
            Width           =   5055
         End
         Begin VB.ComboBox cmbprovincias 
            Height          =   315
            Left            =   120
            Style           =   2  'Dropdown List
            TabIndex        =   17
            Top             =   2280
            Width           =   3495
         End
         Begin VB.TextBox txtrazonsocial 
            DataField       =   "Nombres"
            Height          =   315
            Left            =   120
            TabIndex        =   16
            Top             =   480
            Width           =   4215
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Pers. a tratar:"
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
            TabIndex        =   31
            Top             =   3240
            Width           =   1185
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
            TabIndex        =   27
            Top             =   2640
            Width           =   405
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
            Left            =   120
            TabIndex        =   26
            Top             =   2040
            Width           =   870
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
            Left            =   3720
            TabIndex        =   25
            Top             =   1440
            Width           =   1050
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
            TabIndex        =   24
            Top             =   1440
            Width           =   900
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
            TabIndex        =   23
            Top             =   840
            Width           =   840
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Razón Social"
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
            TabIndex        =   22
            Top             =   240
            Width           =   1140
         End
      End
      Begin VB.Frame Frame1 
         Height          =   4695
         Left            =   -68880
         TabIndex        =   8
         Top             =   360
         Width           =   1095
         Begin VB.CommandButton btnCancelar 
            Cancel          =   -1  'True
            Caption         =   "Cerrar"
            Height          =   600
            Left            =   120
            Picture         =   "frmTransportes.frx":047A
            Style           =   1  'Graphical
            TabIndex        =   13
            Top             =   3960
            Width           =   870
         End
         Begin VB.CommandButton btnGuardar 
            Caption         =   "Guardar"
            Height          =   600
            Left            =   120
            Picture         =   "frmTransportes.frx":05C4
            Style           =   1  'Graphical
            TabIndex        =   12
            Top             =   3360
            Width           =   870
         End
         Begin VB.CommandButton btnModificacion 
            Caption         =   "Modificar"
            Height          =   600
            Left            =   120
            Picture         =   "frmTransportes.frx":070E
            Style           =   1  'Graphical
            TabIndex        =   11
            Top             =   960
            Width           =   870
         End
         Begin VB.CommandButton btnBaja 
            Caption         =   "Eliminar"
            Height          =   600
            Left            =   120
            Picture         =   "frmTransportes.frx":0858
            Style           =   1  'Graphical
            TabIndex        =   10
            Top             =   1560
            Width           =   870
         End
         Begin VB.CommandButton btnAlta 
            Caption         =   "Alta"
            Height          =   600
            Left            =   120
            Picture         =   "frmTransportes.frx":09A2
            Style           =   1  'Graphical
            TabIndex        =   9
            Top             =   360
            Width           =   870
         End
         Begin VB.Label lblFlato 
            BackStyle       =   0  'Transparent
            Height          =   255
            Left            =   7200
            TabIndex        =   14
            Top             =   480
            Width           =   975
         End
      End
      Begin VB.Frame Frame2 
         Height          =   1455
         Left            =   120
         TabIndex        =   3
         Top             =   360
         Width           =   6255
         Begin VB.TextBox txtBusNombre 
            Height          =   285
            Left            =   1440
            TabIndex        =   5
            Top             =   480
            Width           =   3495
         End
         Begin VB.TextBox txtbuscodigo 
            Height          =   285
            Left            =   120
            TabIndex        =   4
            Top             =   480
            Width           =   1215
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            Caption         =   "Nombre:"
            Height          =   195
            Left            =   1440
            TabIndex        =   7
            Top             =   240
            Width           =   600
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
      End
      Begin VB.CommandButton btnBuscar 
         Caption         =   "Buscar"
         Height          =   585
         Left            =   6480
         Picture         =   "frmTransportes.frx":0F2C
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   480
         Width           =   780
      End
      Begin VB.CommandButton Command1 
         Height          =   585
         Left            =   6480
         Picture         =   "frmTransportes.frx":14B6
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   1200
         Width           =   780
      End
      Begin MSDataGridLib.DataGrid DataGrid1 
         Height          =   2295
         Left            =   120
         TabIndex        =   28
         Top             =   1920
         Width           =   7215
         _ExtentX        =   12726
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
         Left            =   4200
         Top             =   6360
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
         DataField       =   "Codigo"
         DataSource      =   "AdoControlBus"
         Height          =   255
         Left            =   360
         TabIndex        =   29
         Top             =   6000
         Width           =   6255
      End
   End
End
Attribute VB_Name = "frmTransportes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Dim lInEdit As Boolean
Dim lFirstActivate As Boolean


Dim conn As New ADODB.Connection
Dim Rs As New ADODB.Recordset
Dim modif As Boolean

Dim id As Long




Private Sub btnAlta_Click()
modif = False
EnableEdit True
Call limpiarcontroles
Call provinciass

    
    
    



End Sub

Private Sub btnBaja_Click()
        
    Rs.Close
    Rs.Open " SELECT *  From Transporte WHERE  Codigo = " & id, conn, adOpenDynamic, adLockOptimistic
    If (Rs.BOF And Rs.EOF) = False Then
        Rs.Delete
    End If
    Call limpiarcontroles
    Call provinciass
    Rs.Close
    Rs.Open " SELECT  *  From Transporte ORDER BY RazonSocial  ", conn, adOpenDynamic, adLockOptimistic
    If (Rs.BOF And Rs.EOF) = False Then
        Rs.MoveFirst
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
    ADOCancel Rs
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

If OPBusqueda = "TRANSPORTEXCLIENTE" Then
    Rs.Close
    Rs.Open " SELECT *  From Transporte WHERE  Codigo = " & Int(lblcodigovendedor.Caption), conn, adOpenDynamic, adLockOptimistic
    Call MostrarRegistroclientes
    Unload Me

ElseIf OPBusqueda = "TRANSPORTEXFACTURA" Then
    Rs.Close
    Rs.Open " SELECT *  From Transporte WHERE  Codigo = " & Int(lblcodigovendedor.Caption), conn, adOpenDynamic, adLockOptimistic
    Call MostrartransporteXfactura
    Unload Me


Else
    Rs.Close
    Rs.Open " SELECT * From Transporte WHERE  Codigo = " & Int(lblcodigovendedor.Caption), conn, adOpenDynamic, adLockOptimistic
    Call limpiarcontroles
    Call provinciass
    Call MostrarRegistro
    Me.SSTab1.Tab = 0
    Rs.Close
    Rs.Open " SELECT   *  From Transporte ORDER BY  RazonSocial", conn, adOpenDynamic, adLockOptimistic

End If

End Sub

Private Sub DataGrid1_KeyPress(KeyAscii As Integer)

If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    If OPBusqueda = "TRANSPORTEXCLIENTE" Then
        Rs.Close
        Rs.Open " SELECT *  From Transporte WHERE  Codigo = " & Int(lblcodigovendedor.Caption), conn, adOpenDynamic, adLockOptimistic
        Call MostrarRegistroclientes
        Unload Me

    ElseIf OPBusqueda = "TRANSPORTEXFACTURA" Then
        Rs.Close
        Rs.Open " SELECT *  From Transporte WHERE  Codigo = " & Int(lblcodigovendedor.Caption), conn, adOpenDynamic, adLockOptimistic
        Call MostrartransporteXfactura
        Unload Me


    Else
        Rs.Close
        Rs.Open " SELECT * From Transporte WHERE  Codigo = " & Int(lblcodigovendedor.Caption), conn, adOpenDynamic, adLockOptimistic
        Call limpiarcontroles
        Call provinciass
        Call MostrarRegistro
        Me.SSTab1.Tab = 0
        Rs.Close
        Rs.Open " SELECT   *  From Transporte ORDER BY  RazonSocial", conn, adOpenDynamic, adLockOptimistic
    End If
End If

End Sub

Private Sub Form_Activate()
    If lFirstActivate Then
        lFirstActivate = False
        EnableEdit False
        
        
        
        
        If OPBusqueda = "TRANSPORTEXCLIENTE" Then
            SSTab1.Tab = 1
            Call busquedavista
            DataGrid1.TabIndex = 0
        ElseIf OPBusqueda = "TRANSPORTEXFACTURA" Then
            SSTab1.Tab = 1
            Call busquedavista
            DataGrid1.TabIndex = 0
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
    
    
    Set Rs = New ADODB.Recordset
    Call provinciass
    
    Rs.Open " SELECT   *  From Transporte ORDER BY  RazonSocial", conn, adOpenDynamic, adLockOptimistic
    
    If (Rs.BOF And Rs.EOF) = False Then
        Rs.MoveFirst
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
    Rs.Close
    conn.Close
    
End Sub

Private Sub GuardarRegistro()


If modif = False Then
    Rs.AddNew
Else
    Rs.Close
    Rs.Open " SELECT *  From Transporte WHERE  Codigo = " & id, conn, adOpenDynamic, adLockOptimistic
End If

If Not Len(Trim$(Me.txtrazonsocial.Text)) = 0 Then
    Rs.Fields("RazonSocial").Value = Me.txtrazonsocial.Text
End If

If Not Len(Trim$(Me.txtpersonatratar.Text)) = 0 Then
    Rs.Fields("PersTrat").Value = Me.txtpersonatratar.Text
End If


If Not Len(Trim$(Me.txtdomicilio.Text)) = 0 Then
    Rs.Fields("Domicilio").Value = Me.txtdomicilio.Text
End If

If Not Len(Trim$(Me.txtlocalidad.Text)) = 0 Then
    Rs.Fields("Localidad").Value = Me.txtlocalidad.Text
End If

If Not Len(Trim$(Me.txtcodigopostal.Text)) = 0 Then
    Rs.Fields("CodigoPos").Value = Me.txtcodigopostal.Text
End If

If Not Len(Trim$(Me.txtdomicilio.Text)) = 0 Then
    Rs.Fields("provincia").Value = Me.cmbprovincias.Text
End If

If Not Len(Trim$(Me.txttelefono.Text)) = 0 Then
    Rs.Fields("Telefono").Value = Me.txttelefono.Text
End If



Rs.Update


End Sub

Private Sub MostrarRegistro()
    
    
    If (Rs.BOF And Rs.EOF) = False Then
        
        
        'Lbl.Caption = rs.Fields("Codigo").Value
        
        
        
        id = Rs.Fields("Codigo").Value
        
        
        If IsNull(Rs.Fields("RazonSocial").Value) = False Then
            Me.txtrazonsocial.Text = Rs.Fields("RazonSocial").Value
        End If
        
        
        If IsNull(Rs.Fields("PersTrat").Value) = False Then
            Me.txtpersonatratar.Text = Rs.Fields("PersTrat").Value
        End If
        
        
        If IsNull(Rs.Fields("Domicilio").Value) = False Then
            Me.txtdomicilio.Text = Rs.Fields("Domicilio").Value
        End If
        
        If IsNull(Rs.Fields("Localidad").Value) = False Then
            Me.txtlocalidad.Text = Rs.Fields("Localidad").Value
        End If
        
        If IsNull(Rs.Fields("CodigoPos").Value) = False Then
            Me.txtcodigopostal.Text = Rs.Fields("CodigoPos").Value
        End If
        
        If IsNull(Rs.Fields("provincia").Value) = False Then
            Me.cmbprovincias.Text = Rs.Fields("provincia").Value
        
        End If
        
        If IsNull(Rs.Fields("Telefono").Value) = False Then
            Me.txttelefono.Text = Rs.Fields("Telefono").Value
        End If
        
        'If IsNull(rs.Fields("Fax").Value) = False Then
            '= rs.Fields("Fax").Value
        'End If
        
        'If IsNull(rs.Fields("CondIva").Value) = False Then
              '= rs.Fields("CondIva").Value
        'End If
        
        'If IsNull(rs.Fields("Cuit").Value) = False Then
            'Me.txtNombres.Text = rs.Fields("Cuit").Value
        'End If
        
        'If IsNull(rs.Fields("PorcInic").Value) = False Then
            'Me.txtNombres.Text = rs.Fields("PorcInic").Value
        'End If
        
    
    
    
    End If
    
End Sub





Private Sub limpiarcontroles()
    
    
    Me.txtpersonatratar.Text = ""
    Me.txtrazonsocial.Text = ""
    
    txtdomicilio.Text = ""
    txtlocalidad.Text = ""
    txtcodigopostal.Text = ""
    cmbprovincias.Clear
    txttelefono.Text = ""
    
End Sub








Private Function provinciass()

Dim Rs As New ADODB.Recordset
Rs.Open " SELECT Provincias.Descripcion FROM Provincias order by  Descripcion ", conn, adLockOptimistic
Rs.Requery
If (Rs.BOF And Rs.EOF) = False Then
    Rs.MoveFirst
    Do While Not Rs.EOF
        Me.cmbprovincias.AddItem Rs.Fields("Descripcion").Value
        Rs.MoveNext
    Loop
End If
Rs.Close

End Function



Private Function busquedavista()

Dim sSql As String
    
    MousePointer = vbHourglass
    
    sSql = ""
    
    If Len(Trim$(Me.txtbuscodigo.Text)) > 0 Then
        sSql = "  Codigo =   " & Int(txtbuscodigo.Text)
    End If
    
    
    If Len(Trim$(Me.txtBusNombre.Text)) > 0 Then
        sSql = IIf(Len(sSql) > 0, sSql & " AND ", "")
        sSql = sSql & " TRIM(UCASE(RazonSocial)) LIKE   '%" & UCase(Trim(Me.txtBusNombre.Text)) & "%'"
    End If
    
                                     
    AdoControlBus.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0; " & _
                                     Connect

    Me.AdoControlBus.RecordSource = " SELECT Transporte.Codigo AS Codigo , Transporte.RazonSocial as Nombre  , Transporte.Domicilio, Transporte.Localidad " & _
                                    " FROM Transporte  " & IIf(Len(sSql) > 0, " WHERE " & sSql, "") & " ORDER BY  Codigo "
    
    
    AdoControlBus.Refresh
    Set DataGrid1.DataSource = AdoControlBus.Recordset
    
    
    
    
    DataGrid1.Columns(0).Width = 1000 ' codigo
    DataGrid1.Columns(1).Width = 2400 ' nombre
    DataGrid1.Columns(2).Width = 1400  ' domicilio
    DataGrid1.Columns(3).Width = 1400  ' localidad
    'DataGrid1.Columns(2).Width = 1400  ' domicilio
    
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
    If (Rs.BOF And Rs.EOF) = False Then
        frmABMCLIENTES.LBLIDTRANSPORTE.Caption = Rs.Fields("Codigo").Value
        
        If IsNull(Rs.Fields("RazonSocial").Value) = False Then
            frmABMCLIENTES.lblTRANSPORTE.Caption = Rs.Fields("RazonSocial").Value
        End If
        
    End If
End Sub




Private Sub MostrartransporteXfactura()
    If (Rs.BOF And Rs.EOF) = False Then
        frmTRANSPORTEPORFACTURA.Lblcodtransporte.Caption = Rs.Fields("Codigo").Value
        If IsNull(Rs.Fields("RazonSocial").Value) = False Then
          frmTRANSPORTEPORFACTURA.lblnombtransporte.Caption = Rs.Fields("RazonSocial").Value
        End If
    End If
End Sub






