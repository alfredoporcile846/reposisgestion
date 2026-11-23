VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmAMBChoferes 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Actualización de Choferes"
   ClientHeight    =   5775
   ClientLeft      =   2970
   ClientTop       =   3405
   ClientWidth     =   8070
   Icon            =   "frmAMBChoferes.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5775
   ScaleWidth      =   8070
   Begin TabDlg.SSTab SSTab1 
      Height          =   5295
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   7605
      _ExtentX        =   13414
      _ExtentY        =   9340
      _Version        =   393216
      Style           =   1
      Tabs            =   2
      Tab             =   1
      TabHeight       =   520
      TabCaption(0)   =   "Datos"
      TabPicture(0)   =   "frmAMBChoferes.frx":0442
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "Frame1"
      Tab(0).Control(1)=   "Frame3"
      Tab(0).ControlCount=   2
      TabCaption(1)   =   "Busqueda"
      TabPicture(1)   =   "frmAMBChoferes.frx":045E
      Tab(1).ControlEnabled=   -1  'True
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
         Left            =   5520
         Picture         =   "frmAMBChoferes.frx":047A
         Style           =   1  'Graphical
         TabIndex        =   29
         Top             =   1080
         Width           =   780
      End
      Begin VB.CommandButton btnBuscar 
         Caption         =   "Buscar"
         Height          =   585
         Left            =   5520
         Picture         =   "frmAMBChoferes.frx":16C8
         Style           =   1  'Graphical
         TabIndex        =   28
         Top             =   480
         Width           =   780
      End
      Begin VB.Frame Frame2 
         Height          =   1455
         Left            =   120
         TabIndex        =   23
         Top             =   360
         Width           =   6375
         Begin VB.TextBox txtbuscodigo 
            Height          =   285
            Left            =   120
            TabIndex        =   25
            Top             =   480
            Width           =   1215
         End
         Begin VB.TextBox txtBusNombre 
            Height          =   285
            Left            =   1440
            TabIndex        =   24
            Top             =   480
            Width           =   3495
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Codigo:"
            Height          =   195
            Left            =   120
            TabIndex        =   27
            Top             =   240
            Width           =   540
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            Caption         =   "Nombre:"
            Height          =   195
            Left            =   1440
            TabIndex        =   26
            Top             =   240
            Width           =   600
         End
      End
      Begin VB.Frame Frame1 
         Height          =   4695
         Left            =   -68880
         TabIndex        =   16
         Top             =   360
         Width           =   1095
         Begin VB.CommandButton btnAlta 
            Caption         =   "Alta"
            Height          =   600
            Left            =   120
            Picture         =   "frmAMBChoferes.frx":1C52
            Style           =   1  'Graphical
            TabIndex        =   21
            Top             =   360
            Width           =   870
         End
         Begin VB.CommandButton btnBaja 
            Caption         =   "Eliminar"
            Height          =   600
            Left            =   120
            Picture         =   "frmAMBChoferes.frx":21DC
            Style           =   1  'Graphical
            TabIndex        =   20
            Top             =   1560
            Width           =   870
         End
         Begin VB.CommandButton btnModificacion 
            Caption         =   "Modificar"
            Height          =   600
            Left            =   120
            Picture         =   "frmAMBChoferes.frx":2326
            Style           =   1  'Graphical
            TabIndex        =   19
            Top             =   960
            Width           =   870
         End
         Begin VB.CommandButton btnGuardar 
            Caption         =   "Guardar"
            Height          =   600
            Left            =   120
            Picture         =   "frmAMBChoferes.frx":2470
            Style           =   1  'Graphical
            TabIndex        =   18
            Top             =   3360
            Width           =   870
         End
         Begin VB.CommandButton btnCancelar 
            Cancel          =   -1  'True
            Caption         =   "Cerrar"
            Height          =   600
            Left            =   120
            Picture         =   "frmAMBChoferes.frx":25BA
            Style           =   1  'Graphical
            TabIndex        =   17
            Top             =   3960
            Width           =   870
         End
         Begin VB.Label lblFlato 
            BackStyle       =   0  'Transparent
            Height          =   255
            Left            =   7200
            TabIndex        =   22
            Top             =   480
            Width           =   975
         End
      End
      Begin VB.Frame Frame3 
         Height          =   4695
         Left            =   -74760
         TabIndex        =   1
         Top             =   360
         Width           =   5775
         Begin VB.TextBox txtrazonsocial 
            DataField       =   "Nombres"
            Height          =   315
            Left            =   120
            TabIndex        =   8
            Top             =   480
            Width           =   4215
         End
         Begin VB.ComboBox cmbprovincias 
            Height          =   315
            Left            =   120
            Style           =   2  'Dropdown List
            TabIndex        =   7
            Top             =   2880
            Width           =   3495
         End
         Begin VB.TextBox txtdomicilio 
            DataField       =   "Apellido"
            Height          =   315
            Left            =   120
            TabIndex        =   6
            Top             =   1680
            Width           =   5055
         End
         Begin VB.TextBox txtlocalidad 
            DataField       =   "Apellido"
            Height          =   315
            Left            =   120
            TabIndex        =   5
            Top             =   2280
            Width           =   3495
         End
         Begin VB.TextBox txtcodigopostal 
            DataField       =   "Apellido"
            Height          =   315
            Left            =   3720
            TabIndex        =   4
            Top             =   2280
            Width           =   1455
         End
         Begin VB.TextBox txttelefono 
            DataField       =   "Apellido"
            Height          =   315
            Left            =   120
            TabIndex        =   3
            Top             =   3480
            Width           =   3495
         End
         Begin VB.TextBox txtDNI 
            DataField       =   "Apellido"
            Height          =   315
            Left            =   120
            TabIndex        =   2
            Top             =   1080
            Width           =   2775
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Nombre y Apellido:"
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
            TabIndex        =   15
            Top             =   240
            Width           =   1605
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
            TabIndex        =   14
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
            TabIndex        =   13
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
            Left            =   3720
            TabIndex        =   12
            Top             =   2040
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
            Left            =   120
            TabIndex        =   11
            Top             =   2640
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
            TabIndex        =   10
            Top             =   3240
            Width           =   405
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "DNI:"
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
            TabIndex        =   9
            Top             =   840
            Width           =   405
         End
      End
      Begin MSDataGridLib.DataGrid DataGrid1 
         Height          =   2295
         Left            =   120
         TabIndex        =   30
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
         Left            =   120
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
         DataField       =   "Codigo"
         DataSource      =   "AdoControlBus"
         Height          =   255
         Left            =   120
         TabIndex        =   31
         Top             =   4320
         Width           =   6255
      End
   End
End
Attribute VB_Name = "frmAMBChoferes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Dim lInEdit As Boolean
Dim lFirstActivate As Boolean


Dim Conn As New ADODB.Connection
Dim rs As New ADODB.Recordset
Dim modif As Boolean

Dim id As Long




Private Sub btnAlta_Click()
modif = False
EnableEdit True
Call limpiarcontroles
Call provinciass

    
    
    



End Sub

Private Sub btnBaja_Click()
        
    rs.Close
    rs.Open " SELECT *  From Choferes WHERE  Codigo = " & id, Conn, adOpenDynamic, adLockOptimistic
    If (rs.BOF And rs.EOF) = False Then
        rs.Delete
    End If
    Call limpiarcontroles
    Call provinciass
    
    rs.Close
    rs.Open " SELECT   *  From Choferes ORDER BY  Codigo , RazonSocial", Conn, adOpenDynamic, adLockOptimistic
    If (rs.BOF And rs.EOF) = False Then
        rs.MoveFirst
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
    ADOCancel rs
    EnableEdit False
    Call MostrarRegistro
    
Else
    Conn.Close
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

If OPBusqueda = "CHOFERXFACTURA" Then
    rs.Close
    rs.Open " SELECT *  From Choferes WHERE  Codigo = " & Int(lblcodigovendedor.Caption), Conn, adOpenDynamic, adLockOptimistic
    Call MostrarchoferesXfactura
    Unload Me

Else
    rs.Close
    rs.Open " SELECT *  From Choferes WHERE  Codigo = " & Int(lblcodigovendedor.Caption), Conn, adOpenDynamic, adLockOptimistic
    Call limpiarcontroles
    Call provinciass
    Call MostrarRegistro
    Me.SSTab1.Tab = 0
    rs.Close
    rs.Open " SELECT  *  From Choferes ORDER BY Choferes.Codigo ", Conn, adOpenDynamic, adLockOptimistic
End If

'Call limpiarcontroles
'Call provinciass
'rs.Find " Codigo = " & Int(lblcodigovendedor.Caption)
'Call MostrarRegistro
'Me.SSTab1.Tab = 0
'rs.Requery

End Sub

Private Sub DataGrid1_KeyPress(KeyAscii As Integer)

If KeyAscii = vbKeyReturn Then
    rs.Close
    rs.Open " SELECT *  From Choferes WHERE  Codigo = " & Int(lblcodigovendedor.Caption), Conn, adOpenDynamic, adLockOptimistic
    Call limpiarcontroles
    Call provinciass
    Call MostrarRegistro
    Me.SSTab1.Tab = 0
    rs.Close
    rs.Open " SELECT  *  From Choferes ORDER BY Choferes.Codigo ", Conn, adOpenDynamic, adLockOptimistic
End If

End Sub

Private Sub Form_Activate()
    If lFirstActivate Then
        lFirstActivate = False
    End If
End Sub


Private Sub Form_Load()
    'lFirstActivate = True
    CenterWin Me
    
    Set Conn = New ADODB.Connection
    Conn.ConnectionString = Connect
    Conn.Open
    
    
    Set rs = New ADODB.Recordset
    Call provinciass
    rs.Open " SELECT   *  From Choferes ORDER BY  Codigo , RazonSocial", Conn, adOpenDynamic, adLockOptimistic
    
    If (rs.BOF And rs.EOF) = False Then
        rs.MoveFirst
    End If
    Call MostrarRegistro
    Call EnableEdit(False)
    
    If frmTRANSPORTEPORFACTURA.Visible = True Then
        SSTab1.Tab = 1
        Call busquedavista
    Else
        SSTab1.Tab = 0
    End If


    

    Call PieDeFormulario(Me)
End Sub

Private Sub EnableEdit(lEdit As Boolean)
    lInEdit = lEdit
    
    
    Frame3.Enabled = lEdit
    
    
    
    Me.SSTab1.TabVisible(1) = Not lEdit
    

    
    
    Me.btnAlta.Enabled = Not lEdit
    Me.btnBaja.Enabled = Not lEdit
    Me.btnModificacion.Enabled = Not lEdit
    Me.btnguardar.Enabled = lEdit
    Me.btnCancelar.Caption = IIf(lEdit, "Cancelar", "Cerrar")
    
    
    
    
    
    
    
    
    
    'btnComandos(MOVFIRST).Enabled = Not lEdit     '<<
    'btnComandos(MOVPREV).Enabled = Not lEdit      ' <
    'btnComandos(MOVNEXT).Enabled = Not lEdit      ' >
    'btnComandos(MOVLAST).Enabled = Not lEdit      '>>




End Sub

Private Sub Form_Unload(Cancel As Integer)
    On Error Resume Next
    rs.Close
    Conn.Close
    
End Sub

Private Sub GuardarRegistro()


If modif = False Then
    rs.AddNew
Else
    rs.Close
    rs.Open " SELECT *  From Choferes WHERE  Codigo = " & id, Conn, adOpenDynamic, adLockOptimistic
End If

If Not Len(Trim$(Me.txtrazonsocial.Text)) = 0 Then
    rs.Fields("RazonSocial").Value = Me.txtrazonsocial.Text
End If



'If Not Len(Trim$(Me.txtpersonatratar.Text)) = 0 Then
'    rs.Fields("PersTrat").Value = Me.txtpersonatratar.Text
'End If


If Not Len(Trim$(txtDNI.Text)) = 0 Then
    rs.Fields("DNI").Value = Me.txtDNI.Text
End If


If Not Len(Trim$(Me.txtdomicilio.Text)) = 0 Then
    rs.Fields("Domicilio").Value = Me.txtdomicilio.Text
End If

If Not Len(Trim$(Me.txtlocalidad.Text)) = 0 Then
    rs.Fields("Localidad").Value = Me.txtlocalidad.Text
End If

If Not Len(Trim$(Me.txtcodigopostal.Text)) = 0 Then
    rs.Fields("CodigoPos").Value = Me.txtcodigopostal.Text
End If

If Not Len(Trim$(Me.txtdomicilio.Text)) = 0 Then
    rs.Fields("provincia").Value = Me.cmbprovincias.Text
End If

If Not Len(Trim$(Me.txttelefono.Text)) = 0 Then
    rs.Fields("Telefono").Value = Me.txttelefono.Text
End If



rs.Update


End Sub

Private Sub MostrarRegistro()
    
    
    If (rs.BOF And rs.EOF) = False Then
        
        'Codigo
        'RazonSocial
        'Domicilio
        'Localidad
        'CodigoPos
        'provincia
        'Telefono
        'DNI
        
        
        
        
        'lbl.Caption = rs.Fields("Codigo").Value
        
        
        id = rs.Fields("Codigo").Value
        
        
        If IsNull(rs.Fields("RazonSocial").Value) = False Then
            Me.txtrazonsocial.Text = rs.Fields("RazonSocial").Value
        End If
        
        
        
        If IsNull(rs.Fields("Domicilio").Value) = False Then
            Me.txtdomicilio.Text = rs.Fields("Domicilio").Value
        End If
        
        If IsNull(rs.Fields("Localidad").Value) = False Then
            Me.txtlocalidad.Text = rs.Fields("Localidad").Value
        End If
        
        If IsNull(rs.Fields("CodigoPos").Value) = False Then
            Me.txtcodigopostal.Text = rs.Fields("CodigoPos").Value
        End If
        
        If IsNull(rs.Fields("provincia").Value) = False Then
            Me.cmbprovincias.Text = rs.Fields("provincia").Value
        
        End If
        
        If IsNull(rs.Fields("Telefono").Value) = False Then
            Me.txttelefono.Text = rs.Fields("Telefono").Value
        End If
        
        
        If IsNull(rs.Fields("DNI").Value) = False Then
           Me.txtDNI.Text = rs.Fields("DNI").Value
        End If
        
        
        
 
        
    
    
    End If
    
End Sub





Private Sub limpiarcontroles()
    
    
    Me.txtrazonsocial.Text = ""
    txtdomicilio.Text = ""
    txtlocalidad.Text = ""
    txtcodigopostal.Text = ""
    cmbprovincias.Clear
    txttelefono.Text = ""
    Me.txtDNI.Text = ""
    
End Sub








Private Function provinciass()

Dim rs As New ADODB.Recordset
rs.Open " SELECT Provincias.Descripcion FROM Provincias order by  Descripcion ", Conn, adLockOptimistic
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
        ssql = " Codigo = " & Int(txtbuscodigo.Text)
    End If
    
    
    If Len(Trim$(Me.txtBusNombre.Text)) > 0 Then
        ssql = IIf(Len(ssql) > 0, ssql & " AND ", "")
        ssql = ssql & " TRIM(UCASE(RazonSocial)) LIKE   '%" & UCase(Trim(Me.txtBusNombre.Text)) & "%'"
    End If
    
                                     
    AdoControlBus.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0; " & _
                                     Connect

                                     
    
                                     
    
    
    
    Me.AdoControlBus.RecordSource = " SELECT Choferes.Codigo as Codigo  , Choferes.RazonSocial as Nombre  " & _
                                     " FROM Choferes  " & IIf(Len(ssql) > 0, " WHERE " & ssql, "") & " ORDER BY  Choferes.Codigo "
    
    
    
    
    
    
    AdoControlBus.Refresh
    Set DataGrid1.DataSource = AdoControlBus.Recordset
    
    
    
    
    DataGrid1.Columns(0).Width = 1000 ' codigo
    DataGrid1.Columns(1).Width = 3800 ' nombre
    'DataGrid1.Columns(2).Width = 1400  ' apellido
    
    MousePointer = vbNormal
    
    
    'DataGrid1.Col = 1
    'DataGrid1.SetFocus




End Function








Private Sub SSTab1_Click(PreviousTab As Integer)

If SSTab1.Tab = 1 Then
    If Me.btnguardar.Enabled = False Then
        Call busquedavista
        'btnBuscar_Click
    Else
        MsgBox "Cancele la Operacion en la ficha antes de hacer una Busqueda", vbCritical, "Atencion"
        Me.SSTab1.Tab = 0
        Exit Sub
    End If
End If



End Sub






Private Sub MostrarchoferesXfactura()
    If (rs.BOF And rs.EOF) = False Then
        frmTRANSPORTEPORFACTURA.lblcodchofer.Caption = rs.Fields("Codigo").Value
        If IsNull(rs.Fields("RazonSocial").Value) = False Then
          frmTRANSPORTEPORFACTURA.lblnombchofer.Caption = rs.Fields("RazonSocial").Value
        End If
    End If
End Sub






