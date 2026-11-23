VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmProveedoresGASTOS 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Actualización de Proveedores(Gastos)"
   ClientHeight    =   4965
   ClientLeft      =   2070
   ClientTop       =   3255
   ClientWidth     =   9705
   Icon            =   "frmProveedoresGASTOS.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4965
   ScaleWidth      =   9705
   Begin TabDlg.SSTab SSTab1 
      Height          =   4575
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9645
      _ExtentX        =   17013
      _ExtentY        =   8070
      _Version        =   393216
      Style           =   1
      Tabs            =   2
      TabHeight       =   520
      TabCaption(0)   =   "Datos de Proveedores"
      TabPicture(0)   =   "frmProveedoresGASTOS.frx":0442
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Frame3"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Framecomandos"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Frame1"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).ControlCount=   3
      TabCaption(1)   =   "Busqueda"
      TabPicture(1)   =   "frmProveedoresGASTOS.frx":045E
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "lblIDBUS"
      Tab(1).Control(1)=   "AdoControlBus"
      Tab(1).Control(2)=   "DataGrid1"
      Tab(1).Control(3)=   "Frame2"
      Tab(1).Control(4)=   "btnBuscar"
      Tab(1).ControlCount=   5
      Begin VB.CommandButton btnBuscar 
         Caption         =   "Buscar"
         Height          =   675
         Left            =   -66840
         Style           =   1  'Graphical
         TabIndex        =   32
         Top             =   600
         Width           =   1260
      End
      Begin VB.Frame Frame2 
         Height          =   855
         Left            =   -74880
         TabIndex        =   27
         Top             =   480
         Width           =   7935
         Begin VB.TextBox txtBusCodigo 
            Height          =   285
            Left            =   120
            TabIndex        =   29
            Top             =   360
            Width           =   1095
         End
         Begin VB.TextBox txtBusDescripcion 
            Height          =   285
            Left            =   1320
            TabIndex        =   28
            Top             =   360
            Width           =   5295
         End
         Begin VB.Label Label18 
            AutoSize        =   -1  'True
            Caption         =   "Codigo"
            Height          =   195
            Left            =   120
            TabIndex        =   31
            Top             =   120
            Width           =   495
         End
         Begin VB.Label Label19 
            AutoSize        =   -1  'True
            Caption         =   "Razón Social"
            Height          =   195
            Left            =   1320
            TabIndex        =   30
            Top             =   120
            Width           =   945
         End
      End
      Begin VB.Frame Frame1 
         Height          =   3495
         Left            =   120
         TabIndex        =   13
         Top             =   360
         Width           =   8415
         Begin VB.TextBox txtNombre 
            DataField       =   "Nombre"
            DataSource      =   "adcProveedor"
            Height          =   315
            Left            =   120
            TabIndex        =   20
            Top             =   480
            Width           =   4815
         End
         Begin VB.TextBox txtlocalidad 
            DataField       =   "Localidad"
            DataSource      =   "adcProveedor"
            Height          =   315
            Left            =   120
            TabIndex        =   19
            Top             =   1080
            Width           =   3015
         End
         Begin VB.TextBox txtCuit 
            DataField       =   "CUIT"
            DataSource      =   "adcProveedor"
            Height          =   315
            Left            =   5040
            TabIndex        =   18
            Top             =   480
            Width           =   3015
         End
         Begin VB.ComboBox cmbIVA 
            Height          =   315
            Left            =   120
            Style           =   2  'Dropdown List
            TabIndex        =   17
            Top             =   1680
            Width           =   2295
         End
         Begin VB.ComboBox cmbprovincias 
            DataField       =   "IVA"
            DataSource      =   "adcProveedor"
            Height          =   315
            Left            =   3240
            Style           =   2  'Dropdown List
            TabIndex        =   16
            Top             =   1080
            Width           =   2655
         End
         Begin VB.TextBox txtObs 
            DataField       =   "Fax"
            DataSource      =   "adcProveedor"
            Height          =   675
            Left            =   120
            TabIndex        =   15
            Top             =   2280
            Width           =   8055
         End
         Begin VB.CheckBox ChkprovActivoSN 
            Caption         =   "Activo"
            Height          =   195
            Left            =   120
            TabIndex        =   14
            Top             =   3000
            Width           =   1695
         End
         Begin VB.Label Label2 
            Caption         =   "Razon Sicial:"
            Height          =   255
            Left            =   120
            TabIndex        =   26
            Top             =   240
            Width           =   1215
         End
         Begin VB.Label Label4 
            Caption         =   "Localidad"
            Height          =   255
            Left            =   120
            TabIndex        =   25
            Top             =   840
            Width           =   1215
         End
         Begin VB.Label Label5 
            Caption         =   "Provincia"
            Height          =   255
            Left            =   3240
            TabIndex        =   24
            Top             =   840
            Width           =   1215
         End
         Begin VB.Label Label9 
            Caption         =   "Condicion de IVA"
            Height          =   255
            Left            =   120
            TabIndex        =   23
            Top             =   1440
            Width           =   1815
         End
         Begin VB.Label Label10 
            Caption         =   "CUIT"
            Height          =   255
            Left            =   5040
            TabIndex        =   22
            Top             =   240
            Width           =   1215
         End
         Begin VB.Label Label22 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Observaciones:"
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   120
            TabIndex        =   21
            Top             =   2040
            Width           =   2655
         End
      End
      Begin VB.Frame Framecomandos 
         Height          =   495
         Left            =   120
         TabIndex        =   8
         Top             =   3840
         Width           =   1935
         Begin VB.CommandButton MOVERS 
            Height          =   315
            Index           =   2
            Left            =   1020
            Picture         =   "frmProveedoresGASTOS.frx":047A
            Style           =   1  'Graphical
            TabIndex        =   12
            ToolTipText     =   "Proximo registro"
            Top             =   130
            Width           =   435
         End
         Begin VB.CommandButton MOVERS 
            Height          =   315
            Index           =   0
            Left            =   60
            Picture         =   "frmProveedoresGASTOS.frx":05C4
            Style           =   1  'Graphical
            TabIndex        =   11
            ToolTipText     =   "Primer registro"
            Top             =   130
            Width           =   435
         End
         Begin VB.CommandButton MOVERS 
            Height          =   315
            Index           =   3
            Left            =   1440
            Picture         =   "frmProveedoresGASTOS.frx":070E
            Style           =   1  'Graphical
            TabIndex        =   10
            ToolTipText     =   "Ultimo registro"
            Top             =   130
            Width           =   435
         End
         Begin VB.CommandButton MOVERS 
            Height          =   315
            Index           =   1
            Left            =   480
            Picture         =   "frmProveedoresGASTOS.frx":0858
            Style           =   1  'Graphical
            TabIndex        =   9
            ToolTipText     =   "Anterior registro"
            Top             =   130
            Width           =   435
         End
      End
      Begin VB.Frame Frame3 
         Height          =   3165
         Left            =   8520
         TabIndex        =   1
         Top             =   360
         Width           =   975
         Begin VB.CommandButton btnCancelar 
            Cancel          =   -1  'True
            Caption         =   "Cerrar"
            Height          =   600
            Left            =   60
            Picture         =   "frmProveedoresGASTOS.frx":09A2
            Style           =   1  'Graphical
            TabIndex        =   6
            Top             =   2520
            Width           =   870
         End
         Begin VB.CommandButton btnGuardar 
            Caption         =   "Guardar"
            Height          =   600
            Left            =   60
            Picture         =   "frmProveedoresGASTOS.frx":0AEC
            Style           =   1  'Graphical
            TabIndex        =   5
            Top             =   1920
            Width           =   870
         End
         Begin VB.CommandButton btnModificacion 
            Caption         =   "Modificar"
            Height          =   600
            Left            =   60
            Picture         =   "frmProveedoresGASTOS.frx":0C36
            Style           =   1  'Graphical
            TabIndex        =   4
            Top             =   720
            Width           =   870
         End
         Begin VB.CommandButton btnBaja 
            Caption         =   "Eliminar"
            Height          =   600
            Left            =   60
            Picture         =   "frmProveedoresGASTOS.frx":0D80
            Style           =   1  'Graphical
            TabIndex        =   3
            Top             =   1320
            Width           =   870
         End
         Begin VB.CommandButton btnAlta 
            Caption         =   "Alta"
            Height          =   600
            Left            =   60
            Picture         =   "frmProveedoresGASTOS.frx":0ECA
            Style           =   1  'Graphical
            TabIndex        =   2
            Top             =   120
            Width           =   870
         End
         Begin VB.Label lblFlato 
            BackStyle       =   0  'Transparent
            Height          =   255
            Left            =   7200
            TabIndex        =   7
            Top             =   480
            Width           =   975
         End
      End
      Begin MSDataGridLib.DataGrid DataGrid1 
         Height          =   2655
         Left            =   -74880
         TabIndex        =   33
         Top             =   1440
         Width           =   9255
         _ExtentX        =   16325
         _ExtentY        =   4683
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
         Left            =   -72840
         Top             =   4200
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
      Begin VB.Label lblIDBUS 
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0"
         DataField       =   "Codigo"
         DataSource      =   "AdoControlBus"
         Height          =   255
         Left            =   -74880
         TabIndex        =   34
         Top             =   4200
         Visible         =   0   'False
         Width           =   1935
      End
   End
End
Attribute VB_Name = "frmProveedoresGASTOS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim lFirstActivate As Boolean
Dim lInEdit As Boolean


Dim sRs As New ADODB.Recordset
Dim sConn As New ADODB.Connection
Dim allsql As String

Dim Id As Long
Dim modif As Boolean



Private Sub btnAlta_Click()
modif = False
Call ResetData
EnableEdit True
End Sub

Private Sub btnBaja_Click()


Dim ssql As String


'sSql = "UPDATE Laboratorios SET " & _
               " Nombre = '" & txtNombre.Text & "' ," & _
               " Registro = '" & Me.txtRegistro.Text & "' ," & _
               " Deleted = 0, " & _
               " IdLastUser = '" & GL_UserID & "'" & _
               " WHERE id = " & nId
    
    



If MsgBox("¿Confirma Eliminar?", vbYesNo + vbInformation, "Atencion") = vbYes Then

    ssql = " UPDATE ProvGastos SET  Eliminado = 1 " & _
           " WHERE   Codigo = " & Id

    sConn.Execute ssql

    sRs.Close
    allsql = " SELECT * From ProvGastos where  Eliminado = 0  ORDER BY  RazonSoc "
    sRs.Open allsql, sConn, adOpenDynamic, adLockOptimistic
    Call ResetData
    If (sRs.BOF And sRs.EOF) = False Then
        sRs.MoveFirst
        Call MostrarRegistro
    End If

End If




End Sub

Private Sub btnBuscar_Click()
    Call Busquedadatos
End Sub



Private Sub btnCancelar_Click()

            If lInEdit Then
                ADOCancel sRs
                EnableEdit False
                If ADOLast(sRs) Then
                    Call ResetData
                    Call MostrarRegistro
                End If
                
            Else
                Unload Me
            End If


End Sub

Private Sub btnGuardar_Click()

    Dim sMsg As String
    
    sMsg = ""
    
    If Not Len(Trim$(txtNombre.Text)) > 0 Then
        sMsg = sMsg & Chr(13) & "- Razón Social "
    End If
    
    If Not Len(Trim$(cmbprovincias.Text)) > 0 Then
        sMsg = sMsg & Chr(13) & "- Provincia "
    End If
    
    If Not Len(Trim$(cmbIVA.Text)) > 0 Then
        sMsg = sMsg & Chr(13) & "- Condición de IVA "
    End If
    
    
    If sMsg <> "" Then
        sMsg = "Faltan  datos " & sMsg
        MsgBox sMsg, vbInformation, "Atencion"
        Exit Sub
    Else
        Call GuardarRegistro
        EnableEdit False
    End If
    
    
    If modif = True Then
        sRs.Close
        allsql = " SELECT * From ProvGastos where  Eliminado = 0  ORDER BY  RazonSoc "
        sRs.Open allsql, sConn, adOpenDynamic, adLockOptimistic
    End If


End Sub

Private Sub btnModificacion_Click()
    modif = True
    EnableEdit True

End Sub

Private Sub cmbIVA_KeyPress(KeyAscii As Integer)

KeyAscii = 0

End Sub

Private Sub DataGrid1_DblClick()
    sRs.Close
    sRs.Open " SELECT * FROM ProvGastos  where Codigo =  " & Int(lblIDBUS.Caption), sConn, adOpenDynamic, adLockOptimistic
    Call limpiarcontrolesauto(Me)
    Call MostrarRegistro
    Me.SSTab1.Tab = 0
    sRs.Close
    sRs.Open " SELECT * From ProvGastos where  Eliminado = 0  ORDER BY  RazonSoc  ", sConn, adOpenDynamic, adLockOptimistic
End Sub

Private Sub DataGrid1_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        sRs.Close
        sRs.Open " SELECT * FROM ProvGastos  where Codigo = " & Int(lblIDBUS.Caption), sConn, adOpenDynamic, adLockOptimistic
        Call limpiarcontrolesauto(Me)
        Call MostrarRegistro
        Me.SSTab1.Tab = 0
        sRs.Close
        sRs.Open " SELECT * From ProvGastos where  Eliminado = 0  ORDER BY  RazonSoc  ", sConn, adOpenDynamic, adLockOptimistic
    End If
End Sub

Private Sub Form_Activate()
    If lFirstActivate Then
        lFirstActivate = False
        EnableEdit False
    End If
End Sub

Private Sub Form_Load()
    CenterWin Me
    
    lFirstActivate = True
    SSTab1.Tab = 0
    
    Set sConn = New ADODB.Connection
    sConn.ConnectionString = Connect
    sConn.Open
    
    Set sRs = New ADODB.Recordset
    allsql = " SELECT  * From ProvGastos WHERE    Eliminado= 0  ORDER BY  RazonSoc "
    sRs.Open allsql, sConn, adOpenDynamic, adLockOptimistic
    
    Call ResetData
    EnableEdit False
    If (sRs.BOF And sRs.EOF) = False Then
        Call MostrarRegistro
    End If
    

    Call PieDeFormulario(Me)
End Sub

Function EnableEdit(lEdit As Boolean)
    
    lInEdit = lEdit
    Frame1.Enabled = lEdit
    Framecomandos.Enabled = Not lEdit
    
    Me.SSTab1.TabVisible(1) = Not lEdit
    
    
    btnAlta.Enabled = Not lEdit
    btnBaja.Enabled = Not lEdit
    btnModificacion.Enabled = Not lEdit
    btnGuardar.Enabled = lEdit
    btnCancelar.Caption = IIf(lEdit, "Cancelar", "Cerrar")


End Function

Private Sub Form_Unload(Cancel As Integer)
    sRs.Close
    sConn.Close
    Set sRs = Nothing
    Set sConn = Nothing
End Sub

Private Sub ResetData()
    'Tesetear los valores para un registro nuevo
    Call limpiarcontrolesauto(Me)
    Call fcomboiva
    Call provinciass




End Sub

Private Sub DeleteData()
    'Borra el registro
End Sub

Private Sub MostrarRegistro()
    'Actualiza los controles de muestra de registyro
    With sRs
        If Not .EOF And Not .BOF Then
            'Codigo auto
            'RazonSoc
            'Localidad
            'provincia
            'IVA
            'CUIT
            'Activo
            'Eliminado
            'Obs
            
            Id = .Fields("Codigo").Value
            txtNombre.Text = .Fields("RazonSoc").Value
            txtlocalidad.Text = NullVacio(.Fields("Localidad"))
            Me.cmbprovincias.Text = NullVacio(.Fields("provincia"))
            txtCuit.Text = NullVacio(.Fields("CUIT").Value)
            cmbIVA.Text = NullVacio(.Fields("IVA"))
            txtObs.Text = NullVacio(.Fields("Obs").Value)
            If .Fields("Activo").Value = True Then
                Me.ChkprovActivoSN.Value = 1
            Else
                Me.ChkprovActivoSN.Value = 0
            End If
            
            
            
        End If
    End With
End Sub


Private Sub GuardarRegistro()
    'Actuliza la base con los controles
    'On Error GoTo UnError
    
    Dim okrs As Boolean
    
    If modif = False Then
        sRs.AddNew
    
    Else
        sRs.Close
        sRs.Open "  SELECT  *  From ProvGastos WHERE Codigo  = " & Id, sConn, adOpenDynamic, adLockOptimistic
        If (sRs.BOF And sRs.EOF) = False Then
            okrs = True
        End If
    
    End If
    
    If modif = True And okrs = False Then
        Exit Sub
    End If
    
        'Codigo auto
            'RazonSoc
            'Localidad
            'provincia
            'IVA
            'CUIT
            'Activo
            'Eliminado
            'Obs
        
        sRs.Fields("RazonSoc").Value = txtNombre.Text
        
        If Len(Trim$(Me.txtlocalidad.Text)) > 0 Then
            sRs.Fields("Localidad").Value = txtlocalidad.Text
        End If
        sRs.Fields("provincia").Value = Me.cmbprovincias.Text
        
        If Len(Trim$(Me.cmbIVA.Text)) > 0 Then
            sRs.Fields("IVA").Value = Me.cmbIVA.Text
        End If
        
        If Len(Trim$(Me.txtCuit.Text)) > 0 Then
            sRs.Fields("CUIT").Value = Me.txtCuit.Text
        End If
        
        If Len(Trim$(Me.txtObs.Text)) > 0 Then
            sRs.Fields("Obs").Value = Me.txtObs.Text
        End If
        
        If ChkprovActivoSN.Value = 1 Then
            sRs.Fields("Activo").Value = True
        Else
            sRs.Fields("Activo").Value = False
        End If
        
        sRs!Eliminado = 0
    
        
        sRs.Update
    
    
    
    Exit Sub
    
'UnError:
  '  MsgBox Err.Description, vbOKOnly + vbExclamation, "Error"
  '  ADOCancel sRs
End Sub






Private Sub SSTab1_Click(PreviousTab As Integer)
If SSTab1.Tab = 1 Then
    If Me.btnGuardar.Enabled = False Then
        btnBuscar_Click
    Else
        MsgBox "Cancele la Operacion en la ficha antes de hacer una Busqueda", vbCritical, "Atencion"
        Me.SSTab1.Tab = 0
        Exit Sub
    End If
End If
End Sub




Private Sub MOVERS_Click(Index As Integer)
    Select Case Index
        Case 0
            If ADOFirst(sRs) Then
                Call ResetData
                Call MostrarRegistro
            End If
        Case 1
            If ADOPrev(sRs) Then
                Call ResetData
                Call MostrarRegistro
            End If
        Case 2
            If ADONext(sRs) Then
                Call ResetData
                Call MostrarRegistro
            End If
        Case 3
            If ADOLast(sRs) Then
                Call ResetData
                Call MostrarRegistro
            End If
    
    End Select
End Sub








Private Function fcomboiva()
    cmbIVA.Clear
    cmbIVA.AddItem "0 - Consumidor Final"
    cmbIVA.AddItem "1 - Inscripto"
    cmbIVA.AddItem "2 - No Inscripto"
    cmbIVA.AddItem "3 - Exento"
    cmbIVA.AddItem "4 - Resp. Monotributo"
End Function




Private Function provinciass()

Dim rs As New ADODB.Recordset
rs.Open " SELECT Provincias.Descripcion FROM Provincias order by  Descripcion ", sConn, adLockOptimistic
rs.Requery
If (rs.BOF And rs.EOF) = False Then
    cmbprovincias.Clear
    rs.MoveFirst
    Do While Not rs.EOF
        Me.cmbprovincias.AddItem rs.Fields("Descripcion").Value
        rs.MoveNext
    Loop
End If
rs.Close

End Function







Private Function Busquedadatos()




    Dim ssql As String
    
    MousePointer = vbHourglass
    
    ssql = ""
    
    If Len(Trim$(Me.txtBusCodigo.Text)) > 0 Then
        ssql = "  Codigo LIKE %" & Int(Me.txtBusCodigo.Text) & "% "
    End If
    
    
    If Len(Trim$(Me.txtBusDescripcion.Text)) > 0 Then
        ssql = IIf(Len(ssql) > 0, ssql & " AND ", "")
        ssql = ssql & " TRIM(UCASE(RazonSoc)) LIKE   '%" & UCase(Trim(Me.txtBusDescripcion.Text)) & "%'"
    End If
    
    
    
    AdoControlBus.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0; " & _
                                     Connect


    
    
    
    
    Me.AdoControlBus.RecordSource = " SELECT   Codigo , RazonSoc ,  Localidad , Eliminado ,  Provincia " & _
                                    " From ProvGastos  Where   Eliminado = 0   " & IIf(Len(ssql) > 0, " AND " & ssql, "") & "  ORDER BY   RazonSoc "

    
    
    
    
    
    AdoControlBus.Refresh
    Set DataGrid1.DataSource = AdoControlBus.Recordset
    DataGrid1.Columns(0).Width = 0 ' codigo
    DataGrid1.Columns(1).Width = 3000  ' RazonSoc
    DataGrid1.Columns(2).Width = 2000   ' localidad
    DataGrid1.Columns(3).Width = 0   ' Eliminado
    DataGrid1.Columns(4).Width = 2000   'provincia
    'DataGrid1.Columns(7).Width = 1200   'combustible

    MousePointer = vbNormal
    
    
    DataGrid1.Col = 1
    DataGrid1.SetFocus

    



End Function



















