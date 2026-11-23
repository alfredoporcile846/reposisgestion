VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form FrmCondPagoClientes 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Condiciones de Pago de Clientes"
   ClientHeight    =   4425
   ClientLeft      =   2865
   ClientTop       =   3765
   ClientWidth     =   10455
   ForeColor       =   &H80000008&
   Icon            =   "FrmCondPagoClientes.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   4425
   ScaleWidth      =   10455
   Begin MSDataGridLib.DataGrid DataGrid1 
      Height          =   2775
      Left            =   120
      TabIndex        =   14
      Top             =   720
      Width           =   10215
      _ExtentX        =   18018
      _ExtentY        =   4895
      _Version        =   393216
      AllowUpdate     =   0   'False
      AllowArrows     =   0   'False
      HeadLines       =   1
      RowHeight       =   19
      TabAction       =   2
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
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   375
      Left            =   3960
      Top             =   3840
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   661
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
   Begin VB.CommandButton btnBaja 
      Caption         =   "Eliminar"
      Height          =   600
      Left            =   1800
      Picture         =   "FrmCondPagoClientes.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   3720
      Width           =   855
   End
   Begin VB.CommandButton btnModificacion 
      Caption         =   "Modificar"
      Height          =   600
      Left            =   960
      Picture         =   "FrmCondPagoClientes.frx":058C
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   3720
      Width           =   855
   End
   Begin VB.CommandButton btnCancelar 
      Cancel          =   -1  'True
      Caption         =   "Cerrar"
      Height          =   600
      Left            =   9480
      Picture         =   "FrmCondPagoClientes.frx":06D6
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   3720
      Width           =   870
   End
   Begin VB.CommandButton btnGuardar 
      Caption         =   "Guardar"
      Height          =   600
      Left            =   8640
      Picture         =   "FrmCondPagoClientes.frx":0820
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   3720
      Width           =   855
   End
   Begin VB.CommandButton btnAlta 
      Caption         =   "Alta"
      Height          =   600
      Left            =   120
      Picture         =   "FrmCondPagoClientes.frx":096A
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   3720
      Width           =   855
   End
   Begin VB.TextBox txtPorcentaje 
      DataField       =   "Cancela"
      DataSource      =   "Adodc1"
      Height          =   315
      Left            =   7560
      TabIndex        =   3
      Top             =   360
      Width           =   2775
   End
   Begin VB.TextBox txtFormula 
      DataField       =   "Formula"
      DataSource      =   "Adodc1"
      Height          =   315
      Left            =   4920
      TabIndex        =   2
      Top             =   360
      Width           =   2415
   End
   Begin VB.TextBox txtDescripcion 
      DataField       =   "Descripcion"
      DataSource      =   "Adodc1"
      Height          =   315
      Left            =   1080
      TabIndex        =   1
      Top             =   360
      Width           =   3735
   End
   Begin VB.TextBox txtCodigo 
      DataField       =   "Codigo"
      DataSource      =   "Adodc1"
      Height          =   315
      Left            =   120
      TabIndex        =   0
      Top             =   360
      Width           =   855
   End
   Begin VB.Label Label8 
      Caption         =   "Porc. de Cancelación  (030+060+100)"
      DataSource      =   "datCondPago"
      Height          =   315
      Left            =   7560
      TabIndex        =   8
      Top             =   120
      Width           =   3495
   End
   Begin VB.Label Label6 
      Alignment       =   1  'Right Justify
      Caption         =   "(Ej: 030+060+090)"
      Height          =   315
      Left            =   6000
      TabIndex        =   7
      Top             =   120
      Width           =   1335
   End
   Begin VB.Label Label5 
      Caption         =   "Formula:"
      Height          =   315
      Left            =   4920
      TabIndex        =   6
      Top             =   120
      Width           =   855
   End
   Begin VB.Label Label2 
      Caption         =   "Descripcion:"
      Height          =   315
      Left            =   1080
      TabIndex        =   5
      Top             =   120
      Width           =   1095
   End
   Begin VB.Label Label1 
      Caption         =   "Codigo:"
      Height          =   315
      Left            =   120
      TabIndex        =   4
      Top             =   120
      Width           =   735
   End
End
Attribute VB_Name = "FrmCondPagoClientes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim lFirstActivate As Boolean
Dim lInEdit As Boolean
Dim lNew As Boolean


Dim conn As New ADODB.Connection





Private Sub btnAlta_Click()
    Dim a As Integer
    Call EnableEdit
    Adodc1.Recordset.MoveLast
    a = Adodc1.Recordset.Fields("Codigo").Value + 1
    lNew = True
    Adodc1.Recordset.AddNew
    Me.txtCodigo.Text = a
    Me.txtCodigo.Enabled = False
    Me.txtDescripcion.SetFocus
End Sub

Private Sub btnBaja_Click()
 If Adodc1.Recordset.RecordCount > 0 Then
    Adodc1.Recordset.Delete
    Adodc1.Recordset.MoveLast
End If

End Sub

Private Sub btnCancelar_Click()
If lInEdit Then
    EnableEdit False
    If lNew = True Then
        Me.txtDescripcion.Text = "nn"
        Me.Adodc1.Recordset.CancelUpdate
        Me.Adodc1.Recordset.MoveLast
        Me.Adodc1.Recordset.Delete
        Me.Adodc1.Recordset.MoveFirst
    Else
        Me.Adodc1.Recordset.CancelUpdate
    End If
Else
    
    Unload Me

End If


End Sub

Private Sub btnGuardar_Click()
    If lInEdit Then
        Me.Adodc1.Recordset.Update
        EnableEdit False
        Adodc1.Recordset.MoveLast
    End If
    
End Sub

Private Sub btnModificacion_Click()
    If Adodc1.Recordset.RecordCount > 0 Then
        EnableEdit
        lNew = False
        txtCodigo.Enabled = False
        Me.txtDescripcion.SetFocus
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
    
    Adodc1.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0; " & _
                                     Connect

    
    'Me.AdoControlBus.RecordSource = " SELECT Productos.ID as ID , Productos.Codigoart as Codigo  , Productos.Descripcion as Detalle ,  Tipodeproductos.Descripcion as Tipo ,    Productos.ELIMINADO  " & _
                                    " FROM Productos INNER JOIN Tipodeproductos ON Productos.tipo = Tipodeproductos.Codigo " & _
                                    " Where   Eliminado = False  " & IIf(Len(ssql) > 0, " AND " & ssql, "") & "  ORDER BY  Productos.Descripcion "
    
    
    Adodc1.RecordSource = " SELECT Id, Codigo, Descripcion, Formula, FormulaP" & _
                          " FROM CondPago   where  Codigo <> 0    "

    
    
    Adodc1.Refresh
    
    
    
    
    
    
    
    Set DataGrid1.DataSource = Adodc1.Recordset
    
    DataGrid1.Columns(0).Width = 0 ' iD
    DataGrid1.Columns(1).Width = 600 ' codigo
    DataGrid1.Columns(2).Width = 4800  ' descripcion
    DataGrid1.Columns(3).Width = 1900   ' formula
    DataGrid1.Columns(4).Width = 1700   ' formulab
    
    'DataGrid1.Columns(5).Width = 0   ' Eliminado
    'DataGrid1.Columns(6).Width = 1600   'provincia
    'DataGrid1.Columns(7).Width = 1200   'combustible
    
    
    
    
    'MousePointer = vbNormal
    
    
    'DataGrid1.Col = 1
    'DataGrid1.TabIndex = 0


    
    
    
    
    
    
    
    
    
    
    Call PieDeFormulario(Me)
End Sub

Private Sub EnableEdit(Optional lEdit As Boolean = True)
    lInEdit = lEdit
    
    txtCodigo.Enabled = lEdit
    txtDescripcion.Enabled = lEdit
    txtFormula.Enabled = lEdit
    txtPorcentaje.Enabled = lEdit
    
    
    
    
    Me.DataGrid1.Enabled = Not lEdit
    
    btnAlta.Enabled = Not lEdit
    btnBaja.Enabled = Not lEdit
    btnModificacion.Enabled = Not lEdit
    btnGuardar.Enabled = lEdit
    btnCancelar.Caption = IIf(lEdit, "Cancelar", "cerrar")
    
    'lNew = IIf(lEdit, lNew, False)
End Sub

