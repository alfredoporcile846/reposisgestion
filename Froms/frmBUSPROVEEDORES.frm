VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmBUSPROVEEDORES 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Busqueda de proveedores"
   ClientHeight    =   7950
   ClientLeft      =   8550
   ClientTop       =   2850
   ClientWidth     =   8280
   Icon            =   "frmBUSPROVEEDORES.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7950
   ScaleWidth      =   8280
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
      Picture         =   "frmBUSPROVEEDORES.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   6960
      Width           =   900
   End
   Begin VB.Frame Frame2 
      Height          =   1455
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   8175
      Begin VB.TextBox txtnrocuitbusq 
         Height          =   285
         Left            =   120
         TabIndex        =   10
         Top             =   1080
         Width           =   2175
      End
      Begin VB.TextBox txtbuscodigo 
         Height          =   285
         Left            =   120
         TabIndex        =   0
         Top             =   480
         Width           =   1215
      End
      Begin VB.TextBox txtBusdescripcion 
         Height          =   285
         Left            =   1440
         TabIndex        =   1
         Top             =   480
         Width           =   4455
      End
      Begin VB.CommandButton Command1 
         Height          =   705
         Left            =   6240
         Picture         =   "frmBUSPROVEEDORES.frx":074C
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   240
         Width           =   900
      End
      Begin VB.CommandButton btnBuscar 
         Caption         =   "Buscar"
         Height          =   705
         Left            =   7200
         Picture         =   "frmBUSPROVEEDORES.frx":199A
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   240
         Width           =   900
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "CUIT"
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
         Top             =   840
         Width           =   450
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Codigo:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   120
         TabIndex        =   6
         Top             =   240
         Width           =   825
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Nombre:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   1440
         TabIndex        =   5
         Top             =   240
         Width           =   900
      End
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Height          =   5295
      Left            =   0
      TabIndex        =   8
      Top             =   1560
      Width           =   8175
      _ExtentX        =   14420
      _ExtentY        =   9340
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
      Left            =   480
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
   Begin VB.Label lbldestino 
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Label2"
      Height          =   375
      Left            =   10680
      TabIndex        =   12
      Top             =   2760
      Width           =   1935
   End
   Begin VB.Label Lblidbus 
      BorderStyle     =   1  'Fixed Single
      Caption         =   "0"
      DataField       =   "ID"
      DataSource      =   "AdoControlBus"
      Height          =   255
      Left            =   2400
      TabIndex        =   9
      Top             =   7200
      Visible         =   0   'False
      Width           =   2175
   End
End
Attribute VB_Name = "frmBUSPROVEEDORES"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit



Private Sub btnBuscar_Click()
Call Busquedadatos

End Sub

Private Sub BtnSalir_Click()
    Unload Me
End Sub

Private Function Busquedadatos()




    Dim ssql As String
    
    MousePointer = vbHourglass
    
    ssql = ""
    
    If Len(Trim$(Me.txtbuscodigo.Text)) > 0 Then
        
        
        'ssql = " trim(Ucase(Clientes.CodCli)) LIKE '%" & UCase(Me.txtbuscodigo.Text) & "%'"
        'sSql = "  Proveedores.Codigo  like  '%" & txtbuscodigo.Text & "%'  "
    
        ssql = "  Proveedores.Codigo = " & CLng(txtbuscodigo.Text) & "  "
        
    End If
    
    
    If Len(Trim$(Me.txtBusdescripcion.Text)) > 0 Then
        ssql = IIf(Len(ssql) > 0, ssql & " AND ", "")
        ssql = ssql & " Proveedores.RazonSoc LIKE   '%" & Trim$(Me.txtBusdescripcion.Text) & "%'"
    End If
    
    If Len(Trim$(Me.txtnrocuitbusq.Text)) > 0 Then
        ssql = IIf(Len(ssql) > 0, ssql & " AND ", "")
        ssql = ssql & "  Proveedores.CUIT LIKE   '%" & Trim$(Me.txtnrocuitbusq.Text) & "%'"
    End If
    
    
    
    AdoControlBus.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0; " & _
                                     Connect

    
    AdoControlBus.RecordSource = " SELECT Proveedores.Id, Proveedores.Codigo, Proveedores.RazonSoc as Nombre , Proveedores.Nombfantasia , Proveedores.CUIT " & _
                                 " From Proveedores WHERE  Proveedores.Activo = 1 " & _
                                 " AND  Proveedores.Eliminado = 0   " _
                                 & IIf(Len(ssql) > 0, " AND " & ssql, "") _
                                 & " ORDER BY  Proveedores.RazonSoc "
    
    
    
    
    
    
    AdoControlBus.Refresh
    Set DataGrid1.DataSource = AdoControlBus.Recordset
    DataGrid1.Columns(0).Width = 0 ' iD
    DataGrid1.Columns(1).Width = 900 ' codigo
    DataGrid1.Columns(2).Width = 4800  ' nombre
    DataGrid1.Columns(3).Width = 0   ' nombre de fantacia
    
    DataGrid1.Columns(4).Width = 1400   ' cuit
    
    'DataGrid1.Columns(4).Width = 0   ' localidad
    
    MousePointer = vbNormal
    
    
    'DataGrid1.Col = 1
    'DataGrid1.TabIndex = 0

    



End Function


Private Sub Command1_Click()
txtbuscodigo.Text = ""
txtBusdescripcion.Text = ""
'Call cargotipos

Call Busquedadatos



End Sub

Private Sub DataGrid1_DblClick()



If OPIMPRIMIR = "COMPAS" Then
    Call frmCompras.CARGOPROVEEDOR(Me.Lblidbus.Caption)
ElseIf OPIMPRIMIR = "ORPAGO" Then
    Call frmordpago.CARGOPROVEEDOR(Me.Lblidbus.Caption)
ElseIf OPIMPRIMIR = "ORPAGOBUS" Then
    Call frmordpago.PROVEOPPARABUSQ(Me.Lblidbus.Caption)
ElseIf OPIMPRIMIR = "CONSCLICTACTEPROVEE" Then
    Call FormCTACTEPROVEEDORES.PROVPARACTACTEBUSQ(Me.Lblidbus.Caption)
ElseIf OPIMPRIMIR = "IMPAGOSXPROVEE" Then
    Call FormSALDOSIMPAGOSPROVEEDORES.PROVEEIMPAGOPARABUSQ(Me.Lblidbus.Caption)
ElseIf OPIMPRIMIR = "CCBUSPROV" Then
    Call frmCompras.PROVEOPPARABUSQ(Me.Lblidbus.Caption)
ElseIf OPIMPRIMIR = "SALDOINICIALPROVEEDOR" Then
    Call frmSALDOSINICIALESPROVEEDORES.CLIENTEPARABUSQ(Me.Lblidbus.Caption)
ElseIf OPIMPRIMIR = "COMPENSAPROVEEDOR" Then
    Call frmimputacionesproveedores.CLIENTEPARABUSQ(Me.Lblidbus.Caption)
ElseIf OPIMPRIMIR = "MODALICUOTAPROVEEDOR" Then
    Call FormMODALICUOTASPROVEEDORES.PROVEEALICUOTAS(Me.Lblidbus.Caption)
ElseIf OPIMPRIMIR = "ADDPROVXPROD" Then
    Call frmABMFICHADEPRODUCTOS.proveedordelprod(Me.Lblidbus.Caption)

ElseIf OPIMPRIMIR = "ADDPROVLISTPROD" Then
    Call frmListadoProdXprovee.proveedordelprod(Me.Lblidbus.Caption)
ElseIf lbldestino.Caption = "BUSPtos" Then
    With frmBUSPRODUCTOS
        Call .ProveeBUS(Me.Lblidbus.Caption)
    End With
ElseIf lbldestino.Caption = "BUSfichaPtos" Then
    
    With frmABMFICHADEPRODUCTOS
        Call .ProveeBUS(Me.Lblidbus.Caption)
    End With
End If



Unload Me


End Sub

Private Sub DataGrid1_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    
    If IsNumeric(Me.Lblidbus.Caption) Then
        If OPIMPRIMIR = "COMPAS" Then
            Call frmCompras.CARGOPROVEEDOR(Me.Lblidbus.Caption)
        ElseIf OPIMPRIMIR = "ORPAGO" Then
            Call frmordpago.CARGOPROVEEDOR(Me.Lblidbus.Caption)
        ElseIf OPIMPRIMIR = "ORPAGOBUS" Then
            Call frmordpago.PROVEOPPARABUSQ(Me.Lblidbus.Caption)
        ElseIf OPIMPRIMIR = "CONSCLICTACTEPROVEE" Then
            Call FormCTACTEPROVEEDORES.PROVPARACTACTEBUSQ(Me.Lblidbus.Caption)
        ElseIf OPIMPRIMIR = "IMPAGOSXPROVEE" Then
            Call FormSALDOSIMPAGOSPROVEEDORES.PROVEEIMPAGOPARABUSQ(Me.Lblidbus.Caption)
        ElseIf OPIMPRIMIR = "CCBUSPROV" Then
            Call frmCompras.PROVEOPPARABUSQ(Me.Lblidbus.Caption)
        ElseIf OPIMPRIMIR = "SALDOINICIALPROVEEDOR" Then
            Call frmSALDOSINICIALESPROVEEDORES.CLIENTEPARABUSQ(Me.Lblidbus.Caption)
        ElseIf OPIMPRIMIR = "COMPENSAPROVEEDOR" Then
            Call frmimputacionesproveedores.CLIENTEPARABUSQ(Me.Lblidbus.Caption)
        ElseIf OPIMPRIMIR = "MODALICUOTAPROVEEDOR" Then
            Call FormMODALICUOTASPROVEEDORES.PROVEEALICUOTAS(Me.Lblidbus.Caption)
        ElseIf OPIMPRIMIR = "ADDPROVXPROD" Then
            Call frmABMFICHADEPRODUCTOS.proveedordelprod(Me.Lblidbus.Caption)
        
        ElseIf OPIMPRIMIR = "ADDPROVLISTPROD" Then
            Call frmListadoProdXprovee.proveedordelprod(Me.Lblidbus.Caption)
        
        ElseIf lbldestino.Caption = "BUSPtos" Then
            
            With frmBUSPRODUCTOS
                Call .ProveeBUS(Me.Lblidbus.Caption)
            End With
        
        ElseIf lbldestino.Caption = "BUSfichaPtos" Then
            
            With frmABMFICHADEPRODUCTOS
                Call .ProveeBUS(Me.Lblidbus.Caption)
            End With



        
        
        
        
        End If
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


Private Sub txtbuscodigo_KeyPress(KeyAscii As Integer)

'Dim f As String





If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    Call Busquedadatos
    DataGrid1.Col = 2
    'DataGrid1.TabIndex = 0
    Me.DataGrid1.SetFocus
End If


If InStr("0123456789" & Chr(8), Chr(KeyAscii)) = 0 Then KeyAscii = 0



'f = UCase(Chr(KeyAscii))
'KeyAscii = Asc(f)



End Sub

Private Sub txtBusdescripcion_KeyPress(KeyAscii As Integer)

Dim f As String

If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    Call Busquedadatos
    DataGrid1.Col = 2
    'DataGrid1.TabIndex = 0
    Me.DataGrid1.SetFocus
End If



f = UCase(Chr(KeyAscii))
KeyAscii = Asc(f)


End Sub


Private Sub txtnrocuitbusq_KeyPress(KeyAscii As Integer)

If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    Call Busquedadatos
    DataGrid1.Col = 2
    'DataGrid1.TabIndex = 0
    Me.DataGrid1.SetFocus
End If



End Sub

Private Sub txtnrocuitbusq_LostFocus()
    'txtnrocuitbusq.Text = Format(txtnrocuitbusq.Text, "##-########-#")
End Sub








