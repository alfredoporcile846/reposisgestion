VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmBUSCLIENTES 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Busqueda de clientes"
   ClientHeight    =   7740
   ClientLeft      =   6015
   ClientTop       =   1275
   ClientWidth     =   8505
   Icon            =   "frmBUSCLIENTES.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7740
   ScaleWidth      =   8505
   Begin VB.Frame Frame2 
      Height          =   1455
      Left            =   0
      TabIndex        =   3
      Top             =   0
      Width           =   8295
      Begin VB.TextBox txtCUIT 
         Height          =   285
         Left            =   120
         TabIndex        =   10
         Top             =   1080
         Width           =   2295
      End
      Begin VB.CommandButton btnBuscar 
         Caption         =   "Buscar"
         Height          =   705
         Left            =   7200
         Picture         =   "frmBUSCLIENTES.frx":0442
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   240
         Width           =   900
      End
      Begin VB.CommandButton Command1 
         Height          =   705
         Left            =   6240
         Picture         =   "frmBUSCLIENTES.frx":09CC
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   240
         Width           =   900
      End
      Begin VB.TextBox txtBusdescripcion 
         Height          =   285
         Left            =   1440
         TabIndex        =   1
         Top             =   480
         Width           =   4455
      End
      Begin VB.TextBox txtbuscodigo 
         Height          =   285
         Left            =   120
         TabIndex        =   0
         Top             =   480
         Width           =   1215
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "CUIT/CUIL:"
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
         TabIndex        =   11
         Top             =   840
         Width           =   1155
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
         TabIndex        =   7
         Top             =   240
         Width           =   900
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
   End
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
      Left            =   7440
      Picture         =   "frmBUSCLIENTES.frx":1C1A
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   6840
      Width           =   900
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Height          =   5295
      Left            =   0
      TabIndex        =   8
      Top             =   1440
      Width           =   8295
      _ExtentX        =   14631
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
   Begin VB.Label Lblidbus 
      BorderStyle     =   1  'Fixed Single
      Caption         =   "0"
      DataField       =   "ID"
      DataSource      =   "AdoControlBus"
      Height          =   255
      Left            =   0
      TabIndex        =   9
      Top             =   6840
      Visible         =   0   'False
      Width           =   2175
   End
End
Attribute VB_Name = "frmBUSCLIENTES"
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

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Function Busquedadatos()




    Dim ssql As String
    
    MousePointer = vbHourglass
    
    ssql = ""
    
    If Len(Trim$(Me.txtBusCodigo.Text)) > 0 Then
        'ssql = " trim(Ucase(Clientes.CodCli)) LIKE '%" & UCase(Me.txtbuscodigo.Text) & "%'"
        
        If IsNumeric(Me.txtBusCodigo.Text) = False Then
            MousePointer = vbNormal
            Exit Function
        End If
        
        
        ssql = "  CodCli = " & CLng(Me.txtBusCodigo.Text) & "  "
    
    
    
    End If
    
    
    If Len(Trim$(Me.txtBusDescripcion.Text)) > 0 Then
        ssql = IIf(Len(ssql) > 0, ssql & " AND ", "")
        ssql = ssql & " Clientes.Razonsoc LIKE '%" & Trim$(Me.txtBusDescripcion.Text) & "%'  "
    End If
    
    If Len(Trim$(Me.txtCuit.Text)) > 0 Then
        ssql = IIf(Len(ssql) > 0, ssql & " AND ", "")
        ssql = ssql & " Clientes.Cuit LIKE   '%" & Me.txtCuit.Text & "%'  "
    End If
    
    
    
    AdoControlBus.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0; " & _
                                    IIf(Principal.lblflato.BorderStyle = 0, Connect, ConnectPRUEBA)

    
    AdoControlBus.RecordSource = " SELECT Clientes.id, Clientes.CodCli as Codigo , Clientes.Razonsoc as Nombre , cuit  " & _
                                 " From Clientes Where  Clientes.Activo = 1   " & IIf(Len(ssql) > 0, " AND " & ssql, "") & "   ORDER BY Clientes.Razonsoc "

    
    
    AdoControlBus.Refresh
    Set DataGrid1.DataSource = AdoControlBus.Recordset
    DataGrid1.Columns(0).Width = 0 ' iD
    DataGrid1.Columns(1).Width = 1500 ' codigo
    DataGrid1.Columns(2).Width = 5000  ' Descripcion
    DataGrid1.Columns(3).Width = 1200    ' Unidad
    'DataGrid1.Columns(4).Width = 0   ' localidad
    
    MousePointer = vbNormal
    
    
    'DataGrid1.Col = 1
    'DataGrid1.TabIndex = 0

    



End Function


Private Sub Command1_Click()

txtBusCodigo.Text = ""
txtBusDescripcion.Text = ""
txtCuit.Text = ""
'Call cargotipos
Call Busquedadatos



End Sub

Private Sub DataGrid1_DblClick()
    
    If OPIMPRIMIR = "FACTURABUSQ" Then
        Call FormFac.cargadatos(Me.lblIDBUS.Caption)
    ElseIf OPIMPRIMIR = "BUSXFACTCLIENTESBUSQUEDA" Then
        Call FormFac.CLIENTEPARABUSQ(Me.lblIDBUS.Caption)
    ElseIf OPIMPRIMIR = "REMITOSBUSQ" Then
        Call FormREMITOS.cargadatos(Me.lblIDBUS.Caption)
    ElseIf OPIMPRIMIR = "BUSQREMIXCLIENTES" Then
        Call FormREMITOS.CLIENTEPARABUSQ(Me.lblIDBUS.Caption)
    ElseIf OPIMPRIMIR = "NOTADECREDITOBUSQ" Then
        Call FormNOTASDECREDITOS.cargadatos(Me.lblIDBUS.Caption)
    ElseIf OPIMPRIMIR = "BUSQNCREDITOXCLIENTES" Then
        Call FormNOTASDECREDITOS.CLIENTEPARABUSQ(Me.lblIDBUS.Caption)
    ElseIf OPIMPRIMIR = "NOTADEDEBITOBUSQ" Then
        Call FormNOTASDEDEBITO.cargadatos(Me.lblIDBUS.Caption)
    ElseIf OPIMPRIMIR = "BUSQNDEBITOXCLIENTES" Then
        Call FormNOTASDEDEBITO.CLIENTEPARABUSQ(Me.lblIDBUS.Caption)
    ElseIf OPIMPRIMIR = "BUSRECIBOSCLIENTES" Then
        Call FormRECIBOS.CLIENTERECIBUSQ(Me.lblIDBUS.Caption)
    ElseIf OPIMPRIMIR = "CONSCLICTACTE" Then
        Call FormCTACTECLIENTES.CLIENTEPARABUSQ(Me.lblIDBUS.Caption)
        
        
        
        
        
        
        
    ElseIf OPIMPRIMIR = "CONSCLICTACTEPG" Then
        Call FormCTACTECLIENTESProgpeg.CLIENTEPARABUSQ(Me.lblIDBUS.Caption)
        
        
        
        
        
        
        
    ElseIf OPIMPRIMIR = "CONSCLIIMPAGOS" Then
        Call FormSALDOSIMPAGOSCLIENTES.CLIENTEPARABUSQ(Me.lblIDBUS.Caption)
    ElseIf OPIMPRIMIR = "RPTHISTRECICLIENTES" Then
        Call frmrptHISTORIALDERECIBOS.ADDCLIENTEREPORTE(Me.lblIDBUS.Caption)
    ElseIf OPIMPRIMIR = "RPTHISTRECICLIENTESCONCHEQUES" Then
            Call frmrptHISTORIALDERECIBOSCONCHEQUES.ADDCLIENTEREPORTE(Me.lblIDBUS.Caption)
    ElseIf OPIMPRIMIR = "SALDOINICIALCLIENTE" Then
        Call frmSALDOSINICIALESCLIENTES.CLIENTEPARABUSQ(Me.lblIDBUS.Caption)
    ElseIf OPIMPRIMIR = "SALDOINICIALCHEQUE" Then
        Call frmSALDOSINICIALESCHEQUES.CLIENTEPARABUSQ(Me.lblIDBUS.Caption)
    ElseIf OPIMPRIMIR = "BUSXRECICLIENTESBUSQUEDA" Then
        Call FormRECIBOS.CLIENTEPARABUSQRECIBOS(Me.lblIDBUS.Caption)
    ElseIf OPIMPRIMIR = "REMITOSPROVISORIOSBUSQ" Then
        Call FormREMITOSPROVISORIOS.cargadatos(Me.lblIDBUS.Caption)
    
    ElseIf OPIMPRIMIR = "ADDAMOVSTOCK" Then
        Call frmMovdeStock.CLIENTEBUSQMOVSTOCK(Me.lblIDBUS.Caption)
    
    ElseIf OPIMPRIMIR = "MODALICUOTACLIENTES" Then
        Call FormMODALICUOTASCLIENTES.CLIENTESALICUOTAS(Me.lblIDBUS.Caption)
    
    ElseIf OPIMPRIMIR = "BALCTEXCOD" Then
        Call FormBALANCEDEUDORESCLIENTESXCODIGO.CalcularSaldosxcliente(Me.lblIDBUS.Caption)
        
    ElseIf OPIMPRIMIR = "COMPENSA_CLIENTE" Then

        Call frmimputacionesCLIENTES.CLIENTEPARABUSQ(Me.lblIDBUS.Caption)
    
    
    
    ElseIf OPIMPRIMIR = "LTDOVentas" Then
        With frmlistivaventas
            Call .CLIENTEPARABUSQ(Me.lblIDBUS.Caption)
        End With
    
    
    
    
    
    End If
    
    Unload Me


End Sub

Private Sub DataGrid1_KeyPress(KeyAscii As Integer)

If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    
    If IsNumeric(Me.lblIDBUS) Then
        If OPIMPRIMIR = "FACTURABUSQ" Then
            Call FormFac.cargadatos(Me.lblIDBUS.Caption)
        ElseIf OPIMPRIMIR = "BUSXFACTCLIENTESBUSQUEDA" Then
            Call FormFac.CLIENTEPARABUSQ(Me.lblIDBUS.Caption)
        ElseIf OPIMPRIMIR = "REMITOSBUSQ" Then
            Call FormREMITOS.cargadatos(Me.lblIDBUS.Caption)
        ElseIf OPIMPRIMIR = "BUSQREMIXCLIENTES" Then
            Call FormREMITOS.CLIENTEPARABUSQ(Me.lblIDBUS.Caption)
        ElseIf OPIMPRIMIR = "NOTADECREDITOBUSQ" Then
            Call FormNOTASDECREDITOS.cargadatos(Me.lblIDBUS.Caption)
        ElseIf OPIMPRIMIR = "BUSQNCREDITOXCLIENTES" Then
            Call FormNOTASDECREDITOS.CLIENTEPARABUSQ(Me.lblIDBUS.Caption)
        ElseIf OPIMPRIMIR = "NOTADEDEBITOBUSQ" Then
            Call FormNOTASDEDEBITO.cargadatos(Me.lblIDBUS.Caption)
        ElseIf OPIMPRIMIR = "BUSQNDEBITOXCLIENTES" Then
            Call FormNOTASDEDEBITO.CLIENTEPARABUSQ(Me.lblIDBUS.Caption)
        ElseIf OPIMPRIMIR = "BUSRECIBOSCLIENTES" Then
            Call FormRECIBOS.CLIENTERECIBUSQ(Me.lblIDBUS.Caption)
        ElseIf OPIMPRIMIR = "CONSCLICTACTE" Then
            Call FormCTACTECLIENTES.CLIENTEPARABUSQ(Me.lblIDBUS.Caption)
        
        
        
        ElseIf OPIMPRIMIR = "CONSCLICTACTEPG" Then
            Call FormCTACTECLIENTESProgpeg.CLIENTEPARABUSQ(Me.lblIDBUS.Caption)
        
        
        
        ElseIf OPIMPRIMIR = "CONSCLIIMPAGOS" Then
            Call FormSALDOSIMPAGOSCLIENTES.CLIENTEPARABUSQ(Me.lblIDBUS.Caption)
        ElseIf OPIMPRIMIR = "RPTHISTRECICLIENTES" Then
            Call frmrptHISTORIALDERECIBOS.ADDCLIENTEREPORTE(Me.lblIDBUS.Caption)
        
        ElseIf OPIMPRIMIR = "RPTHISTRECICLIENTESCONCHEQUES" Then
            Call frmrptHISTORIALDERECIBOSCONCHEQUES.ADDCLIENTEREPORTE(Me.lblIDBUS.Caption)
        
        ElseIf OPIMPRIMIR = "SALDOINICIALCLIENTE" Then
            Call frmSALDOSINICIALESCLIENTES.CLIENTEPARABUSQ(Me.lblIDBUS.Caption)
        ElseIf OPIMPRIMIR = "SALDOINICIALCHEQUE" Then
            Call frmSALDOSINICIALESCHEQUES.CLIENTEPARABUSQ(Me.lblIDBUS.Caption)
        ElseIf OPIMPRIMIR = "BUSXRECICLIENTESBUSQUEDA" Then
            Call FormRECIBOS.CLIENTEPARABUSQRECIBOS(Me.lblIDBUS.Caption)
        ElseIf OPIMPRIMIR = "REMITOSPROVISORIOSBUSQ" Then
            Call FormREMITOSPROVISORIOS.cargadatos(Me.lblIDBUS.Caption)
        ElseIf OPIMPRIMIR = "ADDAMOVSTOCK" Then
            Call frmMovdeStock.CLIENTEBUSQMOVSTOCK(Me.lblIDBUS.Caption)
        ElseIf OPIMPRIMIR = "MODALICUOTACLIENTES" Then
            Call FormMODALICUOTASCLIENTES.CLIENTESALICUOTAS(Me.lblIDBUS.Caption)
        
        ElseIf OPIMPRIMIR = "BALCTEXCOD" Then
            Call FormBALANCEDEUDORESCLIENTESXCODIGO.CalcularSaldosxcliente(Me.lblIDBUS.Caption)
        
        ElseIf OPIMPRIMIR = "COMPENSA_CLIENTE" Then

            Call frmimputacionesCLIENTES.CLIENTEPARABUSQ(Me.lblIDBUS.Caption)
        
        
        ElseIf OPIMPRIMIR = "LTDOVentas" Then
            With frmlistivaventas
                Call .CLIENTEPARABUSQ(Me.lblIDBUS.Caption)
            End With
        
        
        
        
        End If
    End If
    Unload Me
End If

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


Private Sub txtbuscodigo_KeyPress(KeyAscii As Integer)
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
