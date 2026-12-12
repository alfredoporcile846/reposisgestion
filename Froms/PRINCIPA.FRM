VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form Principal 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Sistema de Gestion Comercial de "
   ClientHeight    =   10080
   ClientLeft      =   2745
   ClientTop       =   1170
   ClientWidth     =   16140
   ClipControls    =   0   'False
   FillColor       =   &H00FFFFFF&
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   8.25
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   ForeColor       =   &H00000000&
   Icon            =   "PRINCIPA.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   10080
   ScaleWidth      =   16140
   Begin VB.CommandButton Command2 
      Caption         =   "Command2"
      Height          =   735
      Left            =   2160
      TabIndex        =   9
      Top             =   7200
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.CommandButton btanordenpago 
      Caption         =   "O. Pagos"
      Height          =   835
      Left            =   240
      Picture         =   "PRINCIPA.frx":0CCA
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   5760
      Width           =   1155
   End
   Begin VB.CommandButton btncuentacorriente 
      Caption         =   "Cuenta Cte."
      Height          =   835
      Left            =   240
      Picture         =   "PRINCIPA.frx":110C
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   4920
      Width           =   1155
   End
   Begin VB.CommandButton btnrecibos 
      Caption         =   "Recibos"
      Height          =   835
      Left            =   240
      Picture         =   "PRINCIPA.frx":21D6
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   4080
      Width           =   1155
   End
   Begin VB.CommandButton btnfacturas 
      Caption         =   "Facturas"
      Height          =   835
      Left            =   240
      Picture         =   "PRINCIPA.frx":32A0
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   3240
      Width           =   1155
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Productos"
      Height          =   835
      Left            =   240
      Picture         =   "PRINCIPA.frx":436A
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   2400
      Width           =   1155
   End
   Begin VB.CommandButton btnProveedor 
      Caption         =   "Proveedores"
      Height          =   835
      Left            =   240
      Picture         =   "PRINCIPA.frx":5434
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1560
      Width           =   1155
   End
   Begin VB.CommandButton btnclientes 
      Caption         =   "Clientes"
      Height          =   835
      Left            =   240
      Picture         =   "PRINCIPA.frx":6276
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   720
      Width           =   1155
   End
   Begin MSComctlLib.StatusBar sttMain 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   0
      Top             =   9705
      Width           =   16140
      _ExtentX        =   28469
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   3
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   2
            Object.Width           =   1764
            MinWidth        =   1764
            TextSave        =   "NÚM"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   22931
            MinWidth        =   22931
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   6
            Object.Width           =   5292
            MinWidth        =   5292
            TextSave        =   "06/12/2026"
         EndProperty
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Image ImageTapa 
      Height          =   4215
      Left            =   3360
      Stretch         =   -1  'True
      Top             =   2040
      Width           =   9375
   End
   Begin VB.Label lblcodigoautorizacion 
      Caption         =   "0"
      Height          =   255
      Left            =   3120
      TabIndex        =   10
      Top             =   7320
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.Label lblflato 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Menu mnuArchivos 
      Caption         =   "&Archivos"
      Begin VB.Menu mnuArchCli 
         Caption         =   "Actualización de &Clientes"
         Shortcut        =   ^C
      End
      Begin VB.Menu mnuArchProv 
         Caption         =   "Actualización de &Proveedores"
         Shortcut        =   ^P
      End
      Begin VB.Menu mnuActProvGast 
         Caption         =   "Actualización de Proveed. (&Gastos)"
      End
      Begin VB.Menu actualizacionvendedores 
         Caption         =   "Actualización de Vendedores"
      End
      Begin VB.Menu mnutransportes 
         Caption         =   "Actualización de Transportes"
      End
      Begin VB.Menu actualchoferes 
         Caption         =   "Actualización de C&hoferes"
      End
      Begin VB.Menu line1 
         Caption         =   "-"
      End
      Begin VB.Menu Tipoproducto 
         Caption         =   "Actualización de Rubros"
      End
      Begin VB.Menu SubRubross 
         Caption         =   "Actualización de Sub Rubros"
      End
      Begin VB.Menu mnuArchArt 
         Caption         =   "Actualización &de Productos"
      End
      Begin VB.Menu preciosxexccel 
         Caption         =   "Actualización de &Precios por Excel "
      End
      Begin VB.Menu mnuInsumo 
         Caption         =   "Actualización de Insumo"
         Visible         =   0   'False
      End
      Begin VB.Menu inxpro 
         Caption         =   "Actualiz. de insumos por producto"
         Visible         =   0   'False
      End
      Begin VB.Menu line2 
         Caption         =   "-"
      End
      Begin VB.Menu mnuActBancos 
         Caption         =   "Actualización de &Bancos"
      End
      Begin VB.Menu mnuArchCtasBanc 
         Caption         =   "Actualización de C&uentas Bancarias"
      End
      Begin VB.Menu line23 
         Caption         =   "-"
      End
      Begin VB.Menu mnuArchCondPag 
         Caption         =   "Actualiz. C&ond Cobros a Clientes"
      End
      Begin VB.Menu mnuGCActCondP 
         Caption         =   "&Actualiz. Cond Pagos a Proveedores"
      End
      Begin VB.Menu Separador 
         Caption         =   "-"
      End
      Begin VB.Menu mnuSalir 
         Caption         =   "&Salir"
      End
      Begin VB.Menu gggg 
         Caption         =   "gggg"
         Checked         =   -1  'True
         Visible         =   0   'False
      End
   End
   Begin VB.Menu mnuClientes 
      Caption         =   "&Gestión Venta"
      WindowList      =   -1  'True
      Begin VB.Menu mnuComprobantes 
         Caption         =   "Comprobantes"
         Begin VB.Menu mnuMovCompFac 
            Caption         =   "&Facturas"
            Shortcut        =   ^F
            Visible         =   0   'False
         End
         Begin VB.Menu mnuMovCompND 
            Caption         =   "Nota de Dé&bito"
            Visible         =   0   'False
         End
         Begin VB.Menu mnuNC 
            Caption         =   "&Nota de Crédito"
            Visible         =   0   'False
         End
         Begin VB.Menu mnuMovCompRecib 
            Caption         =   "&Recibos"
         End
         Begin VB.Menu menuremitos 
            Caption         =   "R&emitos"
         End
         Begin VB.Menu remiprovi 
            Caption         =   "Remito Provisorio"
         End
         Begin VB.Menu menuclipedidos 
            Caption         =   "Pedidos"
         End
         Begin VB.Menu menupresupuestos 
            Caption         =   "Presupuestos"
         End
         Begin VB.Menu menuconsigna 
            Caption         =   "Consigna&ción"
            Visible         =   0   'False
         End
         Begin VB.Menu menuremitocomun 
            Caption         =   "Co&mún"
            Visible         =   0   'False
         End
         Begin VB.Menu Cpteseletro 
            Caption         =   "Generación de Compbtes Eletrónicos"
         End
      End
      Begin VB.Menu mnuMovCtaCte 
         Caption         =   "C&uentas Corrientes"
      End
      Begin VB.Menu compensaclientes 
         Caption         =   "&Compensaciones por creditos y adelantos"
      End
      Begin VB.Menu mnuMovSaldImp 
         Caption         =   "&Saldos Impagos"
      End
      Begin VB.Menu mnuBalance 
         Caption         =   "&Balance de Deudores"
      End
      Begin VB.Menu balancexcodigo 
         Caption         =   "&B. de Deudores (x Codigo)"
      End
      Begin VB.Menu clexvendedor 
         Caption         =   "C&lientes_ vendedores"
         Visible         =   0   'False
      End
      Begin VB.Menu clientesxdia 
         Caption         =   "Clientes por dia"
         Visible         =   0   'False
      End
   End
   Begin VB.Menu mnuGestComp 
      Caption         =   "&Gestión Compra"
      Begin VB.Menu mnuGCIncComp 
         Caption         =   "&Incorporación de Compbtes."
      End
      Begin VB.Menu mnuGCIncReci 
         Caption         =   "&Ordenes de Pago"
      End
      Begin VB.Menu menuordcompra 
         Caption         =   "O&rdenes de Compra"
         Visible         =   0   'False
      End
      Begin VB.Menu compensaNC 
         Caption         =   "&Compensaciones por creditos"
      End
      Begin VB.Menu linep 
         Caption         =   "-"
      End
      Begin VB.Menu mnuGCCtaCte 
         Caption         =   "&Consulta de Cta. Cte."
      End
      Begin VB.Menu mnuGCSaldImp 
         Caption         =   "Consulta de &Saldos Impagos"
      End
      Begin VB.Menu bxprove 
         Caption         =   "&Balance de Deudas"
      End
   End
   Begin VB.Menu menutesoreria 
      Caption         =   "Tesorería"
      Begin VB.Menu menubancos 
         Caption         =   "Bancos"
         Begin VB.Menu mnuMovDepBanc 
            Caption         =   "&Depósitos Bancarios"
         End
         Begin VB.Menu menuextraciones 
            Caption         =   "&Extracciones "
         End
         Begin VB.Menu mnuAcreditacionCheques 
            Caption         =   "&Acreditación de Cheques y ECHEQ"
         End
         Begin VB.Menu VerExtractosbancarios 
            Caption         =   "&Extractos Bancarios"
         End
      End
      Begin VB.Menu menucheques 
         Caption         =   "Cheques"
         Begin VB.Menu mnuRegCheques 
            Caption         =   "&Registro cheques"
         End
      End
      Begin VB.Menu menucaja 
         Caption         =   "Caja"
         Begin VB.Menu estadocaja 
            Caption         =   "&Estado de caja"
         End
         Begin VB.Menu movdecaja 
            Caption         =   "&Movimientos de caja"
            Enabled         =   0   'False
            Visible         =   0   'False
         End
      End
   End
   Begin VB.Menu menlogstock 
      Caption         =   "Logística y Stock"
      Begin VB.Menu menudestinos 
         Caption         =   "Destinos"
      End
      Begin VB.Menu esstock 
         Caption         =   "Estados de Stock"
      End
      Begin VB.Menu eys 
         Caption         =   "Entradas y Salidas"
      End
      Begin VB.Menu movstock 
         Caption         =   "Movimientos"
      End
      Begin VB.Menu movinsumos 
         Caption         =   "Insumos"
      End
   End
   Begin VB.Menu m_CONT 
      Caption         =   "Contabilidad"
   End
   Begin VB.Menu menuprod 
      Caption         =   "Producción"
      Begin VB.Menu menuingprod 
         Caption         =   "Ingresos de producción"
      End
   End
   Begin VB.Menu mnuListados 
      Caption         =   "&Listados"
      Begin VB.Menu mnuListArch 
         Caption         =   "A&rchivos"
         Begin VB.Menu mnuListCli 
            Caption         =   "&Clientes"
            Visible         =   0   'False
         End
         Begin VB.Menu mnuListProv 
            Caption         =   "&Proveedores"
            Visible         =   0   'False
         End
         Begin VB.Menu mnuListArt 
            Caption         =   "Productos(Articulos)"
         End
         Begin VB.Menu menuInventarios 
            Caption         =   "Listado para Inventarios"
            Visible         =   0   'False
         End
         Begin VB.Menu menustockporcodigo 
            Caption         =   "Listado Stock de Insumos (por Codigo)"
            Visible         =   0   'False
         End
         Begin VB.Menu menustockdeinsumospordesc 
            Caption         =   "Listado Stock de Insumos (por Descripcion)"
            Visible         =   0   'False
         End
         Begin VB.Menu listprov 
            Caption         =   "Listado de Proveedores"
         End
         Begin VB.Menu listclientes 
            Caption         =   "Listado de Clientes"
         End
      End
      Begin VB.Menu line0 
         Caption         =   "-"
      End
      Begin VB.Menu menuabasto 
         Caption         =   "ABASTO"
         Visible         =   0   'False
      End
      Begin VB.Menu consvtas 
         Caption         =   "Consulta de ventas"
      End
      Begin VB.Menu vxvend 
         Caption         =   "Informe de ventas y cobranzas"
      End
      Begin VB.Menu fcpendientes 
         Caption         =   "Facturas Pendientes"
      End
      Begin VB.Menu TFXperiodo 
         Caption         =   "Totales de facturacion"
      End
      Begin VB.Menu comixvendedor 
         Caption         =   "Listado de Comisiones x Vendedor(cobranzas))"
      End
      Begin VB.Menu ventasporrubross 
         Caption         =   "Ranking de ventas por rubros"
      End
      Begin VB.Menu l10 
         Caption         =   "-"
      End
      Begin VB.Menu cheqbajas 
         Caption         =   "Listado de salida de Cheques"
         Visible         =   0   'False
      End
      Begin VB.Menu checartera 
         Caption         =   "Listado de cheques en cartera por cliente "
      End
      Begin VB.Menu chepropios 
         Caption         =   "Listado de cheques propios"
      End
      Begin VB.Menu rtcheq 
         Caption         =   "Listado de cheques terceros "
      End
      Begin VB.Menu trabcheq 
         Caption         =   "Listado de cheques rechazados"
      End
      Begin VB.Menu infog 
         Caption         =   "Informe de Ret. Ganancias"
      End
      Begin VB.Menu infiibb 
         Caption         =   "Informe de Ret. Ingresos Brutos"
         Visible         =   0   'False
      End
      Begin VB.Menu Infopercepciones 
         Caption         =   "Informe de Percepciones"
         Visible         =   0   'False
      End
      Begin VB.Menu ppIIBB 
         Caption         =   "Presentación de Percepciones de IIBB"
         Visible         =   0   'False
      End
      Begin VB.Menu PreretIIBB 
         Caption         =   "Presentación de Retenciones de IIBB"
         Visible         =   0   'False
      End
      Begin VB.Menu citiventas 
         Caption         =   "Presentación  CITI Compras y Vtas RG 3685  "
      End
      Begin VB.Menu l4 
         Caption         =   "-"
      End
      Begin VB.Menu recitotales 
         Caption         =   "Listado de recibos totales"
      End
      Begin VB.Menu hclientes 
         Caption         =   "Historial de Recibos"
         Visible         =   0   'False
      End
      Begin VB.Menu hrxc 
         Caption         =   "Historial de Recibos con cheques "
      End
      Begin VB.Menu line20 
         Caption         =   "-"
      End
      Begin VB.Menu ListOP 
         Caption         =   "Listado de Ordenes de Pago"
      End
      Begin VB.Menu linea21 
         Caption         =   "-"
      End
      Begin VB.Menu listpruebas 
         Caption         =   "Listado de Pruebas"
         Visible         =   0   'False
         Begin VB.Menu NListado_1 
            Caption         =   "Listado_1"
         End
         Begin VB.Menu NListado_2 
            Caption         =   "Listado_2"
         End
         Begin VB.Menu NListado_3 
            Caption         =   "Listado_3"
         End
      End
      Begin VB.Menu totz 
         Caption         =   "Totales Z"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuListSubVent 
         Caption         =   "&Subdiario IVA Ventas"
      End
      Begin VB.Menu menuconveniomulti 
         Caption         =   "Listado de Convenio Multilateral"
      End
      Begin VB.Menu mnuListGestComp 
         Caption         =   "Subdiario IVA &Compras"
      End
      Begin VB.Menu PosicionIVA 
         Caption         =   "Listado de Posición de IVA"
      End
      Begin VB.Menu menu_separ2 
         Caption         =   "-"
         Visible         =   0   'False
      End
      Begin VB.Menu menu_cargacerti 
         Caption         =   "Carga de Certificaciones RECIBOS pend."
         Visible         =   0   'False
      End
      Begin VB.Menu menu_rubrosppales 
         Caption         =   "Rubros princpales por Proveedor"
         Visible         =   0   'False
      End
   End
   Begin VB.Menu mnuUtil 
      Caption         =   "&Utilidades"
      Begin VB.Menu mnuMed 
         Caption         =   "&Medidas"
      End
      Begin VB.Menu mnuNroComp 
         Caption         =   "&Nro. Comprobante"
      End
      Begin VB.Menu opsistema 
         Caption         =   "&Opciones del Sistema"
      End
      Begin VB.Menu comisioness 
         Caption         =   "&Comisiones"
         Visible         =   0   'False
      End
      Begin VB.Menu mnucargaIniciales 
         Caption         =   "&Cargas Iniciales"
         Begin VB.Menu mnusaldosPro 
            Caption         =   "&Proveedores"
         End
         Begin VB.Menu mnuSaldosCli 
            Caption         =   "&Clientes"
         End
         Begin VB.Menu mnuCargaCheques 
            Caption         =   "C&heques"
         End
      End
   End
   Begin VB.Menu seg 
      Caption         =   "Seguridad"
      Begin VB.Menu Admusers 
         Caption         =   "Usuarios"
      End
      Begin VB.Menu MnPuestosTrab 
         Caption         =   "Puestos de trabajo"
      End
      Begin VB.Menu m_Comprob_Puestos 
         Caption         =   "Comprobantes por puestos"
      End
   End
End
Attribute VB_Name = "Principal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Dim lFirstActivate As Boolean
Dim sGrid As String
Dim nOldLinea As Long
Dim sConn As New ADODB.Connection
Dim sRs As New ADODB.Recordset

Const K_TITULO = "Sistema de Gestion"
Dim nAcceso As Long
Dim nAnchoAcceso As Long


Private Sub actualchoferes_Click()

frmAMBChoferes.Show vbModal
End Sub

Private Sub actualizacionvendedores_Click()

frmABMVENDEDORES.Show vbModal




End Sub

Private Sub Admusers_Click()
'frmNivelesAccesos.Show vbModal
    frmUsuarios.Show vbModal
End Sub

Private Sub balancexcodigo_Click()
    FormBALANCEDEUDORESCLIENTESXCODIGO.Show vbModal
End Sub

Private Sub btanordenpago_Click()

frmordpago.Show vbModal


End Sub

Private Sub btnclientes_Click()

frmABMCLIENTES.Show vbModal


End Sub

Private Sub btncuentacorriente_Click()

FormCTACTECLIENTES.Show vbModal


End Sub

Private Sub btnfacturas_Click()

'FormFac.Show vbModal


frmFACTELETRO.Show

End Sub

Private Sub btnProveedor_Click()

frmProveedores.Show vbModal


End Sub

Private Sub btnrecibos_Click()

FormRECIBOS.Show vbModal


End Sub

Private Sub bxprove_Click()

'FormBALANCEDEUDORESPROVEEDORES.Show vbModal

FormBALANCEDEUDORESPROVEEDORES.Show




End Sub

Private Sub comisiones_Click()
    frmrptCOMISIONES.Show vbModal
End Sub





Private Sub chepropios_Click()
    frmRPtchequespropios.Show vbModal
End Sub

Private Sub citiventas_Click()

frmPRESENTACIONCITIVENTAS.Show vbModal




End Sub

Private Sub clexvendedor_Click()


frmCOMISIONES.Show vbModal



End Sub

Private Sub clientesxdia_Click()

FormCLIXDIASVEND.Show vbModal




End Sub

Private Sub comisioness_Click()

frmCOMISIONES.Show vbModal

End Sub

Private Sub comixvendedor_Click()

frmcomisionesXXvededor.Show

End Sub

Private Sub Command1_Click()

frmABMFICHADEPRODUCTOS.Show vbModal


End Sub

Private Sub Command2_Click()

FormPRUEBATXT.Show vbModal



End Sub

Private Sub compensaclientes_Click()


frmimputacionesCLIENTES.Show vbModal

End Sub

Private Sub compensaNC_Click()

frmimputacionesproveedores.Show vbModal



End Sub

Private Sub consvtas_Click()
    frmVTAXPRODUCTO11.Show vbModal
End Sub

Private Sub checartera_Click()


frmRPTchequesencartera.Show vbModal



End Sub

Private Sub cheqbajas_Click()

frmrptbalancedeudoresporviaj.Show vbModal



End Sub

Private Sub Cpteseletro_Click()
    frmFACTELETRO.Show vbModal
End Sub





Private Sub esstock_Click()
    frmEstadoStock.Show vbModal
End Sub

Private Sub estadocaja_Click()

frmCajaPlanilla2.Show vbModal



End Sub

Private Sub eys_Click()

frmEntradasysalidas.Show vbModal



End Sub

Private Sub fcpendientes_Click()

FormFACTURASPENDIENTESS.Show


'DataReportFCPENDIENTES.Show vbModal


End Sub

Private Sub Form_Activate()
    If lFirstActivate Then
        lFirstActivate = False
    End If
End Sub

Private Sub Form_Load()
    Dim strDb As String

    If App.PrevInstance Then
        MsgBox "Atención EL Sistema Probablemente Ya se ha Cargado", vbInformation, "ATENCION"
        Unload Me
        End
    End If
    
    
    LogearUsuario
    Set oEmpp = New CEmpresas
    Call oEmpp.Cargar(1)
    
    
    If Len(Trim$(oEmpp.ImagenTapa)) > 0 Then
        Set Me.ImageTapa.Picture = LoadPicture(oEmpp.ImagenTapa)
    End If
    
    
    
    
    Call CenterWin(Me)
    Call CentrarImagen




    lFirstActivate = True
    'nAcceso = NONE
    nAnchoAcceso = 0
    'nImagen = 0
    'Load frmEstado



    ' 1era implementacion

'Principal.preciosxexccel.Enabled = False
'Principal.estadocaja.Enabled = False
'Principal.movdecaja.Enabled = False



Principal.menuconsigna.Enabled = False
'Principal.menuremitos.Enabled = False
Principal.menuInventarios.Enabled = False



'Principal.esstock.Enabled = False
'Principal.eys.Enabled = False
'Principal.movstock.Enabled = False


Principal.menustockporcodigo.Enabled = False
Principal.menustockdeinsumospordesc.Enabled = False

Principal.cheqbajas.Enabled = False


'Principal.ppIIBB.Enabled = False

Principal.hclientes.Enabled = False
'Principal.hrxc.Enabled = False
'Principal.MenuLiqhaberes.Enabled = False


'Principal.trabcheq.Enabled = False
'Principal.rtcheq.Enabled = False
'Principal.vxvend.Enabled = False
Principal.clexvendedor.Enabled = False

    'menuremitos.Visible = False
    'remiprovi.Visible = False




    'MsgBox "Su configuración regional cambiará a sep.decimales='.' y sep.miles=','", vbInformation, "Aviso"
    Call SetLocaleInfo(GetSystemDefaultLCID(), LOCALE_SDECIMAL, ".")
    Call SetLocaleInfo(GetSystemDefaultLCID(), LOCALE_SMONDECIMALSEP, ".")
    Call SetLocaleInfo(GetSystemDefaultLCID(), LOCALE_STHOUSAND, ",")
    Call SetLocaleInfo(GetSystemDefaultLCID(), LOCALE_SMONTHOUSANDSEP, ",")














End Sub



Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)

' If MsgBox("¿Desea abandonar el Sistema?", vbYesNo + vbQuestion, kATENCION) = vbYes Then
'        MsgBox "Su configuración regional cambiará a sep.decimales=',' y sep.miles='.'", vbInformation, "Aviso"
'        Call SetLocaleInfo(GetSystemDefaultLCID(), LOCALE_SDECIMAL, ",")
'        Call SetLocaleInfo(GetSystemDefaultLCID(), LOCALE_SMONDECIMALSEP, ",")
'        Call SetLocaleInfo(GetSystemDefaultLCID(), LOCALE_STHOUSAND, ".")
'        Call SetLocaleInfo(GetSystemDefaultLCID(), LOCALE_SMONTHOUSANDSEP, ".")
'        Call IncorporarUsuarioEnCurso(False, strGLOBAL_ActualUser)
'    End
' Else
'    Cancel = 1
' End If


End Sub





Private Sub Salida()
 If MsgBox("¿Desea abandonar el programa?", vbYesNo + vbQuestion, kATENCION) = vbYes Then
    Call IncorporarUsuarioEnCurso(False, strGLOBAL_ActualUser)
    End
 Else

 End If
End Sub





Private Sub gggg_Click()

If gggg.Checked Then

MsgBox ""

End If


End Sub

Private Sub hclientes_Click()

frmrptHISTORIALDERECIBOS.Show vbModal

End Sub

Private Sub hrxc_Click()

frmrptHISTORIALDERECIBOSCONCHEQUES.Show vbModal



End Sub

Private Sub infiibb_Click()
    frmrptINFORMERETINGBRUTOSS.Show vbModal
End Sub

Private Sub infog_Click()
    frmrptINFORMERETGANANCIAS.Show vbModal
End Sub

Private Sub Infopercepciones_Click()

frmrptINFORMEPERCEPCIONES.Show vbModal



End Sub

Private Sub inxpro_Click()


frmINSUMOSPORPRODUCTOS.Show vbModal

End Sub

Private Sub lblflato_Click()

    If lblflato.BorderStyle = 1 Then
        lblflato.BorderStyle = 0
    Else
        lblflato.BorderStyle = 1
        sConn.ConnectionString = ConnectPRUEBA
        On Error Resume Next
        sConn.Open
        If Err.Number = -2147467259 Then
            MsgBox ""
            lblflato.BorderStyle = 0
        End If
        sConn.Close
    End If


End Sub

Private Sub listclientes_Click()

'frmRPTCLIENTES.Show vbModal


frmLISTADOClientesPropeg.Show




End Sub

Private Sub ListOP_Click()

frmRPTOrdenesdePago.Show vbModal



End Sub

Private Sub listprov_Click()

'frmRPTPROVEEDORES.Show vbModal


'frmLISTADOProveepropeg.Show vbModal


End Sub


Private Sub m_Comprob_Puestos_Click()
    frmPuestosComprobantes.Show vbModal

End Sub

Private Sub menu_rubrosppales_Click()

frmRUBROXPROVEEDOR.Show

End Sub

Private Sub menuabasto_Click()

 frmRPTABASTO.Show vbModal

End Sub

Private Sub menuconveniomulti_Click()


frmLISTADOConvenioMulti.Show


End Sub

Private Sub menuextraciones_Click()
    frmBcoExtracciones.Show vbModal
End Sub





Private Sub menuremitos_Click()
    FormREMITOS.Show vbModal
End Sub

Private Sub MnPuestosTrab_Click()
frmPuestos.Show vbModal
End Sub

Private Sub mnuActBancos_Click()
    frmAMBBancos.Show vbModal
End Sub

Private Sub mnuActProvGast_Click()
    frmProveedoresGASTOS.Show vbModal
End Sub

Private Sub mnuArchArt_Click()
    frmABMFICHADEPRODUCTOS.Show vbModal
End Sub

Private Sub mnuArchCli_Click()
    frmABMCLIENTES.Show vbModal
End Sub

Private Sub mnuArchCondPag_Click()
    FrmCondPagoClientes.Show vbModal
End Sub

Private Sub mnuArchCtasBanc_Click()
    frmAMBCUENTASDEBANCO.Show vbModal
End Sub

Private Sub mnuArchProv_Click()

frmProveedores.Show vbModal



End Sub

Private Sub mnuBalance_Click()

FormBALANCEDEUDORESCLIENTES.Show

End Sub

Private Sub mnuCargaCheques_Click()

frmSALDOSINICIALESCHEQUES.Show vbModal





End Sub



Private Sub mnuGCActCondP_Click()
    FrmCondPagoProveedores.Show vbModal
End Sub

Private Sub mnuGCCtaCte_Click()
    'FormCTACTEPROVEEDORES.Show vbModal
    FormCTACTEPROVEEDORES.Show
End Sub

Private Sub mnuGCIncComp_Click()

frmCompras.Show vbModal




End Sub

Private Sub mnuGCIncReci_Click()

frmordpago.Show vbModal



End Sub

Private Sub mnuGCSaldImp_Click()

'FormSALDOSIMPAGOSPROVEEDORES.Show vbModal

FormSALDOSIMPAGOSPROVEEDORES.Show



End Sub

Private Sub mnuInsumo_Click()
    frmInsumos.Show vbModal


End Sub

Private Sub mnuListArt_Click()

    frmListadoProdXprovee.Show vbModal

End Sub

Private Sub mnuListGestComp_Click()

frmivacompras.Show vbModal



End Sub

Private Sub mnuListSubVent_Click()

frmlistivaventas.Show


End Sub

Private Sub mnuMovCompFac_Click()

FormFac.Show vbModal



End Sub

Private Sub mnuMovCompND_Click()

FormNOTASDEDEBITO.Show vbModal




End Sub

Private Sub mnuMovCompRecib_Click()

FormRECIBOS.Show vbModal



End Sub

Private Sub mnuMovCtaCte_Click()


'FormCTACTECLIENTES.Show vbModal


FormCTACTECLIENTES.Show 'vbModal



FormCTACTECLIENTESProgpeg.Show


End Sub

Private Sub mnuMovDepBanc_Click()

frmdepositos.Show vbModal

End Sub

Private Sub mnuMovSaldImp_Click()

FormSALDOSIMPAGOSCLIENTES.Show vbModal



End Sub

Private Sub mnuNC_Click()

FormNOTASDECREDITOS.Show vbModal



End Sub

Private Sub mnuNroComp_Click()
    frmNumerosComprobantes.Show vbModal
End Sub

Private Sub mnuRegCheques_Click()

frmCheques.Show vbModal

End Sub

Private Sub mnuSaldosCli_Click()

frmSALDOSINICIALESCLIENTES.Show vbModal



End Sub

Private Sub mnusaldosPro_Click()

frmSALDOSINICIALESPROVEEDORES.Show vbModal




End Sub

Private Sub mnusalir_Click()
Call Salida
End Sub

Private Sub mnutransportes_Click()
frmTransportes.Show vbModal
End Sub

Private Sub movdecaja_Click()


frmOperacionesdeCaja.Show vbModal



End Sub

Private Sub movinsumos_Click()


frmMovdeINSUMOS.Show vbModal



End Sub

Private Sub movstock_Click()

frmMovdeStock.Show vbModal




End Sub

Private Sub NListado_1_Click()


OPIMPRIMIR = "ABMVENDEDORES"

FormPassCOMISIONES.Show vbModal




End Sub

Private Sub NListado_2_Click()


OPIMPRIMIR = "VENDXCLIENTESXCOMI"

FormPassCOMISIONES.Show vbModal

'frmCOMISIONES.Show vbModal


End Sub

Private Sub opsistema_Click()

frmOPCIONESDELSISTEMA.Show vbModal



End Sub

Private Sub PosicionIVA_Click()

frmPosicionIVA.Show vbModal

End Sub

Private Sub ppIIBB_Click()

frmPRESENTACIONIIBB.Show vbModal




End Sub

Private Sub preciosxexccel_Click()

frmImportActprecios.Show vbModal



End Sub

Private Sub PreretIIBB_Click()

frmPRESENTACIONRETIIBB.Show vbModal


End Sub

Private Sub recitotales_Click()
    frmrptrecibosTOTALESEFECTIVOCHE.Show vbModal
End Sub

Private Sub remiprovi_Click()

FormREMITOSPROVISORIOS.Show vbModal



End Sub

Private Sub rtcheq_Click()

frmRPTTRABAJOCONCHEQUES.Show vbModal


End Sub

Private Sub SubRubross_Click()

frmAMBSubTiposXTipos.Show vbModal




End Sub

Private Sub TFXperiodo_Click()







lblcodigoautorizacion.Caption = "0"



With frmLogOn_Inicial



    'Principal


    .lblDestino.Caption = "TotalesFCs"
    .Show vbModal

End With




If lblcodigoautorizacion.Caption = "4007" Then
    FormRPTtotalfacturaciondelPeriodo.Show
End If



End Sub

Private Sub Tipoproducto_Click()

frmAMBTIPODEPRODUCTO.Show vbModal

End Sub

Private Sub totz_Click()

frmCONSULCIERREZ.Show vbModal

End Sub

Private Sub trabcheq_Click()

'frmRPTTRABAJOCONCHEQUES.Show vbModal

frmRPTTRABAJOCONCHEQUES22.Show vbModal


End Sub

Private Sub ventasporrubross_Click()


frmListadoRankingRubrosss.Show




End Sub

Private Sub mnuAcreditacionCheques_Click()
    If Not mnuMovDepBanc.Enabled Or Not mnuMovDepBanc.Visible Then Exit Sub
    frmAcreditacionCheques.Show vbModal
End Sub

Private Sub VerExtractosbancarios_Click()
    frmextracto.Show vbModal
End Sub

Private Sub vxvend_Click()

frmVTAXPXVENDEDOR.Show

End Sub


Private Sub LogearUsuario()

    ' Login obligatorio al iniciar el sistema (20261110):
    ' usuario + clave (tabla pass) y puesto asignado (pass.IdPuesto).
    ' Sin login no entra al sistema.
    Load frmLogin
    frmLogin.Show vbModal

    If strGLOBAL_ActualUser = "" Then
        ' Cancelo el login: sale del sistema
        End
    End If

    Me.Caption = K_TITULO & " - " & strGLOBAL_Empresa & " - " & strGLOBAL_ActualUser & " (" & strGLOBAL_ActualPuesto & ") - " & Format(dGLOBAL_Entrada, "dd/mm/yyyy hh:nn")
    
End Sub


Private Sub CentrarImagen()
    With Me.ImageTapa
        .Left = (Me.ScaleWidth - .Width) \ 2
        .Top = ((Me.ScaleHeight - .Height) \ 2) - 1300
    End With
End Sub


