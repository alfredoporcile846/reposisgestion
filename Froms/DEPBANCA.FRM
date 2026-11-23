VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmdepositos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Depósitos Bancarios"
   ClientHeight    =   7230
   ClientLeft      =   3645
   ClientTop       =   1965
   ClientWidth     =   11790
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   8.25
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   ForeColor       =   &H80000008&
   Icon            =   "DEPBANCA.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   7230
   ScaleWidth      =   11790
   Begin TabDlg.SSTab SSTab1 
      Height          =   6855
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   11535
      _ExtentX        =   20346
      _ExtentY        =   12091
      _Version        =   393216
      Tabs            =   2
      TabHeight       =   520
      TabCaption(0)   =   "Operaciones"
      TabPicture(0)   =   "DEPBANCA.frx":0442
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Label4"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Label3"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Label1"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "EtiTot"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Label9"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "EtiEfectivo"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "EtiTotDep"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "Label14"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "Line2"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "EtiTotCheques"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "Label12"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).Control(11)=   "Label11"
      Tab(0).Control(11).Enabled=   0   'False
      Tab(0).Control(12)=   "Line1"
      Tab(0).Control(12).Enabled=   0   'False
      Tab(0).Control(13)=   "EtiBancos"
      Tab(0).Control(13).Enabled=   0   'False
      Tab(0).Control(14)=   "lblcodbanco"
      Tab(0).Control(14).Enabled=   0   'False
      Tab(0).Control(15)=   "lblnombrebanco"
      Tab(0).Control(15).Enabled=   0   'False
      Tab(0).Control(16)=   "lblnombCuentabco"
      Tab(0).Control(16).Enabled=   0   'False
      Tab(0).Control(17)=   "idctabanco"
      Tab(0).Control(17).Enabled=   0   'False
      Tab(0).Control(18)=   "idbanco"
      Tab(0).Control(18).Enabled=   0   'False
      Tab(0).Control(19)=   "gridcheques"
      Tab(0).Control(19).Enabled=   0   'False
      Tab(0).Control(20)=   "textFecha"
      Tab(0).Control(20).Enabled=   0   'False
      Tab(0).Control(21)=   "TextNroBoleta"
      Tab(0).Control(21).Enabled=   0   'False
      Tab(0).Control(22)=   "bbtnLoadEfectivo"
      Tab(0).Control(22).Enabled=   0   'False
      Tab(0).Control(23)=   "btnEliminar"
      Tab(0).Control(23).Enabled=   0   'False
      Tab(0).Control(24)=   "btnIngresar"
      Tab(0).Control(24).Enabled=   0   'False
      Tab(0).Control(25)=   "cmdguardar"
      Tab(0).Control(25).Enabled=   0   'False
      Tab(0).Control(26)=   "cmdsalir"
      Tab(0).Control(26).Enabled=   0   'False
      Tab(0).Control(27)=   "btnbusqquitarmedico"
      Tab(0).Control(27).Enabled=   0   'False
      Tab(0).Control(28)=   "btnbusqaddmedico"
      Tab(0).Control(28).Enabled=   0   'False
      Tab(0).ControlCount=   29
      TabCaption(1)   =   "Busqueda"
      TabPicture(1)   =   "DEPBANCA.frx":045E
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "grdbusqueda"
      Tab(1).Control(1)=   "Frame1"
      Tab(1).ControlCount=   2
      Begin VB.Frame Frame1 
         Height          =   1455
         Left            =   -74880
         TabIndex        =   29
         Top             =   480
         Width           =   11295
         Begin VB.CommandButton Btnvercheques 
            Caption         =   "Mostrar cheques"
            Height          =   795
            Left            =   7560
            Picture         =   "DEPBANCA.frx":047A
            TabIndex        =   42
            Top             =   360
            Width           =   1035
         End
         Begin VB.CommandButton Command2 
            Caption         =   "...."
            Height          =   285
            Left            =   4800
            TabIndex        =   37
            Top             =   1080
            Width           =   375
         End
         Begin VB.CommandButton Command1 
            Height          =   285
            Left            =   5160
            Picture         =   "DEPBANCA.frx":2174
            Style           =   1  'Graphical
            TabIndex        =   36
            Top             =   1080
            Width           =   375
         End
         Begin VB.CommandButton btnOk 
            Caption         =   "Buscar"
            Height          =   795
            Left            =   9840
            Picture         =   "DEPBANCA.frx":26FE
            Style           =   1  'Graphical
            TabIndex        =   33
            Top             =   360
            Width           =   1035
         End
         Begin VB.CommandButton btnImprimir 
            Caption         =   "Imprimir"
            Height          =   795
            Left            =   8760
            Picture         =   "DEPBANCA.frx":2CFB
            Style           =   1  'Graphical
            TabIndex        =   32
            Top             =   360
            Width           =   1035
         End
         Begin VB.TextBox TextFechaDesde 
            Height          =   285
            Left            =   120
            TabIndex        =   31
            Top             =   420
            Width           =   1275
         End
         Begin VB.TextBox TextFechaHasta 
            Height          =   285
            Left            =   1560
            TabIndex        =   30
            Top             =   420
            Width           =   1275
         End
         Begin VB.Label Label13 
            Appearance      =   0  'Flat
            Caption         =   "Bancos - Cuenta:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   120
            TabIndex        =   41
            Top             =   840
            Width           =   2175
         End
         Begin VB.Label lblidctabancobusq 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "0"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   3120
            TabIndex        =   40
            Top             =   720
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label lblidBcobus 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "0"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   3120
            TabIndex        =   39
            Top             =   360
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label lbldetallebancocuentabusq 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   120
            TabIndex        =   38
            Top             =   1080
            Width           =   4695
         End
         Begin VB.Label Label7 
            BackStyle       =   0  'Transparent
            Caption         =   "Desde"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   120
            TabIndex        =   35
            Top             =   180
            Width           =   1455
         End
         Begin VB.Label Label6 
            Appearance      =   0  'Flat
            BackColor       =   &H00808080&
            BackStyle       =   0  'Transparent
            Caption         =   "Hasta"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   1620
            TabIndex        =   34
            Top             =   180
            Width           =   1455
         End
      End
      Begin VB.CommandButton btnbusqaddmedico 
         Caption         =   "...."
         Height          =   315
         Left            =   5880
         TabIndex        =   21
         Top             =   1080
         Width           =   375
      End
      Begin VB.CommandButton btnbusqquitarmedico 
         Height          =   315
         Left            =   6240
         Picture         =   "DEPBANCA.frx":49F5
         Style           =   1  'Graphical
         TabIndex        =   20
         Top             =   1080
         Width           =   375
      End
      Begin VB.CommandButton cmdsalir 
         Caption         =   "&Salir"
         Height          =   375
         Left            =   10320
         TabIndex        =   13
         Top             =   6120
         Width           =   975
      End
      Begin VB.CommandButton cmdguardar 
         Caption         =   "&Guardar"
         Height          =   375
         Left            =   9240
         TabIndex        =   12
         Top             =   6120
         Width           =   975
      End
      Begin VB.CommandButton btnIngresar 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "Ingresar &Cheque a la Tabla"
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
         Left            =   2040
         TabIndex        =   11
         Top             =   4800
         Width           =   2535
      End
      Begin VB.CommandButton btnEliminar 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "Eliminar item de la tabla"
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
         Left            =   4680
         TabIndex        =   8
         Top             =   4800
         Width           =   2535
      End
      Begin VB.CommandButton bbtnLoadEfectivo 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "Ingresar &Efectivo"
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
         Left            =   120
         TabIndex        =   7
         Top             =   4800
         Width           =   1815
      End
      Begin VB.TextBox TextNroBoleta 
         Height          =   285
         Left            =   1440
         TabIndex        =   2
         Top             =   720
         Width           =   1815
      End
      Begin VB.TextBox textFecha 
         Height          =   285
         Left            =   10080
         TabIndex        =   1
         Top             =   720
         Width           =   1335
      End
      Begin MSFlexGridLib.MSFlexGrid gridcheques 
         Height          =   2895
         Left            =   120
         TabIndex        =   6
         Top             =   1800
         Width           =   11295
         _ExtentX        =   19923
         _ExtentY        =   5106
         _Version        =   393216
         BackColorBkg    =   -2147483633
         HighLight       =   2
         SelectionMode   =   1
      End
      Begin MSFlexGridLib.MSFlexGrid grdbusqueda 
         Height          =   4455
         Left            =   -74880
         TabIndex        =   28
         Top             =   2040
         Width           =   11295
         _ExtentX        =   19923
         _ExtentY        =   7858
         _Version        =   393216
         BackColorBkg    =   -2147483633
      End
      Begin VB.Label idbanco 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   10560
         TabIndex        =   27
         Top             =   1080
         Visible         =   0   'False
         Width           =   855
      End
      Begin VB.Label idctabanco 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   10560
         TabIndex        =   26
         Top             =   1440
         Visible         =   0   'False
         Width           =   855
      End
      Begin VB.Label lblnombCuentabco 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   1440
         TabIndex        =   25
         Top             =   1440
         Width           =   4455
      End
      Begin VB.Label lblnombrebanco 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   1920
         TabIndex        =   24
         Top             =   1080
         Width           =   3975
      End
      Begin VB.Label lblcodbanco 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   1440
         TabIndex        =   23
         Top             =   1080
         Width           =   495
      End
      Begin VB.Label EtiBancos 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         Caption         =   "Bancos:"
         ForeColor       =   &H80000008&
         Height          =   195
         Left            =   200
         TabIndex        =   22
         Top             =   1080
         Width           =   1000
      End
      Begin VB.Line Line1 
         BorderWidth     =   3
         X1              =   120
         X2              =   11400
         Y1              =   5280
         Y2              =   5280
      End
      Begin VB.Label Label11 
         Alignment       =   1  'Right Justify
         Caption         =   "Total Efectivo:"
         Height          =   315
         Left            =   120
         TabIndex        =   19
         Top             =   5400
         Width           =   1335
      End
      Begin VB.Label Label12 
         Alignment       =   1  'Right Justify
         Caption         =   "Total en Cheques:"
         Height          =   315
         Left            =   4320
         TabIndex        =   18
         Top             =   5400
         Width           =   1575
      End
      Begin VB.Label EtiTotCheques 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0.00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   6000
         TabIndex        =   17
         Top             =   5400
         Width           =   1335
      End
      Begin VB.Line Line2 
         BorderWidth     =   3
         X1              =   120
         X2              =   11400
         Y1              =   5880
         Y2              =   5880
      End
      Begin VB.Label Label14 
         Alignment       =   1  'Right Justify
         Caption         =   "Total del Depósito:"
         Height          =   315
         Left            =   8280
         TabIndex        =   16
         Top             =   5400
         Width           =   1695
      End
      Begin VB.Label EtiTotDep 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0.00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   10080
         TabIndex        =   15
         Top             =   5400
         Width           =   1335
      End
      Begin VB.Label EtiEfectivo 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0.00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1560
         TabIndex        =   14
         Top             =   5400
         Width           =   1335
      End
      Begin VB.Label Label9 
         Caption         =   "Total:"
         Height          =   315
         Left            =   9480
         TabIndex        =   10
         Top             =   4800
         Width           =   495
      End
      Begin VB.Label EtiTot 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0.00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   9960
         TabIndex        =   9
         Top             =   4800
         Width           =   1470
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Boleta Nº:"
         Height          =   255
         Left            =   200
         TabIndex        =   5
         Top             =   720
         Width           =   1000
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         Caption         =   "Fecha:"
         Height          =   255
         Left            =   9360
         TabIndex        =   4
         Top             =   720
         Width           =   615
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         Caption         =   "Cuenta:"
         Height          =   255
         Left            =   200
         TabIndex        =   3
         Top             =   1440
         Width           =   1000
      End
   End
End
Attribute VB_Name = "frmdepositos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim conn As New ADODB.Connection








Private Sub bbtnLoadEfectivo_Click()
    
    
    FormIngEfe.lbldestinoop.Caption = "DEPO"
    FormIngEfe.Show vbModal
    Call TotalesBanco

End Sub


Private Sub btnbusqaddmedico_Click()


frmBUS_BCOCUENTA.lblDestino.Caption = "Bus_BcoDeposito"

frmBUS_BCOCUENTA.Show vbModal





End Sub

Private Sub btnbusqquitarmedico_Click()


lblcodbanco.Caption = 0
lblnombrebanco.Caption = ""
lblnombCuentabco.Caption = ""

idbanco.Caption = 0
idctabanco.Caption = 0





End Sub

Private Sub btnEliminar_Click()

Dim strMsgNoSel As String

If gridcheques.Rows > 1 Then
    If MsgBox("¿Desea eliminar el item seleccionado?", vbInformation + vbYesNo, "Aviso") = vbYes Then
        If gridcheques.Rows = 2 Then
            Call ClearGrid(gridcheques)
            gridcheques.Rows = 1
        Else
            gridcheques.RemoveItem (gridcheques.Row)
        End If
        Call TotalesBanco
    End If
End If

End Sub

Private Sub btnIngresar_Click()
    FormIngNroCheque.Show vbModal
    Call TotalesBanco

End Sub

Private Sub cmbCuentas_Change()

End Sub

Private Sub btnOk_Click()

Call busfactu

End Sub

Private Sub Btnvercheques_Click()

frmchequesporDEPOSITO.Show vbModal

End Sub

Private Sub cmdGuardar_Click()

Dim transaccion As Boolean
Dim mensaje As String
On Error GoTo ErrorGuardar
Dim strToScan As String
Dim strsql As String

Dim ChequeOk As Integer
Dim Ds As DAO.Recordset
Dim strMsg  As String
Dim strChkScan As String
Dim bolshowMsg As Variant
Dim varNroCheque As Variant
Dim varFechaCheque As Variant
Dim varbancoCheque  As Variant
Dim VarImpCheque  As Variant
Dim dyChkxReci As DAO.Recordset
Dim Db As Database

bolshowMsg = False
strMsg = "Debe ingresar los siguientes datos..." & Chr(13)
    
'Verifico que esten los datos TODOS
If TextNroBoleta.Text = "" Then
    strMsg = strMsg & Chr(13) & "* El Numero de boleta deposito."
    bolshowMsg = True
End If

If Me.lblcodbanco.Caption = "" Then
    strMsg = strMsg & Chr(13) & "* El banco receptor del deposito."
    bolshowMsg = True
End If

If Me.lblnombCuentabco.Caption = "" Then
    strMsg = strMsg & Chr(13) & "* El numero de cuenta a imputar."
    bolshowMsg = True
End If





If bolshowMsg Then
    MsgBox strMsg, vbInformation, "Atencion"
    TextNroBoleta.SetFocus
    Exit Sub
End If



'---------
'Depósitos.
'---------
conn.BeginTrans
transaccion = True
Call OperacionesBancarias
Call GraboDepositos
conn.CommitTrans
transaccion = False

Call LimpioControles
   
Exit Sub
ErrorGuardar:
    mensaje = Err.Description
    On Error Resume Next
    If transaccion Then conn.RollbackTrans
    MsgBox mensaje, vbExclamation, "No se guardo la operacion bancaria"
End Sub

Private Sub OperacionesBancarias()


Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim sql As String
Dim i As Integer

sql = "select * from operacionesbancarias"
rs.Open sql, conn, adOpenDynamic, adLockOptimistic

For i = 1 To gridcheques.Rows - 1
    rs.AddNew
        rs!DepExt = "DE"
        rs!flato = Principal.lblflato.BorderStyle
        rs!BancoOperacion = Me.lblnombrebanco.Caption
        rs!cuenta = Me.lblnombCuentabco.Caption
        rs!nroboleta = TextNroBoleta.Text
        rs!FechaOperacion = textFecha.Text
        
        
        rs!IDbco = Me.idbanco.Caption
        
        rs!IDcta = Me.idctabanco.Caption
        
        
        If gridcheques.TextMatrix(i, 1) = "Efectivo" Then
            'Items que faltan para completar en efectivo
            rs!ImpEfectivo = gridcheques.TextMatrix(i, 4)
            rs.Update
        Else
            ' Items que faltan ingresar para
            ' completar el deposito de cheques
            
            rs!NroCheque = gridcheques.TextMatrix(i, 1)
            rs!FechaCheque = gridcheques.TextMatrix(i, 2)
            rs!BancoCheque = gridcheques.TextMatrix(i, 3)
            rs!ImpCheque = gridcheques.TextMatrix(i, 4)
            rs!NroInterno = gridcheques.TextMatrix(i, 5)
            rs!idcheque = gridcheques.TextMatrix(i, 0)
            
            rs.Update
            Call CompletoCheque(gridcheques.TextMatrix(i, 0))
        End If
        

Next i


End Sub
Private Sub CompletoCheque(Id As Long)

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim sql As String
sql = "select * from chequexreci where id=" & Id

rs.Open sql, conn, adOpenDynamic, adLockOptimistic

If (rs.BOF And rs.EOF) = False Then
    rs!Utilizado = "S"
    rs!FechaSalida = textFecha.Text
    rs!AQuien = Me.lblnombrebanco.Caption
    rs.Update
End If

rs.Close


End Sub

Private Sub LimpioControles()
 TextNroBoleta.Text = ""
 
 
 Me.lblcodbanco.Caption = 0
 Me.lblnombrebanco.Caption = ""
 
 lblnombCuentabco.Caption = ""
 
 
 
 idbanco.Caption = 0
 
 idctabanco.Caption = 0
 
 
 
 textFecha.Text = ""
 
 
 
 Call ClearGrid(gridcheques)
 gridcheques.Rows = 1
 
 EtiTot.Caption = Format(0, fmtIMPORTE2)
 EtiEfectivo.Caption = Format(0, fmtIMPORTE2)
 EtiTotCheques.Caption = Format(0, fmtIMPORTE2)
 EtiTotDep.Caption = Format(0, fmtIMPORTE2)
 TextNroBoleta.SetFocus


End Sub
Private Sub GraboDepositos()

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset
Dim sql As String

sql = "select * from depositos"
rs.Open sql, conn, adOpenDynamic, adLockOptimistic
rs.AddNew
    rs!nroboleta = TextNroBoleta.Text
    rs!fecha = textFecha.Text
    rs!TotEfec = EtiEfectivo.Caption
    rs!TotCheques = EtiTotCheques.Caption
    rs!total = EtiTotDep.Caption
rs.Update

rs.Close

End Sub
Private Sub cmdsalir_Click()
Unload Me
End Sub

'Private Sub ComboBancos_Click()
'    If ComboBancos.ListIndex > -1 Then
'        LoadComboCuentas
'    End If
'End Sub



Private Sub DefinirTablas()

    'Dim AuxSQL As String

    '=============================
    'Definición de bases de datos.
    '=============================

    '---------
    'Contable.
    '---------
  '  Set dbCont = OpenDatabase(GetPathContable())
 '   Set rsAsientos = dbCont.CreateDynaset("EntAsiento")
 '   Set rsNroAsiento = dbCont.CreateDynaset("NroAsiento")
 '   AuxSQL = "SELECT [Plan_Ctas].CodCta, [Plan_Ctas].[Descripcion] FROM [Plan_Ctas] ORDER BY [Plan_Ctas].CodCta"
 '   Set rsPlanCtas = dbCont.CreateDynaset(AuxSQL)

    '------------
    'Facturación.
    '------------
    'Set dbCtaCte = OpenDatabase(GetPathMDB())
    'Set rsRelac = dbCtaCte.OpenRecordset("Relación")

End Sub

Private Sub LlenoBancos()

'Dim rs As DAO.Recordset
'Dim sql As String

'sql = "select * from bancos"
'Set rs = Db.OpenRecordset(sql, dbOpenSnapshot)
'If rs.RecordCount > 0 Then
'    Do While Not rs.EOF
'        ComboBancos.AddItem rs!Descripcion & " - " & rs!Codigo
'        rs.MoveNext
'    Loop
'End If


End Sub

Private Sub SetetoGrilla()
'******************
'Ancho de Columnas.
'******************
    gridcheques.Rows = 1
    gridcheques.Cols = 6
    gridcheques.ColWidth(0) = 50
    gridcheques.ColWidth(1) = 2355
    gridcheques.ColWidth(2) = 1185
    gridcheques.ColWidth(3) = 3870
    gridcheques.ColWidth(4) = 1440
    
    gridcheques.ColWidth(5) = 0
    
'*******************
'Nombre de Columnas.
'*******************

    gridcheques.Row = 0

    gridcheques.Col = 1
    gridcheques.Text = "Cheque Nº"

    gridcheques.Col = 2
    gridcheques.Text = "Fecha"

    gridcheques.Col = 3
    gridcheques.Text = "Banco"

    gridcheques.Col = 4
    gridcheques.Text = "Importe"
    
    gridcheques.Col = 4
    gridcheques.ColAlignment(4) = 7
    
    gridcheques.Col = 5
    gridcheques.Text = ""
    
    
    
    
End Sub

Private Sub Command1_Click()


lbldetallebancocuentabusq.Caption = ""
lblidBcobus.Caption = 0
lblidctabancobusq.Caption = 0







End Sub

Private Sub Command2_Click()


frmBUS_BCOCUENTA.lblDestino.Caption = "Bus_BcoDepositoBUSQ"

frmBUS_BCOCUENTA.Show vbModal



End Sub

Private Sub Form_Load()

If Principal.lblflato.BorderStyle = 0 Then
    Me.BackColor = &H8000000F
    conn.ConnectionString = Connect
Else
    Me.BackColor = &H80&
    conn.ConnectionString = Connect
End If
conn.Open

Call CenterWin(Me)
Call SetetoGrilla
Call LlenoBancos

Call ConfGriBusq

textFecha.Text = Format(Date, "dd/mm/yyyy")


TextFechaDesde.Text = Format(Date - 60, "dd/mm/yyyy")

Me.TextFechaHasta.Text = Format(Date, "dd/mm/yyyy")


Me.SSTab1.Tab = 0




    Call PieDeFormulario(Me)
End Sub



Private Sub Form_Unload(Cancel As Integer)

    On Error Resume Next
    conn.Close
    Unload FormIngNroCheque


End Sub

Private Sub textFecha_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    textFecha.Text = Format(Date, "dd/mm/yyyy")
    
Else
    KeyAscii = fmtFecha(textFecha, KeyAscii)
End If
End Sub

Private Sub textFecha_LostFocus()
    
    

    Dim a, B, c, d, e, f, Aux1, Aux2 As String

    If Len(textFecha.Text) = 4 Or Len(textFecha.Text) = 5 Then
        Beep
        MsgBox "Debe ingresar la fecha con el formato ddmmaa", 4144, "Error"
        textFecha.SetFocus
        SendKeys "{HOME}" & "+" & "{END}"
    ElseIf Len(textFecha.Text) = 6 Then
        a = Left(textFecha.Text, 2)
        B = Right(Left(textFecha.Text, 4), 2)
        c = Right(textFecha.Text, 2)
        d = Right(a, 1)
        e = Right(B, 1)
        If d = "/" And e = "/" Or d = "-" And e = "-" Then
            textFecha.Text = Format(textFecha.Text, "dd/mm/yy")
        ElseIf d = "/" And e <> "/" Then
            Aux1 = Left(textFecha.Text, 4)
            Aux2 = Right(textFecha.Text, 2)
            textFecha.Text = Format(Aux1 & "/" & Aux2, "dd/mm/yy")
        ElseIf d = "-" And e <> "-" Then
            Aux1 = Left(textFecha.Text, 4)
            Aux2 = Right(textFecha.Text, 2)
            textFecha.Text = Format(Aux1 & "-" & Aux2, "dd/mm/yy")
        ElseIf d <> "/" And e = "/" Or d <> "-" And e = "-" Then
            Beep
            MsgBox "Debe ingresar la fecha correctamente", 4144, "Error"
            textFecha.SetFocus
            SendKeys "{HOME}" & "+" & "{END}"
        Else
            textFecha.Text = a & "/" & B & "/" & c
        End If
    ElseIf Len(textFecha.Text) = 7 Then
        a = Left(textFecha.Text, 2)
        B = Left(textFecha.Text, 3)
        c = Right(textFecha.Text, 3)
        d = Right(a, 1)
        e = Right(B, 1)
        f = Left(c, 1)
        If (d = "/" And f = "/") Or (e = "/" And f = "/") Or (d = "-" And f = "-") Or (e = "-" And f = "-") Then
            textFecha.Text = Format(textFecha.Text, "dd/mm/yy")
        ElseIf (e = "/" And f <> "/") Then
            Aux1 = Left(textFecha.Text, 5)
            Aux2 = Right(textFecha.Text, 2)
            textFecha.Text = Format(Aux1 & "/" & Aux2, "dd/mm/yy")
        ElseIf (e <> "/" And f = "/") Then
            Aux1 = Left(textFecha.Text, 2)
            Aux2 = Right(textFecha.Text, 5)
            textFecha.Text = Format(Aux1 & "/" & Aux2, "dd/mm/yy")
        ElseIf (e = "-" And f <> "-") Then
            Aux1 = Left(textFecha.Text, 5)
            Aux2 = Right(textFecha.Text, 2)
            textFecha.Text = Format(Aux1 & "-" & Aux2, "dd/mm/yy")
        ElseIf (e <> "-" And f = "-") Then
            Aux1 = Left(textFecha.Text, 2)
            Aux2 = Right(textFecha.Text, 5)
            textFecha.Text = Format(Aux1 & "-" & Aux2, "dd/mm/yy")
        End If
    ElseIf Len(textFecha.Text) = 8 Then
        textFecha.Text = Format(textFecha.Text, "dd/mm/yy")
    End If

    If textFecha.Text <> "" And Not IsDate(textFecha.Text) Then
        Beep
        MsgBox "La fecha ingresada es incorrecta", 4144, "Error"
        textFecha.SetFocus
        SendKeys "{HOME}" & "+" & "{END}"
    End If

End Sub











Public Sub TotalesBanco()

Dim i As Integer
Dim total, efectivo, cheques As Currency

total = 0
efectivo = 0
cheques = 0

With frmdepositos
    For i = 1 To .gridcheques.Rows - 1
        If IsNumeric(.gridcheques.TextMatrix(i, 4)) Then
            If .gridcheques.TextMatrix(i, 1) = "Efectivo" Then
                efectivo = efectivo + CCur(.gridcheques.TextMatrix(i, 4))
                total = total + CCur(.gridcheques.TextMatrix(i, 4))
            Else
                cheques = cheques + CCur(.gridcheques.TextMatrix(i, 4))
                total = total + CCur(.gridcheques.TextMatrix(i, 4))
            End If
        End If
    Next
    .EtiEfectivo.Caption = Format(efectivo, fmtIMPORTE2)
    .EtiTotCheques.Caption = Format(cheques, fmtIMPORTE2)
    .EtiTotDep.Caption = Format(total, fmtIMPORTE2)
    .EtiTot.Caption = Format(total, fmtIMPORTE2)
End With


End Sub






















Private Function ConfGriBusq()

Dim s As Integer

With grdbusqueda
    .Clear
    .Cols = 12
    .FixedCols = 2
    
    .Rows = 1
    .ColWidth(0) = 0
    .ColWidth(1) = 300
    .ColWidth(2) = 1300
    .ColWidth(3) = 2100
    .ColWidth(4) = 1800
    .ColWidth(5) = 1300
    .ColWidth(6) = 1300
    .ColWidth(7) = 1300
    .ColWidth(8) = 1300
    .ColWidth(9) = 0
    .ColWidth(10) = 0
    .ColWidth(11) = 0
        
    .TextMatrix(0, 0) = ""
    .TextMatrix(0, 1) = "##"
    .TextMatrix(0, 2) = "Fecha   "
    .TextMatrix(0, 3) = "Banco   "
    .TextMatrix(0, 4) = "Cuenta  "
    .TextMatrix(0, 5) = "Compte. "
    .TextMatrix(0, 6) = "Efectivo"
    .TextMatrix(0, 7) = "Cheques "
    .TextMatrix(0, 8) = "Total   "
    .TextMatrix(0, 9) = ""
    .TextMatrix(0, 10) = ""
    .TextMatrix(0, 11) = ""
        
        
        For s = 2 To 11
            .Row = 0
            .Col = s
            .CellFontBold = True
            .CellBackColor = vbCyan
        
        Next s
        
        
        .ColAlignment(6) = 7
        .ColAlignment(7) = 7
        .ColAlignment(8) = 7
        
        
    End With
    
End Function




Private Function busfactu()


Dim sql As String

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset



Dim fecha As Date
sql = ""

grdbusqueda.Rows = 1


If CDbl(lblidBcobus.Caption) > 0 Then
    
    sql = " AND OperacionesBancarias.IDbco = " & Me.lblidBcobus.Caption & " AND " & " OperacionesBancarias.IDcta = " & lblidctabancobusq.Caption

End If





'AND ((OperacionesBancarias.IDbco)=3) AND ((OperacionesBancarias.IDcta)=1)) " & _







sql = " SELECT OperacionesBancarias.DepExt, OperacionesBancarias.FechaOperacion, OperacionesBancarias.BancoOperacion, OperacionesBancarias.Cuenta, OperacionesBancarias.NroBoleta, Sum(OperacionesBancarias.ImpCheque) AS SumaDeImpCheque, Sum(OperacionesBancarias.ImpEfectivo) AS SumaDeImpEfectivo, OperacionesBancarias.IDbco, OperacionesBancarias.IDcta " & _
      " From OperacionesBancarias " & _
      " GROUP BY OperacionesBancarias.DepExt, OperacionesBancarias.FechaOperacion, OperacionesBancarias.BancoOperacion, OperacionesBancarias.Cuenta, OperacionesBancarias.NroBoleta, OperacionesBancarias.IDbco, OperacionesBancarias.IDcta " & _
      " HAVING  OperacionesBancarias.DepExt='DE' AND  OperacionesBancarias.FechaOperacion Between '" & Format(TextFechaDesde.Text, "yyyymmdd") & "' AND '" & Format(TextFechaHasta.Text, "yyyymmdd") & "' " & _
        IIf(Len(sql) > 0, sql, "") & "" & _
      " ORDER BY OperacionesBancarias.FechaOperacion "





'MsgBox sql



If Principal.lblflato.BorderStyle = 1 Then
    rs.Open sql, conn, adLockOptimistic
Else
    rs.Open sql, conn, adLockOptimistic
End If

If (rs.BOF And rs.EOF) = False Then
    Do While Not rs.EOF
        With grdbusqueda
            .Rows = .Rows + 1
            '.TextMatrix(.Rows - 1, 0) = rs!id
            .TextMatrix(.Rows - 1, 2) = IIf(IsNull(rs!FechaOperacion), "", rs!FechaOperacion)
            .TextMatrix(.Rows - 1, 3) = IIf(IsNull(rs!BancoOperacion), "", rs!BancoOperacion)
            .TextMatrix(.Rows - 1, 4) = IIf(IsNull(rs!cuenta), "", rs!cuenta)
            
            
            .TextMatrix(.Rows - 1, 5) = IIf(IsNull(rs!nroboleta), "", rs!nroboleta)
            
            .TextMatrix(.Rows - 1, 6) = IIf(IsNull(rs!SumaDeImpEfectivo), "", rs!SumaDeImpEfectivo)
            .TextMatrix(.Rows - 1, 6) = Format(.TextMatrix(.Rows - 1, 6), fmtIMPORTE2)
            
            .TextMatrix(.Rows - 1, 7) = IIf(IsNull(rs!SumaDeImpCheque), "", rs!SumaDeImpCheque)
            .TextMatrix(.Rows - 1, 7) = Format(.TextMatrix(.Rows - 1, 7), fmtIMPORTE2)
            
            .TextMatrix(.Rows - 1, 8) = rs!SumaDeImpEfectivo + rs!SumaDeImpCheque
            .TextMatrix(.Rows - 1, 8) = Format(.TextMatrix(.Rows - 1, 8), fmtIMPORTE2)
            
            .TextMatrix(.Rows - 1, 9) = IIf(IsNull(rs!IDbco), 0, rs!IDbco)
            .TextMatrix(.Rows - 1, 10) = IIf(IsNull(rs!IDcta), 0, rs!IDcta)
            
            
            rs.MoveNext
        End With
    Loop
End If





End Function




