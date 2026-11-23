VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmBcoExtracciones 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "  Operaciones de extracciones "
   ClientHeight    =   7260
   ClientLeft      =   2940
   ClientTop       =   2715
   ClientWidth     =   11880
   Icon            =   "frmBcoExtracciones.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7260
   ScaleWidth      =   11880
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
      TabPicture(0)   =   "frmBcoExtracciones.frx":0442
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "idbanco"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "idctabanco"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "lblnombCuentabco"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "lblnombrebanco"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "lblcodbanco"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "EtiBancos"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "Line1"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "Label11"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "Line2"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "EtiEfectivo"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "Label1"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).Control(11)=   "Label3"
      Tab(0).Control(11).Enabled=   0   'False
      Tab(0).Control(12)=   "Label4"
      Tab(0).Control(12).Enabled=   0   'False
      Tab(0).Control(13)=   "Label2"
      Tab(0).Control(13).Enabled=   0   'False
      Tab(0).Control(14)=   "gridcheques"
      Tab(0).Control(14).Enabled=   0   'False
      Tab(0).Control(15)=   "btnbusqaddmedico"
      Tab(0).Control(15).Enabled=   0   'False
      Tab(0).Control(16)=   "btnbusqquitarmedico"
      Tab(0).Control(16).Enabled=   0   'False
      Tab(0).Control(17)=   "cmdsalir"
      Tab(0).Control(17).Enabled=   0   'False
      Tab(0).Control(18)=   "cmdguardar"
      Tab(0).Control(18).Enabled=   0   'False
      Tab(0).Control(19)=   "btnEliminar"
      Tab(0).Control(19).Enabled=   0   'False
      Tab(0).Control(20)=   "bbtnLoadEfectivo"
      Tab(0).Control(20).Enabled=   0   'False
      Tab(0).Control(21)=   "TextNroBoleta"
      Tab(0).Control(21).Enabled=   0   'False
      Tab(0).Control(22)=   "textFecha"
      Tab(0).Control(22).Enabled=   0   'False
      Tab(0).Control(23)=   "Text1"
      Tab(0).Control(23).Enabled=   0   'False
      Tab(0).ControlCount=   24
      TabCaption(1)   =   "Busqueda"
      TabPicture(1)   =   "frmBcoExtracciones.frx":045E
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "grdbusqueda"
      Tab(1).Control(1)=   "Frame1"
      Tab(1).ControlCount=   2
      Begin VB.TextBox Text1 
         Height          =   285
         Left            =   1920
         TabIndex        =   37
         Top             =   2160
         Width           =   9495
      End
      Begin VB.TextBox textFecha 
         Height          =   285
         Left            =   10080
         TabIndex        =   22
         Top             =   720
         Width           =   1335
      End
      Begin VB.TextBox TextNroBoleta 
         Height          =   285
         Left            =   1920
         TabIndex        =   21
         Top             =   1800
         Width           =   4455
      End
      Begin VB.CommandButton bbtnLoadEfectivo 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "Importe de la extraccion"
         Height          =   375
         Left            =   120
         TabIndex        =   20
         Top             =   4200
         Width           =   1935
      End
      Begin VB.CommandButton btnEliminar 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "Eliminar item de la tabla"
         Height          =   375
         Left            =   2040
         TabIndex        =   19
         Top             =   4200
         Width           =   2535
      End
      Begin VB.CommandButton cmdguardar 
         Caption         =   "&Guardar"
         Height          =   375
         Left            =   9240
         TabIndex        =   18
         Top             =   5640
         Width           =   975
      End
      Begin VB.CommandButton cmdsalir 
         Caption         =   "&Salir"
         Height          =   375
         Left            =   10320
         TabIndex        =   17
         Top             =   5640
         Width           =   975
      End
      Begin VB.CommandButton btnbusqquitarmedico 
         Height          =   315
         Left            =   6720
         Picture         =   "frmBcoExtracciones.frx":047A
         Style           =   1  'Graphical
         TabIndex        =   16
         Top             =   1080
         Width           =   375
      End
      Begin VB.CommandButton btnbusqaddmedico 
         Caption         =   "...."
         Height          =   315
         Left            =   6360
         TabIndex        =   15
         Top             =   1080
         Width           =   375
      End
      Begin VB.Frame Frame1 
         Height          =   1455
         Left            =   -74880
         TabIndex        =   1
         Top             =   480
         Width           =   11295
         Begin VB.TextBox TextFechaHasta 
            Height          =   285
            Left            =   1560
            TabIndex        =   8
            Top             =   420
            Width           =   1275
         End
         Begin VB.TextBox TextFechaDesde 
            Height          =   285
            Left            =   120
            TabIndex        =   7
            Top             =   420
            Width           =   1275
         End
         Begin VB.CommandButton btnImprimir 
            Caption         =   "Imprimir"
            Height          =   795
            Left            =   8760
            Picture         =   "frmBcoExtracciones.frx":0A04
            Style           =   1  'Graphical
            TabIndex        =   6
            Top             =   360
            Width           =   1035
         End
         Begin VB.CommandButton btnOk 
            Caption         =   "Buscar"
            Height          =   795
            Left            =   9840
            Picture         =   "frmBcoExtracciones.frx":26FE
            Style           =   1  'Graphical
            TabIndex        =   5
            Top             =   360
            Width           =   1035
         End
         Begin VB.CommandButton Command1 
            Height          =   285
            Left            =   5160
            Picture         =   "frmBcoExtracciones.frx":2CFB
            Style           =   1  'Graphical
            TabIndex        =   4
            Top             =   1080
            Width           =   375
         End
         Begin VB.CommandButton Command2 
            Caption         =   "...."
            Height          =   285
            Left            =   4800
            TabIndex        =   3
            Top             =   1080
            Width           =   375
         End
         Begin VB.CommandButton Btnvercheques 
            Caption         =   "Mostrar cheques"
            Height          =   795
            Left            =   7560
            Picture         =   "frmBcoExtracciones.frx":3285
            TabIndex        =   2
            Top             =   360
            Width           =   1035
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
            TabIndex        =   14
            Top             =   180
            Width           =   1455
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
            TabIndex        =   13
            Top             =   180
            Width           =   1455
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
            TabIndex        =   12
            Top             =   1080
            Width           =   4695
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
            TabIndex        =   11
            Top             =   360
            Visible         =   0   'False
            Width           =   855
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
            TabIndex        =   10
            Top             =   720
            Visible         =   0   'False
            Width           =   855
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
            TabIndex        =   9
            Top             =   840
            Width           =   2175
         End
      End
      Begin MSFlexGridLib.MSFlexGrid gridcheques 
         Height          =   1695
         Left            =   120
         TabIndex        =   23
         Top             =   2520
         Width           =   11295
         _ExtentX        =   19923
         _ExtentY        =   2990
         _Version        =   393216
         BackColorBkg    =   -2147483633
         HighLight       =   2
         SelectionMode   =   1
      End
      Begin MSFlexGridLib.MSFlexGrid grdbusqueda 
         Height          =   4455
         Left            =   -74880
         TabIndex        =   24
         Top             =   2040
         Width           =   11295
         _ExtentX        =   19923
         _ExtentY        =   7858
         _Version        =   393216
         BackColorBkg    =   -2147483633
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Detalle:"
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
         Left            =   50
         TabIndex        =   36
         Top             =   2160
         Width           =   1800
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         Caption         =   "Cuenta:"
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
         Left            =   50
         TabIndex        =   35
         Top             =   1440
         Width           =   1800
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         Caption         =   "Fecha:"
         Height          =   255
         Left            =   9360
         TabIndex        =   34
         Top             =   720
         Width           =   615
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Nro de boleta:"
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
         Left            =   50
         TabIndex        =   33
         Top             =   1800
         Width           =   1800
      End
      Begin VB.Label EtiEfectivo 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0.00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   9360
         TabIndex        =   32
         Top             =   4800
         Width           =   2055
      End
      Begin VB.Line Line2 
         BorderWidth     =   3
         X1              =   120
         X2              =   11400
         Y1              =   5280
         Y2              =   5280
      End
      Begin VB.Label Label11 
         Alignment       =   1  'Right Justify
         Caption         =   "Total:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   7920
         TabIndex        =   31
         Top             =   4800
         Width           =   1335
      End
      Begin VB.Line Line1 
         BorderWidth     =   3
         X1              =   120
         X2              =   11400
         Y1              =   4680
         Y2              =   4680
      End
      Begin VB.Label EtiBancos 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         Caption         =   "Bancos:"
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
         Height          =   195
         Left            =   50
         TabIndex        =   30
         Top             =   1080
         Width           =   1800
      End
      Begin VB.Label lblcodbanco 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   1920
         TabIndex        =   29
         Top             =   1080
         Width           =   495
      End
      Begin VB.Label lblnombrebanco 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   2400
         TabIndex        =   28
         Top             =   1080
         Width           =   3975
      End
      Begin VB.Label lblnombCuentabco 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   1920
         TabIndex        =   27
         Top             =   1440
         Width           =   4455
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
         TabIndex        =   25
         Top             =   1080
         Visible         =   0   'False
         Width           =   855
      End
   End
End
Attribute VB_Name = "frmBcoExtracciones"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim conn As New ADODB.Connection


Private Sub bbtnLoadEfectivo_Click()

    FormIngEfe.lbldestinoop.Caption = "extraccion"
    FormIngEfe.Show vbModal
    
    Call TotalesBanco


End Sub

Private Sub btnbusqaddmedico_Click()

frmBUS_BCOCUENTA.lblDestino.Caption = "Bus_BcoExtracciones"
frmBUS_BCOCUENTA.Show vbModal


End Sub

Private Sub btnEliminar_Click()

Dim strMsgNoSel As String

If GridCheques.Rows > 1 Then
    If MsgBox("¿Desea eliminar el item seleccionado?", vbInformation + vbYesNo, "Aviso") = vbYes Then
        If GridCheques.Rows = 2 Then
            Call ClearGrid(GridCheques)
            GridCheques.Rows = 1
        Else
            GridCheques.RemoveItem (GridCheques.Row)
        End If
        Call TotalesBanco
    End If
End If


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
    strMsg = strMsg & Chr(13) & "* Detalle de OP"
    bolshowMsg = True
End If

If Me.lblcodbanco.Caption = "" Then
    strMsg = strMsg & Chr(13) & "* El banco "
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




Private Sub cmdsalir_Click()
    Unload Me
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


'Call ConfGriBusq

textfecha.Text = Format(Date, "dd/mm/yyyy")


TextFechaDesde.Text = Format(Date - 60, "dd/mm/yyyy")

Me.TextFechaHasta.Text = Format(Date, "dd/mm/yyyy")


Me.SSTab1.Tab = 0

Me.SSTab1.TabVisible(1) = False


    Call PieDeFormulario(Me)
End Sub








Private Sub SetetoGrilla()
'******************
'Ancho de Columnas.
'******************
    GridCheques.Rows = 1
    GridCheques.Cols = 6
    GridCheques.ColWidth(0) = 50
    GridCheques.ColWidth(1) = 0
    GridCheques.ColWidth(2) = 1300
    GridCheques.ColWidth(3) = 0
    GridCheques.ColWidth(4) = 1800
    
    GridCheques.ColWidth(5) = 0
    
'*******************
'Nombre de Columnas.
'*******************

    GridCheques.Row = 0

    GridCheques.Col = 1
    GridCheques.Text = "Cheque Nº"

    GridCheques.Col = 2
    GridCheques.Text = "Fecha"

    GridCheques.Col = 3
    GridCheques.Text = "Banco"

    GridCheques.Col = 4
    GridCheques.Text = "Importe"
    
    GridCheques.Col = 4
    GridCheques.ColAlignment(4) = 7
    
    GridCheques.Col = 5
    GridCheques.Text = ""
    
    
    
    
End Sub





Private Sub Form_Unload(Cancel As Integer)

    On Error Resume Next
    conn.Close
    'Unload FormIngNroCheque


End Sub





Private Sub TotalesBanco()

Dim i As Integer
Dim total, efectivo, cheques As Currency

total = 0
efectivo = 0
cheques = 0

'With gridcheques
'    .AddItem
    

For i = 1 To GridCheques.Rows - 1
    If IsNumeric(GridCheques.TextMatrix(i, 4)) Then
        If GridCheques.TextMatrix(i, 1) = "Efectivo" Then
            efectivo = efectivo + CDbl(GridCheques.TextMatrix(i, 4))
            total = total + CDbl(GridCheques.TextMatrix(i, 4))
        Else
            cheques = cheques + CDbl(GridCheques.TextMatrix(i, 4))
            total = total + CDbl(GridCheques.TextMatrix(i, 4))
        End If
    End If
Next
    
    
'End With
    

EtiEfectivo.Caption = Format(efectivo, fmtIMPORTE2)
'EtiTotCheques.Caption = Format(cheques, fmtIMPORTE2)
'EtiTotDep.Caption = Format(total, fmtIMPORTE2)
'EtiTot.Caption = Format(total, fmtIMPORTE2)



End Sub



Private Sub textFecha_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
    textfecha.Text = Format(Date, "dd/mm/yyyy")
    
Else
    KeyAscii = fmtFecha(textfecha, KeyAscii)
End If

End Sub

Private Sub textFecha_LostFocus()



    Dim a, B, c, d, e, f, Aux1, Aux2 As String

    If Len(textfecha.Text) = 4 Or Len(textfecha.Text) = 5 Then
        Beep
        MsgBox "Debe ingresar la fecha con el formato ddmmaa", 4144, "Error"
        textfecha.SetFocus
        SendKeys "{HOME}" & "+" & "{END}"
    ElseIf Len(textfecha.Text) = 6 Then
        a = Left(textfecha.Text, 2)
        B = Right(Left(textfecha.Text, 4), 2)
        c = Right(textfecha.Text, 2)
        d = Right(a, 1)
        e = Right(B, 1)
        If d = "/" And e = "/" Or d = "-" And e = "-" Then
            textfecha.Text = Format(textfecha.Text, "dd/mm/yy")
        ElseIf d = "/" And e <> "/" Then
            Aux1 = Left(textfecha.Text, 4)
            Aux2 = Right(textfecha.Text, 2)
            textfecha.Text = Format(Aux1 & "/" & Aux2, "dd/mm/yy")
        ElseIf d = "-" And e <> "-" Then
            Aux1 = Left(textfecha.Text, 4)
            Aux2 = Right(textfecha.Text, 2)
            textfecha.Text = Format(Aux1 & "-" & Aux2, "dd/mm/yy")
        ElseIf d <> "/" And e = "/" Or d <> "-" And e = "-" Then
            Beep
            MsgBox "Debe ingresar la fecha correctamente", 4144, "Error"
            textfecha.SetFocus
            SendKeys "{HOME}" & "+" & "{END}"
        Else
            textfecha.Text = a & "/" & B & "/" & c
        End If
    ElseIf Len(textfecha.Text) = 7 Then
        a = Left(textfecha.Text, 2)
        B = Left(textfecha.Text, 3)
        c = Right(textfecha.Text, 3)
        d = Right(a, 1)
        e = Right(B, 1)
        f = Left(c, 1)
        If (d = "/" And f = "/") Or (e = "/" And f = "/") Or (d = "-" And f = "-") Or (e = "-" And f = "-") Then
            textfecha.Text = Format(textfecha.Text, "dd/mm/yy")
        ElseIf (e = "/" And f <> "/") Then
            Aux1 = Left(textfecha.Text, 5)
            Aux2 = Right(textfecha.Text, 2)
            textfecha.Text = Format(Aux1 & "/" & Aux2, "dd/mm/yy")
        ElseIf (e <> "/" And f = "/") Then
            Aux1 = Left(textfecha.Text, 2)
            Aux2 = Right(textfecha.Text, 5)
            textfecha.Text = Format(Aux1 & "/" & Aux2, "dd/mm/yy")
        ElseIf (e = "-" And f <> "-") Then
            Aux1 = Left(textfecha.Text, 5)
            Aux2 = Right(textfecha.Text, 2)
            textfecha.Text = Format(Aux1 & "-" & Aux2, "dd/mm/yy")
        ElseIf (e <> "-" And f = "-") Then
            Aux1 = Left(textfecha.Text, 2)
            Aux2 = Right(textfecha.Text, 5)
            textfecha.Text = Format(Aux1 & "-" & Aux2, "dd/mm/yy")
        End If
    ElseIf Len(textfecha.Text) = 8 Then
        textfecha.Text = Format(textfecha.Text, "dd/mm/yy")
    End If

    If textfecha.Text <> "" And Not IsDate(textfecha.Text) Then
        Beep
        MsgBox "La fecha ingresada es incorrecta", 4144, "Error"
        textfecha.SetFocus
        SendKeys "{HOME}" & "+" & "{END}"
    End If

End Sub










Private Sub OperacionesBancarias_OLDDD()


Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim sql As String
Dim i As Integer

sql = "select * from operacionesbancarias"
rs.Open sql, conn, adOpenDynamic, adLockOptimistic

For i = 1 To GridCheques.Rows - 1
    rs.AddNew
        rs!DepExt = "Ex"
        rs!BancoOperacion = Me.lblnombrebanco.Caption
        rs!cuenta = Me.lblnombCuentabco.Caption
        rs!nroboleta = TextNroBoleta.Text
        rs!FechaOperacion = textfecha.Text
        
        
        rs!IDbco = Me.idbanco.Caption
        
        rs!IDcta = Me.idctabanco.Caption
        
        
        If GridCheques.TextMatrix(i, 1) = "Efectivo" Then
            'Items que faltan para completar en efectivo
            rs!ImpEfectivo = GridCheques.TextMatrix(i, 4)
            rs.Update
        
        End If
        
        'Else
            ' Items que faltan ingresar para
            ' completar el deposito de cheques
            'Rs!NroCheque = gridcheques.TextMatrix(i, 1)
            'Rs!FechaCheque = gridcheques.TextMatrix(i, 2)
            'Rs!BancoCheque = gridcheques.TextMatrix(i, 3)
            'Rs!ImpCheque = gridcheques.TextMatrix(i, 4)
            
            'Rs!NroInterno = gridcheques.TextMatrix(i, 5)
            
            
            
            'Rs.Update
            'Call CompletoCheque(gridcheques.TextMatrix(i, 0))
        'End If
        

Next i


End Sub




Private Sub OperacionesBancarias()

    Dim sql As String
    Dim i As Integer

    For i = 1 To GridCheques.Rows - 1

        If GridCheques.TextMatrix(i, 1) = "Efectivo" Then
        
        

            Dim cmd As ADODB.Command
            Set cmd = New ADODB.Command
            With cmd
                Set .ActiveConnection = conn
                .CommandType = adCmdText
                .CommandText = "INSERT INTO OperacionesBancarias " & _
                    "(DepExt, BancoOperacion, Cuenta, NroBoleta, FechaOperacion, IDbco, IDcta, ImpEfectivo, flato) " & _
                    "VALUES ('Ex', ?, ?, ?, ?, ?, ?, ?, ?)"
                .Parameters.Append .CreateParameter("Banco", adVarWChar, adParamInput, 50, Me.lblnombrebanco.Caption)
                .Parameters.Append .CreateParameter("Cuenta", adVarWChar, adParamInput, 30, Me.lblnombCuentabco.Caption)
                .Parameters.Append .CreateParameter("Boleta", adVarWChar, adParamInput, 50, TextNroBoleta.Text)
                .Parameters.Append .CreateParameter("Fecha", adDate, adParamInput, , CDate(textfecha.Text))
                .Parameters.Append .CreateParameter("IdBanco", adInteger, adParamInput, , CLng(Me.idbanco.Caption))
                .Parameters.Append .CreateParameter("IdCuenta", adInteger, adParamInput, , CLng(Me.idctabanco.Caption))
                .Parameters.Append .CreateParameter("Importe", adCurrency, adParamInput, , CCur(GridCheques.TextMatrix(i, 4)))
                .Parameters.Append .CreateParameter("Flato", adInteger, adParamInput, , Principal.lblflato.BorderStyle)
                .Execute , , adExecuteNoRecords
            End With

        End If

    Next i

End Sub


Private Sub LimpioControles()
 TextNroBoleta.Text = ""
 Me.lblcodbanco.Caption = 0
 Me.lblnombrebanco.Caption = ""
 lblnombCuentabco.Caption = ""
 idbanco.Caption = 0
 idctabanco.Caption = 0
 textfecha.Text = ""
 Call ClearGrid(GridCheques)
 GridCheques.Rows = 1
 
 
 'EtiTot.Caption = Format(0, fmtIMPORTE2)
 EtiEfectivo.Caption = Format(0, fmtIMPORTE2)
 'EtiTotCheques.Caption = Format(0, fmtIMPORTE2)
 'EtiTotDep.Caption = Format(0, fmtIMPORTE2)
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
    rs!Fecha = textfecha.Text
    rs!TotEfec = EtiEfectivo.Caption
    rs!TotCheques = 0 'EtiTotCheques.Caption
    
    rs!total = rs!TotEfec   'EtiTotDep.Caption
rs.Update

rs.Close

End Sub







