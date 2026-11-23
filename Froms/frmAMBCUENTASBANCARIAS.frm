VERSION 5.00
Begin VB.Form frmAMBCUENTASDEBANCO 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Actualización de Cuentas"
   ClientHeight    =   3825
   ClientLeft      =   1155
   ClientTop       =   3255
   ClientWidth     =   7830
   Icon            =   "frmAMBCUENTASBANCARIAS.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3825
   ScaleWidth      =   7830
   Begin VB.Frame Frame2 
      Height          =   3135
      Left            =   0
      TabIndex        =   12
      Top             =   480
      Width           =   6615
      Begin VB.CommandButton btnaddbancos 
         Caption         =   "..."
         Height          =   315
         Left            =   5040
         TabIndex        =   21
         Top             =   1440
         Width           =   375
      End
      Begin VB.ComboBox cmbtipodecuenta 
         Height          =   315
         Left            =   2280
         Style           =   2  'Dropdown List
         TabIndex        =   18
         Top             =   960
         Width           =   2775
      End
      Begin VB.TextBox txtmrodecuenta 
         Height          =   315
         Left            =   2280
         TabIndex        =   16
         Text            =   "Text1"
         Top             =   480
         Width           =   2775
      End
      Begin VB.Label lblcodigodecuenta 
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0"
         Height          =   255
         Left            =   2400
         TabIndex        =   20
         Top             =   2280
         Width           =   1335
      End
      Begin VB.Label lblnombrebanco 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   2280
         TabIndex        =   19
         Top             =   1440
         Width           =   2775
      End
      Begin VB.Label lblcodigobanco 
         BorderStyle     =   1  'Fixed Single
         Caption         =   "0"
         Height          =   255
         Left            =   720
         TabIndex        =   17
         Top             =   2280
         Width           =   1335
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Nro de cuentas"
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
         Left            =   -120
         TabIndex        =   15
         Top             =   480
         Width           =   1995
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo de cuenta"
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
         Left            =   -120
         TabIndex        =   14
         Top             =   960
         Width           =   1995
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Banco"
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
         Left            =   -120
         TabIndex        =   13
         Top             =   1440
         Width           =   1995
      End
   End
   Begin VB.Frame Framecomandos 
      Height          =   495
      Left            =   0
      TabIndex        =   7
      Top             =   0
      Width           =   1935
      Begin VB.CommandButton MOVERS 
         Height          =   315
         Index           =   1
         Left            =   480
         Picture         =   "frmAMBCUENTASBANCARIAS.frx":0442
         Style           =   1  'Graphical
         TabIndex        =   11
         ToolTipText     =   "Anterior registro"
         Top             =   130
         Width           =   435
      End
      Begin VB.CommandButton MOVERS 
         Height          =   315
         Index           =   3
         Left            =   1440
         Picture         =   "frmAMBCUENTASBANCARIAS.frx":058C
         Style           =   1  'Graphical
         TabIndex        =   10
         ToolTipText     =   "Ultimo registro"
         Top             =   130
         Width           =   435
      End
      Begin VB.CommandButton MOVERS 
         Height          =   315
         Index           =   0
         Left            =   60
         Picture         =   "frmAMBCUENTASBANCARIAS.frx":06D6
         Style           =   1  'Graphical
         TabIndex        =   9
         ToolTipText     =   "Primer registro"
         Top             =   130
         Width           =   435
      End
      Begin VB.CommandButton MOVERS 
         Height          =   315
         Index           =   2
         Left            =   1020
         Picture         =   "frmAMBCUENTASBANCARIAS.frx":0820
         Style           =   1  'Graphical
         TabIndex        =   8
         ToolTipText     =   "Proximo registro"
         Top             =   130
         Width           =   435
      End
   End
   Begin VB.Frame Frame1 
      Height          =   3165
      Left            =   6720
      TabIndex        =   0
      Top             =   480
      Width           =   975
      Begin VB.CommandButton btnCancelar 
         Cancel          =   -1  'True
         Caption         =   "Cerrar"
         Height          =   600
         Left            =   60
         Picture         =   "frmAMBCUENTASBANCARIAS.frx":096A
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   2520
         Width           =   870
      End
      Begin VB.CommandButton btnGuardar 
         Caption         =   "Guardar"
         Height          =   600
         Left            =   60
         Picture         =   "frmAMBCUENTASBANCARIAS.frx":0AB4
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   1920
         Width           =   870
      End
      Begin VB.CommandButton btnModificacion 
         Caption         =   "Modificar"
         Height          =   600
         Left            =   60
         Picture         =   "frmAMBCUENTASBANCARIAS.frx":0BFE
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   720
         Width           =   870
      End
      Begin VB.CommandButton btnBaja 
         Caption         =   "Eliminar"
         Height          =   600
         Left            =   60
         Picture         =   "frmAMBCUENTASBANCARIAS.frx":0D48
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   1320
         Width           =   870
      End
      Begin VB.CommandButton btnAlta 
         Caption         =   "Alta"
         Height          =   600
         Left            =   60
         Picture         =   "frmAMBCUENTASBANCARIAS.frx":0E92
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   120
         Width           =   870
      End
      Begin VB.Label lblFlato 
         BackStyle       =   0  'Transparent
         Height          =   255
         Left            =   7200
         TabIndex        =   6
         Top             =   480
         Width           =   975
      End
   End
End
Attribute VB_Name = "frmAMBCUENTASDEBANCO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False



Option Explicit

Dim lFirstActivate As Boolean
Dim lInEdit As Boolean


Dim sRs As New ADODB.Recordset
Dim sConn As New ADODB.Connection



Private Sub btnaddbancos_Click()
    frmAMBBancos.Show vbModal
End Sub

Private Sub btnAlta_Click()

If ADONew(sRs) Then
    ResetData
    EnableEdit True
End If


End Sub

Private Sub btnBaja_Click()

If ADODel(sRs) Then
    DeleteData
End If


End Sub

Private Sub btnCancelar_Click()

            If lInEdit Then
                ADOCancel sRs
                EnableEdit False
            Else
                Unload Me
            End If


End Sub

Private Sub btnGuardar_Click()

            GuardarRegistro
            If ADOSave(sRs) Then
                EnableEdit False
            End If



End Sub

Private Sub btnModificacion_Click()

If ADOEdit(sRs) Then
    EnableEdit True
End If


End Sub

Private Sub Form_Activate()
    If lFirstActivate Then
        lFirstActivate = False
    End If
End Sub

Private Sub Form_Load()
    CenterWin Me
    lFirstActivate = True
    
    Set sConn = New ADODB.Connection
    sConn.ConnectionString = Connect
    sConn.Open
    
    Set sRs = New ADODB.Recordset
    
    Dim allsql As String
    
    
    
    allsql = " SELECT CuentasBancarias.Codigo, CuentasBancarias.NumeroDeCuenta, CuentasBancarias.TipoCuenta, CuentasBancarias.CodigoBanco " & _
             " From CuentasBancarias ORDER BY CuentasBancarias.NumeroDeCuenta "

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
    
    
    
    
    Frame2.Enabled = lEdit
    
    
    
    Framecomandos.Enabled = Not lEdit
    
    
    
    
    
    btnAlta.Enabled = Not lEdit
    btnBaja.Enabled = Not lEdit
    btnModificacion.Enabled = Not lEdit
    btnGuardar.Enabled = lEdit
    btnCancelar.Caption = IIf(lEdit, "Cancelar", "Cerrar")




End Function

Private Sub Form_Unload(Cancel As Integer)

    On Error Resume Next
    
    sRs.Close
    sConn.Close
    Set sConn = Nothing
    Set sRs = Nothing
End Sub

Private Sub ResetData()
    Call tipodemoneda
    txtmrodecuenta.Text = ""
    Me.lblnombrebanco.Caption = ""
    lblcodigobanco.Caption = 0
    
    'Tesetear los valores para un registro nuevo



End Sub

Private Sub DeleteData()
    'Borra el registro
End Sub

Private Sub MostrarRegistro()
    
    'Actualiza los controles de muestra de registyro
    If (sRs.BOF And sRs.EOF) = False Then
        Me.lblcodigodecuenta.Caption = sRs.Fields("Codigo").Value
        
        If IsNull(sRs.Fields("NumeroDeCuenta").Value) = False Then
            Me.txtmrodecuenta.Text = sRs.Fields("NumeroDeCuenta").Value
        End If
    
        If IsNull(sRs.Fields("TipoCuenta").Value) = False Then
            Me.cmbtipodecuenta.Text = sRs.Fields("TipoCuenta").Value
        End If
    
        If IsNull(sRs.Fields("CodigoBanco").Value) = False Then
            Me.lblcodigobanco.Caption = sRs.Fields("CodigoBanco").Value
        End If
        
        Dim rs As New ADODB.Recordset
        rs.Open " SELECT Codigo, Descripcion, CodCta, Cuenta " & _
                " From Bancos WHERE  Bancos.Codigo = " & Me.lblcodigobanco.Caption, sConn, adLockOptimistic
        rs.Requery
        If (rs.BOF And rs.EOF) = False Then
            Me.lblnombrebanco.Caption = rs.Fields("Descripcion").Value
        End If
        rs.Close
    End If

End Sub


Private Sub GuardarRegistro()
    'Actuliza la base con los controles
    On Error GoTo UnError
    
    With sRs
        
        If Not Len(Trim$(Me.txtmrodecuenta.Text)) = 0 Then
          .Fields("NumeroDeCuenta").Value = txtmrodecuenta.Text
        End If
        
        If Not Len(Trim$(Me.cmbtipodecuenta.Text)) = 0 Then
          .Fields("TipoCuenta").Value = Me.cmbtipodecuenta.Text
        End If
        
        If Not Len(Trim$(Me.lblcodigobanco.Caption)) = 0 Then
          .Fields("CodigoBanco").Value = Me.lblcodigobanco.Caption
        End If
    
    End With
    Exit Sub
    
UnError:
    MsgBox Err.Description, vbOKOnly + vbExclamation, "Error"
    Rem ADOCancel rsEquipos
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






Private Sub tipodemoneda()
    Me.cmbtipodecuenta.Clear
    Me.cmbtipodecuenta.AddItem "Pesos   $   "
    Me.cmbtipodecuenta.AddItem "Dolares US$ "
    Me.cmbtipodecuenta.AddItem "Patacones"
    Me.cmbtipodecuenta.AddItem "Lecop"
End Sub



Private Sub txtmrodecuenta_KeyPress(KeyAscii As Integer)
Dim f As String
f = UCase(Chr(KeyAscii))
KeyAscii = Asc(f)


End Sub
