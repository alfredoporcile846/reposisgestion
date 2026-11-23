VERSION 5.00
Begin VB.Form frmLogOn_Inicial 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Registro"
   ClientHeight    =   3450
   ClientLeft      =   5865
   ClientTop       =   4875
   ClientWidth     =   4950
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Picture         =   "LonOn_Inicial.frx":0000
   ScaleHeight     =   3450
   ScaleWidth      =   4950
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton btnCancel 
      Cancel          =   -1  'True
      Caption         =   "Cancelar"
      Height          =   495
      Left            =   3720
      TabIndex        =   5
      Top             =   2760
      Width           =   1095
   End
   Begin VB.CommandButton btnOk 
      Caption         =   "Continuar"
      Default         =   -1  'True
      Height          =   495
      Left            =   2640
      TabIndex        =   4
      Top             =   2760
      Width           =   1095
   End
   Begin VB.TextBox txtClave 
      BackColor       =   &H00E0E0E0&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      IMEMode         =   3  'DISABLE
      Left            =   2040
      PasswordChar    =   "#"
      TabIndex        =   3
      Top             =   2280
      Width           =   2775
   End
   Begin VB.ComboBox cmbUsuarios 
      BackColor       =   &H00E0E0E0&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   6480
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   1080
      Width           =   2775
   End
   Begin VB.Label lbldestino 
      BorderStyle     =   1  'Fixed Single
      Height          =   255
      Left            =   6960
      TabIndex        =   10
      Top             =   1920
      Width           =   1335
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "La longitud maxima es de 50 caracteres"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   255
      Left            =   480
      TabIndex        =   9
      Top             =   960
      Width           =   4095
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Puede contener espacios y simbolos especiales"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   255
      Left            =   480
      TabIndex        =   8
      Top             =   720
      Width           =   4095
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Distingue entre mayusculas y minusculas"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   255
      Left            =   480
      TabIndex        =   7
      Top             =   480
      Width           =   4095
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Notas sobre la clave de usuario"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   1215
      Left            =   120
      TabIndex        =   6
      Top             =   120
      Width           =   4575
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Clave de acceso"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   255
      Left            =   240
      TabIndex        =   2
      Top             =   2280
      Width           =   1575
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Usuario"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   255
      Left            =   6480
      TabIndex        =   1
      Top             =   240
      Width           =   1215
   End
End
Attribute VB_Name = "frmLogOn_Inicial"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim lFirstActivate As Boolean

Dim sAppName As String
Dim sSeccion As String
Dim sKey As String
Dim sRet As String

Const KFileUser = ""   ' "c:\Default.Usr"

Dim conn As New ADODB.Connection

Dim sql As String
Dim rs As New ADODB.Recordset



Private Sub btnCancel_Click()
    'IncorporarUsuarioEnCurso False, strGLOBAL_ActualUser
    'End

    
    Unload Me
    

End Sub


Private Sub btnOk_Click()
Dim sClave As String

If Me.txtClave.Text = "4007" Then
    
    
    If Me.lbldestino.Caption = "ABMClienteDEL" Then
        With frmABMCLIENTES
            .lblcodigoautorizacion.Caption = "4007"
        End With
    End If
    
    
    If Me.lbldestino.Caption = "ABMPROVDel" Then
        With frmProveedores
            .lblcodigoautorizacion.Caption = "4007"
        End With
    End If
    
    
    If Me.lbldestino.Caption = "ABMPRODTOSDEL" Then
        With frmABMFICHADEPRODUCTOS
            .lblcodigoautorizacion.Caption = "4007"
        End With
    End If
    
    
    If Me.lbldestino.Caption = "TotalesFCs" Then
        With Principal
            .lblcodigoautorizacion.Caption = "4007"
        End With
    End If
    
    
    
    If Me.lbldestino.Caption = "FC" Then
        With FormFac
            .lblcodigoautorizacion.Caption = "4007"
        End With
    End If
    
    
    
    
    
    
    Unload Me
    
Else
    MsgBox "Clave incorrecta...", vbOKOnly + vbExclamation, "ATENCION"
    txtClave.Text = ""
    txtClave.SetFocus
    
    

End If



End Sub


Private Sub cmbUsuarios_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtClave.SetFocus
End Sub

Private Sub Form_Activate()
    
    If lFirstActivate Then
        lFirstActivate = False
        
        'Set rs = New ADODB.Recordset
        'sql = "SELECT * FROM Pass ORDER BY UCASE(USUARIO) "
        'rs.Open sql, conn, adLockOptimistic
        'If (rs.BOF And rs.EOF) = False Then
        '    rs.MoveFirst
        '    cmbUsuarios.Clear
        '    While Not rs.EOF
        '        cmbUsuarios.AddItem rs!Usuario
        '        rs.MoveNext
        '    Wend
        '    cmbUsuarios.ListIndex = 0
            
            txtClave.SetFocus
        
        'End If
        'rs.Close
        
        'Carga de Usario por defecto
        'DefaultUserLoad
    End If
End Sub

Private Sub Form_Load()

Dim strDb As String

Call CenterWin(Me)
         
lFirstActivate = True


End Sub

Private Sub Form_Unload(Cancel As Integer)
    

    
    On Error Resume Next
    conn.Close

    

End Sub


Private Sub DefaultUserLoad()
Dim nDesp As Long

    sRet = GetSetting(sAppName, sSeccion, sKey, "")
    If sRet = "" Then
        sRet = cmbUsuarios.Text
        SaveSetting sAppName, sSeccion, sKey, sRet
    End If
    
    For nDesp = 0 To cmbUsuarios.ListCount - 1
        If cmbUsuarios.List(nDesp) = sRet Then
            cmbUsuarios.ListIndex = nDesp
            Exit Sub
        End If
    Next
    
End Sub

Private Sub DefaultUsersave()
    sRet = cmbUsuarios.Text
    SaveSetting sAppName, sSeccion, sKey, sRet
End Sub



Function CodificarClave(txtClave As String) As String
Dim Desp, nMax As Long
Dim txtOut As String
Dim strTemp As String
Dim Ascii As Long
Dim AsciiLo, AsciiHi As Long
   
    txtClave = RTrim(txtClave)
    nMax = Len(txtClave)
    txtOut = ""
    For Desp = 1 To nMax
        Ascii = Asc(Mid(txtClave, Desp, 1))
        Ascii = Ascii * Ascii
        AsciiLo = Ascii And &HFF
        AsciiHi = (Ascii And &HFF00) / &HFF
        txtOut = txtOut & Chr(AsciiLo) & Chr(AsciiHi)
    Next
    CodificarClave = txtOut
End Function

