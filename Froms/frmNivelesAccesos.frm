VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmNivelesAccesos 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Niveles de Acceso"
   ClientHeight    =   6615
   ClientLeft      =   3720
   ClientTop       =   2415
   ClientWidth     =   9300
   Icon            =   "frmNivelesAccesos.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6615
   ScaleWidth      =   9300
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton btnClave 
      Caption         =   "Cambiar Clave"
      Height          =   615
      Left            =   8160
      TabIndex        =   5
      Top             =   2040
      Width           =   1095
   End
   Begin VB.CommandButton btnCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   8160
      TabIndex        =   0
      Top             =   1680
      Width           =   1095
   End
   Begin VB.TextBox txtNuevoUsuario 
      Height          =   315
      Left            =   240
      TabIndex        =   16
      Top             =   1080
      Visible         =   0   'False
      Width           =   3615
   End
   Begin MSComctlLib.TreeView tvAreas 
      Height          =   4095
      Left            =   3960
      TabIndex        =   14
      Top             =   1080
      Width           =   3975
      _ExtentX        =   7011
      _ExtentY        =   7223
      _Version        =   393217
      Style           =   7
      Checkboxes      =   -1  'True
      HotTracking     =   -1  'True
      Appearance      =   1
   End
   Begin VB.CommandButton btnGuardar 
      Caption         =   "&Guardar"
      Height          =   375
      Left            =   8160
      TabIndex        =   13
      Top             =   1320
      Width           =   1095
   End
   Begin VB.CommandButton btnEditar 
      Caption         =   "Editar"
      Height          =   375
      Left            =   8160
      TabIndex        =   1
      Top             =   840
      Width           =   1095
   End
   Begin VB.CommandButton btnNew 
      Caption         =   "Nuevo"
      Height          =   375
      Left            =   8160
      TabIndex        =   12
      Top             =   480
      Width           =   1095
   End
   Begin VB.TextBox txtPass2 
      Height          =   315
      IMEMode         =   3  'DISABLE
      Left            =   240
      PasswordChar    =   "#"
      TabIndex        =   7
      Top             =   2400
      Visible         =   0   'False
      Width           =   3615
   End
   Begin VB.TextBox txtPass1 
      Height          =   315
      IMEMode         =   3  'DISABLE
      Left            =   240
      PasswordChar    =   "#"
      TabIndex        =   6
      Top             =   1800
      Visible         =   0   'False
      Width           =   3615
   End
   Begin VB.ComboBox cmbUsers 
      Height          =   315
      Left            =   240
      TabIndex        =   4
      Top             =   1080
      Width           =   3615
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
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   480
      TabIndex        =   20
      Top             =   6120
      Width           =   4095
   End
   Begin VB.Label Label2 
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
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   480
      TabIndex        =   19
      Top             =   5640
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
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   480
      TabIndex        =   18
      Top             =   5880
      Width           =   4095
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Sectores a los que tiene Acceso"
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
      Left            =   3960
      TabIndex        =   17
      Top             =   840
      Width           =   3975
   End
   Begin VB.Label lblUsuarioActual 
      BackStyle       =   0  'Transparent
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
      Left            =   1320
      TabIndex        =   11
      Top             =   240
      Width           =   3735
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "Usuario Actual :"
      Height          =   255
      Left            =   120
      TabIndex        =   10
      Top             =   240
      Width           =   1455
   End
   Begin VB.Label lblPass2 
      BackStyle       =   0  'Transparent
      Caption         =   "Reingrese la clave"
      Height          =   255
      Left            =   240
      TabIndex        =   9
      Top             =   2160
      Visible         =   0   'False
      Width           =   3495
   End
   Begin VB.Label lblPass1 
      BackStyle       =   0  'Transparent
      Caption         =   "Ingrese la clave"
      Height          =   255
      Left            =   240
      TabIndex        =   8
      Top             =   1560
      Visible         =   0   'False
      Width           =   3495
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Laboratorios Habilitados a Gestionar"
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
      Left            =   4560
      TabIndex        =   2
      Top             =   3840
      Width           =   3495
   End
   Begin VB.Label lblcmbUsers 
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Usuario"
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
      Left            =   240
      TabIndex        =   3
      Top             =   840
      Width           =   3615
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   " Notas sobre la clave de usuario"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   1095
      Left            =   240
      TabIndex        =   21
      Top             =   5280
      Width           =   7695
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6015
      Left            =   120
      TabIndex        =   15
      Top             =   480
      Width           =   7935
   End
End
Attribute VB_Name = "frmNivelesAccesos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Const MSG_CAMBIAR = "Cambiar Clave"
Const MSG_GUARDAR = "Guardar Clave"

Const K_RAMA = "ULTIMARAMA"
Const K_ROOT = "ROOT"
Const K_NODO = "NODO"
Const FULL_ACCESS = "111111111111111"
Const NO_ACCESS = "000000000000000"
Const K_NEWUSER = "Nuevo usuario"

Dim lClaveInEdit As Boolean
Dim nCURRENTUSER As Long
Dim lFirstActivate As Boolean
Dim sAccesos(1 To 11)
Dim sAreasAutorizaciones(1 To 20)
Dim lInEdit As Boolean
Dim nIdUsuarioActual As Long
Dim sCurrentUser As String
Dim lAdmin As Boolean
Dim lNew As Boolean
Dim sOldUser  As String
Dim Nodo1 As MSComctlLib.Node
Dim Nodo2 As MSComctlLib.Node
Dim Nodo3 As MSComctlLib.Node
Dim lChecked As Boolean
Dim sNiveles As String

'Dim rsUsers As Recordset
'Dim rsLabs As Recordset
'Dim rsAccesosAreas As Recordset
'Dim Db As Database


Dim conn As New ADODB.Connection







Public Sub PreCargarUsuario(sUsuario As String)
    sCurrentUser = sUsuario
End Sub

Private Sub btnCancelar_Click()
        
Dim sql As String
        
    If lClaveInEdit Then
        lClaveInEdit = False
        lblPass1.Visible = lClaveInEdit
        lblPass2.Visible = lClaveInEdit
        txtPass1.Visible = lClaveInEdit
        txtPass2.Visible = lClaveInEdit
        btnClave.Caption = MSG_CAMBIAR
        EnableEditNiveles False
        Exit Sub
    End If
        
    
    If lInEdit Then
        'Si Era un usuario Nuevo Borra el usuario Nuevo Ingresado
        If lNew Then
            
            'rsUsers.FindFirst " IdUSER  = " & nCURRENTUSER
            
            sql = " Delete * From Pass  WHERE  Pass.IdUser = " & nCURRENTUSER
            conn.Execute sql
            
            
            
            
            
            
            
            'If Not rsUsers.NoMatch Then
            '    rsUsers.Delete
            'End If
        
        End If
        txtNuevoUsuario.Visible = False
    
        EnableEditNiveles False
        cmbUsers.Text = sOldUser
    Else
        Unload Me
        
    End If
End Sub

Private Sub btnEditar_Click()
    sOldUser = cmbUsers.Text
    nCURRENTUSER = GetRightNumber(cmbUsers.Text)
    
    txtNuevoUsuario.Text = Trim(Left(cmbUsers.Text, InStr(cmbUsers.Text, " - ")))
    txtNuevoUsuario.Visible = True
    EnableEditNiveles True
End Sub

Private Sub btnGuardar_Click()
'Dim lNewLocal As Boolean
'Dim nDesp As Long


 '   lNewLocal = lNew
    
 '   GuardarLaboratorios
 '   GuardarAreasyAccesos
    'Cambio El nombre de Usuario del Nombre Por DEFAULT al nombre asignado
 '   rsUsers.FindFirst " IdUSER = " & nCURRENTUSER
 '   If Not rsUsers.NoMatch Then
 '       rsUsers.Edit
 '       rsUsers!Usuario = txtNuevoUsuario
 '       rsUsers.Update
 '   End If
    
 '   If lNew Then
 '       'Cambio el nombre de usuario del combo al Nombre Asignado
 '       For nDesp = 0 To cmbUsers.ListCount - 1
 '           If GetRightNumber(cmbUsers.List(nDesp)) = nCURRENTUSER Then
 '               cmbUsers.List(nDesp) = txtNuevoUsuario & " - " & nCURRENTUSER
 '               Exit For
 '           End If
 '       Next
 '   End If
 '
 '   EnableEditNiveles False
 '   txtNuevoUsuario.Visible = False
 '   cmbUsers.Text = txtNuevoUsuario & " - " & nCURRENTUSER
End Sub

Private Sub btnNew_Click()



'    lNew = True
'    sOldUser = cmbUsers.Text
'
'    'Creo Un nuevo Usuario Temporal Llamado "Nuevo Usuario"
'    rsUsers.AddNew
'    nCURRENTUSER = rsUsers!IdUser
'    rsUsers!Usuario = K_NEWUSER
'    rsUsers.Update
    
'    'Lo Agrego al
'    cmbUsers.AddItem K_NEWUSER & " - " & nCURRENTUSER
'    txtNuevoUsuario.Visible = True
'    txtNuevoUsuario.Text = K_NEWUSER
    
    
'    cmbUsers.Text = K_NEWUSER & " - " & nCURRENTUSER
    
'    EnableEditNiveles True
    
    
End Sub

Private Sub cmbUsers_Click()
    LoadTreeAreas
    'LoadLaboratorios
End Sub

Private Sub Form_Activate()
    If lFirstActivate Then
        lFirstActivate = False
        txtNuevoUsuario.Visible = False
        lClaveInEdit = False
    
        sAccesos(1) = "Sin Acceso"
        sAccesos(2) = "Lectura"
        sAccesos(3) = "Modificion"
        sAccesos(4) = "Eliminacion"
        sAccesos(5) = "Cambio de Estados"
        sAccesos(6) = "Administracion de Claves"
        sAccesos(7) = "Generacion de Presupuesto "
        sAccesos(8) = "Generacion de Protocolos"
        sAccesos(9) = "Administracion General"
        sAccesos(10) = "Acceder a Importes"
        sAccesos(11) = "Imprimir Importes"
        
        LoadUsuarios
        lFirstActivate = False
        EnableEditNiveles False
        
        
        sNiveles = UsuarioAccesos("AdminClaves")
        '=============================================
        'Habilita los botones para habilitar Claves
        'segun el nivel de acceso del usuario en curso
        'Por defecto si no tiene prioridades solo
        'puede cambiar su propia contraseña
        '=============================================
        btnNew.Visible = CAN_ADMINKEYS(sNiveles)
        btnEditar.Visible = CAN_ADMINKEYS(sNiveles)
        btnGuardar.Visible = CAN_ADMINKEYS(sNiveles)
        '=============================================
        
        lAdmin = CAN_ADMINKEYS(sNiveles)
        
        'Habilito los el combo y la seleccion de Usuarios
        'Solo si es Un Usuario con Posibilidad de
        'Administrar cuentas
        cmbUsers.Enabled = lAdmin
        lblcmbUsers.Enabled = lAdmin
    End If
End Sub

Private Sub Form_Load()
    
    
    Set conn = New ADODB.Connection
    
    If Principal.lblflato.BorderStyle = 0 Then
        Me.BackColor = &H8000000F
        conn.ConnectionString = Connect
    Else
        Me.BackColor = &H80&
        conn.ConnectionString = ConnectPRUEBA
    End If
    conn.Open

    lFirstActivate = True
    nIdUsuarioActual = -1
    
    CenterWin Me

    
    'Set Db = OpenDatabase(GertPathCroma(), False, 0, sPass)
    'Set rsAccesosAreas = Db.OpenRecordset("SELECT * FROM AccesosAreas ORDER BY UCASE(Nombre) " , dbOpenDynaset)
    'Set rsLabs = Db.OpenRecordset("SELECT * FROM Laboratorios ORDER BY UCASE(NombreDeLaboratorio) ", dbOpenDynaset)
    'Set rsUsers = Db.OpenRecordset("SELECT * FROM Pass ORDER BY Ucase(usuario)", dbOpenDynaset)
    
    

    Call PieDeFormulario(Me)
End Sub

Private Sub LoadTreeAreas()

Dim NodX As MSComctlLib.Node
Dim sNodo As String
Dim sUltimaRama As String
Dim nDesp As Long
Dim ssql As String


Dim rsTemp As ADODB.Recordset
Set rsTemp = New ADODB.Recordset

Dim rsAccesosAreas As ADODB.Recordset
Set rsAccesosAreas = New ADODB.Recordset


Dim rs As ADODB.Recordset
Set rs = New ADODB.Recordset


MousePointer = vbHourglass

    ssql = " SELECT * FROM AccesosAreas ORDER BY Nombre "
    rsAccesosAreas.Open ssql, conn, adOpenDynamic, adLockOptimistic
    
    'Tree View
    tvAreas.Nodes.Clear
    
    Set Nodo1 = tvAreas.Nodes.Add(, , K_ROOT, "Acceso Total")
    
    Nodo1.Expanded = True
    
    rsAccesosAreas.MoveFirst
    Do While Not rsAccesosAreas.EOF
        
        'SUB NODO 2
        sNodo = K_NODO & rsAccesosAreas!Id
        Set Nodo2 = tvAreas.Nodes.Add(K_ROOT, tvwChild, sNodo, rsAccesosAreas!Nombre)
            
            Nodo2.Tag = rsAccesosAreas!Id
        
            'SUB NODO 3
            'rsAccesosAreas.FindFirst " Id = " & rsAccesosAreas.Fields!id
            
            
            ssql = " SELECT AccesosAreas.Id, AccesosAreas.Nombre, AccesosAreas.Botones " & _
                   " From AccesosAreas WHERE  AccesosAreas.Id = " & rsAccesosAreas.Fields!Id
            
            rs.Open ssql, conn, adOpenDynamic, adLockOptimistic
            
            
            'If Not rsAccesosAreas.NoMatch Then
            
            If (rs.BOF And rs.EOF) = False Then
                
                'Pongo los Nodos que corresponden
                For nDesp = 2 To Len(rs!Botones)
                    If Mid(rs!Botones, nDesp, 1) = "1" Then
                    
                    
                        sUltimaRama = sNodo & K_RAMA & nDesp
                        Set Nodo3 = tvAreas.Nodes.Add(sNodo, tvwChild, sUltimaRama, sAccesos(nDesp))
                            Nodo3.Tag = nDesp
                        
                        'Busco si en los accesos de este usuario esta
                        'creados y activado lo marco con una tilde
                        'sSql = "SELECT * FROM UsuariosNiveles WHERE IdUser = " & GetRightNumber(cmbUsers.Text)
                        
                        
                        ssql = " SELECT UsuariosNiveles.Id, UsuariosNiveles.IdUser, UsuariosNiveles.IdAccesosAreas, UsuariosNiveles.Niveles " & _
                               " From UsuariosNiveles " & _
                               " WHERE (((UsuariosNiveles.IdUser)=  " & GetRightNumber(cmbUsers.Text) & " ) AND ((UsuariosNiveles.IdAccesosAreas)= " & rsAccesosAreas.Fields!Id & "))"
                        
                        
                        
                        rsTemp.Open ssql, conn, adOpenDynamic, adLockOptimistic
                        
                        'rsTemp.FindFirst " idAccesosAreas = " & rsAccesosAreas!id
                        'If Not rsTemp.NoMatch Then
                        '    Nodo2.Checked = (rsTemp!Niveles = FULL_ACCESS)
                        'End If
                        
                        If (rsTemp.BOF And rsTemp.EOF) = False Then
                            Nodo2.Checked = (rsTemp!Niveles = FULL_ACCESS)
                        End If
                        rsTemp.Close
                        
                        
                        ssql = "SELECT * FROM UsuariosNiveles WHERE IdUser = " & GetRightNumber(cmbUsers.Text)
                        rsTemp.Open ssql, conn, adOpenDynamic, adLockOptimistic
                        If (rsTemp.BOF And rsTemp.EOF) = False Then
                            If Mid(rsTemp!Niveles, nDesp, 1) = "1" Then
                                Nodo3.Checked = True
                                Nodo3.EnsureVisible
                            End If
                        End If
                        rsTemp.Close
                        
                    End If
                Next nDesp
            End If
            rs.Close
        rsAccesosAreas.MoveNext
    Loop
    
    rsAccesosAreas.Close
    'rsTemp.Close
    
    
    
    'Verifico si todos los Nodos del Nivel 2 tiene Checked=True
    'Pongo la Rama 1 Como Checked
    Set Nodo2 = Nodo1.Child
    lChecked = True
    While True
        lChecked = lChecked And Nodo2.Checked
        Set Nodo2 = Nodo2.Next
        If Nodo2 = Nodo2.LastSibling Then GoTo Fin
    Wend
Fin:
    Nodo1.Checked = lChecked
    
    MousePointer = vbNormal
    
End Sub

Private Sub Form_Unload(Cancel As Integer)
    On Error Resume Next
    
    conn.Close
    Set conn = Nothing

    
    
End Sub





Private Sub EnableEditNiveles(lEdit As Boolean)
    lInEdit = lEdit
        
        
    cmbUsers.Enabled = (Not lInEdit Or lNew) And lAdmin
    
    tvAreas.Enabled = lInEdit
    
    btnNew.Enabled = Not lInEdit
    btnEditar.Enabled = Not lInEdit
    btnGuardar.Enabled = lInEdit
    btnCancelar.Caption = IIf(lInEdit, "&Cancelar", "&Cerrar")
    
    If lInEdit Then
    Else
        lNew = False
    End If
End Sub

Private Sub LoadUsuarios()


Dim sql As String

Dim rsUsers As ADODB.Recordset
Set rsUsers = New ADODB.Recordset

Dim nDesp As Long
Dim sUser As String
    

    sql = " SELECT Pass.IdUser, Pass.Usuario, Pass.Password, Pass.PuedeAdministrar, Pass.PuedeCambiarEstado, Pass.PuedeInhabilitar, Pass.PuedePasarAYaFacturados " & _
          " FROM Pass "
    rsUsers.Open sql, conn, adOpenStatic, adLockOptimistic
    
    
    If (rsUsers.BOF And rsUsers.EOF) = False Then
        cmbUsers.Clear
        While Not rsUsers.EOF
            cmbUsers.AddItem rsUsers!Usuario & " - " & rsUsers!IdUser
            rsUsers.MoveNext
        Wend
        cmbUsers.ListIndex = 0
    End If
    
    'Pongo el usuario por defecto en el sistema como el usuario en curso
    For nDesp = 0 To cmbUsers.ListCount - 1
        If GetRightNumber(cmbUsers.List(nDesp)) = nIdGLOBAL_ActualUser Then
            sUser = cmbUsers.List(nDesp)
            cmbUsers.ListIndex = nDesp
            lblUsuarioActual.Caption = Left(sUser, InStr(sUser, " - "))
        End If
    Next
    
    
    rsUsers.Close
    


End Sub

Private Sub GuardarLaboratorios()

'Dim sSql As String
'Dim nDesp As Long
'Dim rsTemp As Recordset

'    'Primero Borro todas los laboratorios asginados anteriormente
'    sSql = "DELETE  * FROM UsuariosLabs WHERE IdUser = " & GetRightNumber(cmbUsers.Text)
'    Db.Execute sSql
    
    
    
'    'Agrego todos los laboratorios asignados a este Usuario
'    Set rsTemp = Db.OpenRecordset("UsuariosLabs", dbOpenDynaset)
'    For nDesp = 0 To lstLabs.ListCount - 1
'        If lstLabs.Selected(nDesp) Then
'            rsTemp.AddNew
'            rsTemp!IdUser = GetRightNumber(cmbUsers.Text)
'            rsTemp!IdLabs = GetRightNumber(lstLabs.List(nDesp))
'            rsTemp.Update
'        End If
'    Next
'    rsTemp.Close


End Sub


Private Sub GuardarAreasyAccesos()



End Sub

Private Sub lstLabs_Click()

End Sub

Private Sub tvAreas_NodeCheck(ByVal Node As MSComctlLib.Node)
Dim nHijos  As Long
Dim xNodoHijo As MSComctlLib.Node
Dim xNodo As MSComctlLib.Node
Dim xNodoPadre As MSComctlLib.Node
Dim nChecked As Long
Dim nTotalChecks As Long

    On Error GoTo Salida
    
    'verifico si son los Nodos Raiz o Primer SubNodo
    If InStr(Node.Key, K_RAMA) > 0 Then
        
        '=======================================================================
        'QUITA LA TILDE A LA RAMA SUPERIOR SI NO ESTA TODOS TILDADOS O VICEVERSA
        'Si es la ultima Rama
        '* Si estan todos los de ula ultima Rama con tilde la pongo
        '  al Nodo Padre la tilde
        '* SI estan todos Sin Tilde le quito al nodo padre la tilde
        Set xNodoPadre = Node.Parent
        Set xNodo = Node.FirstSibling
        nChecked = 0
        nTotalChecks = xNodoPadre.Children
        While True
            nChecked = nChecked + IIf(xNodo.Checked, 1, 0)
            If xNodo.LastSibling = xNodo Then GoTo ExitLoop1
            Set xNodo = xNodo.Next
        Wend
ExitLoop1:
        xNodoPadre.Checked = (nChecked = nTotalChecks)
        '=======================================================================
        
        '=======================================================================
        'QUITA LA TILDE A LA RAMA SUPERIOR SI NO ESTA TODOS TILDADOS O VICEVERSA
        '* Si estan todos los de ula ultima Rama con tilde la pongo
        '  al Nodo Padre la tilde
        '* SI estan todos Sin Tilde le quito al nodo padre la tilde
        Set xNodoPadre = Node.Parent.Parent
        Set xNodo = Node.Parent.FirstSibling
        nChecked = 0
        nTotalChecks = xNodoPadre.Children
        While True
            nChecked = nChecked + IIf(xNodo.Checked, 1, 0)
            If xNodo.LastSibling = xNodo Then GoTo ExitLoop2
            Set xNodo = xNodo.Next
        Wend
ExitLoop2:
        xNodoPadre.Checked = (nChecked = nTotalChecks)
        '=======================================================================
        
        
        
    
    ElseIf Left(Node.Key, 4) = K_NODO Or Left(Node.Key, 4) = K_ROOT Then
    
    
        '=======================================================================
        'QUITA LA TILDE A LA RAMA SUPERIOR SI NO ESTA TODOS TILDADOS O VICEVERSA
        '* Si estan todos los de ula ultima Rama con tilde la pongo
        '  al Nodo Padre la tilde
        '* SI estan todos Sin Tilde le quito al nodo padre la tilde
        Set xNodoPadre = Node.Parent
        Set xNodo = Node.FirstSibling
        nChecked = 0
        nTotalChecks = xNodoPadre.Children
        While True
            nChecked = nChecked + IIf(xNodo.Checked, 1, 0)
            If xNodo.LastSibling = xNodo Then GoTo ExitLoop3
            Set xNodo = xNodo.Next
        Wend
ExitLoop3:
        xNodoPadre.Checked = (nChecked = nTotalChecks)
        '=======================================================================
    
        
        nHijos = Node.Children
        Set xNodoHijo = Node.Child
        
        xNodoHijo.Checked = Node.Checked
        Set xNodoHijo = xNodoHijo.Next
        While True
            xNodoHijo.Checked = Node.Checked
            Set xNodoHijo = xNodoHijo.Next
        Wend
    End If
    
Salida:
    
End Sub

