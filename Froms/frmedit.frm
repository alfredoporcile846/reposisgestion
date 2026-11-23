VERSION 5.00
Begin VB.Form frmedit 
   Caption         =   "Edición"
   ClientHeight    =   7395
   ClientLeft      =   7230
   ClientTop       =   1425
   ClientWidth     =   8430
   LinkTopic       =   "Form1"
   ScaleHeight     =   7395
   ScaleWidth      =   8430
   Begin VB.TextBox Text1 
      Height          =   615
      Index           =   7
      Left            =   3120
      TabIndex        =   16
      Top             =   6000
      Width           =   2295
   End
   Begin VB.TextBox Text1 
      Alignment       =   1  'Right Justify
      Height          =   375
      Index           =   6
      Left            =   3120
      Locked          =   -1  'True
      TabIndex        =   5
      Top             =   4920
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   4440
      TabIndex        =   7
      Top             =   6840
      Width           =   1335
   End
   Begin VB.CommandButton cmdGuardar 
      Caption         =   "Guardar Cambios"
      Height          =   375
      Left            =   2280
      TabIndex        =   6
      Top             =   6840
      Width           =   1455
   End
   Begin VB.TextBox Text1 
      Alignment       =   1  'Right Justify
      Height          =   375
      Index           =   5
      Left            =   3120
      Locked          =   -1  'True
      TabIndex        =   4
      Top             =   4320
      Width           =   1335
   End
   Begin VB.TextBox Text1 
      Alignment       =   1  'Right Justify
      Height          =   375
      Index           =   4
      Left            =   3120
      Locked          =   -1  'True
      TabIndex        =   3
      Top             =   3720
      Width           =   1335
   End
   Begin VB.TextBox Text1 
      Height          =   375
      Index           =   3
      Left            =   3120
      Locked          =   -1  'True
      TabIndex        =   2
      Top             =   3120
      Width           =   4815
   End
   Begin VB.TextBox Text1 
      Alignment       =   1  'Right Justify
      Height          =   375
      Index           =   2
      Left            =   3120
      Locked          =   -1  'True
      TabIndex        =   1
      Top             =   2520
      Width           =   1335
   End
   Begin VB.TextBox Text1 
      Alignment       =   1  'Right Justify
      Height          =   375
      Index           =   1
      Left            =   3120
      Locked          =   -1  'True
      TabIndex        =   0
      Top             =   1800
      Width           =   1335
   End
   Begin VB.Label Label3 
      Caption         =   "  Datos Recibos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   2880
      TabIndex        =   18
      Top             =   1200
      Width           =   2415
   End
   Begin VB.Label Label2 
      Caption         =   "Certificado NUMERO:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   1080
      TabIndex        =   17
      Top             =   6000
      Width           =   1935
   End
   Begin VB.Line Line4 
      X1              =   1200
      X2              =   1200
      Y1              =   1320
      Y2              =   5760
   End
   Begin VB.Line Line3 
      X1              =   1200
      X2              =   8040
      Y1              =   5760
      Y2              =   5760
   End
   Begin VB.Line Line2 
      X1              =   8040
      X2              =   8040
      Y1              =   1320
      Y2              =   5760
   End
   Begin VB.Line Line1 
      X1              =   1200
      X2              =   8040
      Y1              =   1320
      Y2              =   1320
   End
   Begin VB.Label Label1 
      Caption         =   "Retención:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   6
      Left            =   1440
      TabIndex        =   15
      Top             =   4920
      Width           =   975
   End
   Begin VB.Label lblid 
      ForeColor       =   &H00FF0000&
      Height          =   375
      Left            =   1200
      TabIndex        =   14
      Top             =   600
      Width           =   855
   End
   Begin VB.Label Label1 
      Caption         =   "Comprobante:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   5
      Left            =   1440
      TabIndex        =   13
      Top             =   4320
      Width           =   1215
   End
   Begin VB.Label Label1 
      Caption         =   "Nro. Suc:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   4
      Left            =   1440
      TabIndex        =   12
      Top             =   3720
      Width           =   975
   End
   Begin VB.Label Label1 
      Caption         =   "Nombre o Razón social"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   3
      Left            =   1440
      TabIndex        =   11
      Top             =   3120
      Width           =   975
   End
   Begin VB.Label Label1 
      Caption         =   "Codigo    :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   2
      Left            =   1440
      TabIndex        =   10
      Top             =   2520
      Width           =   1095
   End
   Begin VB.Label Label1 
      Caption         =   "Fecha"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   1
      Left            =   1440
      TabIndex        =   9
      Top             =   1800
      Width           =   975
   End
   Begin VB.Label Label1 
      Caption         =   "id:"
      Height          =   375
      Index           =   0
      Left            =   600
      TabIndex        =   8
      Top             =   600
      Width           =   375
   End
End
Attribute VB_Name = "frmedit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Enum EACCION
    AGREGAR_REGISTRO = 0
    EDITAR_REGISTRO = 1
End Enum

Public IdRegistro As Long
Public ACCION As EACCION

Private Sub cmdGuardar_Click()

On Error GoTo ErrorSub
    
    
    ' Valida el Nombre que no este vacio
    ''''''''''''''''''''''''''''''''
   ' If Trim(Text1(1)) = "" Then
   '     MsgBox "El Nombre de registro no puede estar vacio", vbCritical, "Datos incompletos"
   '     Text1(1).SetFocus
   '     Exit Sub
    
    ' Valida el Apellido
    ''''''''''''''''''''''''''''''''
   ' ElseIf Trim(Text1(2)) = "" Then
   '     MsgBox "El Apellido no puede estar vacio", vbCritical, "Datos incompletos"
   '     Text1(2).SetFocus
   '     Exit Sub
   ' End If

    'Agrega el registro
    '''''''''''''''''''''''''''''''
    
    Select Case ACCION
        Case EDITAR_REGISTRO
        
           
            rs(7) = Text1(7)
        
     '   Case AGREGAR_REGISTRO
        
      '      rs.AddNew
       '     rs(1) = Text1(1)
       '     rs(2) = Text1(2)
        '    rs(3) = Text1(3)
         '   rs(4) = Text1(4)
          '  rs(5) = Text1(5)
           ' rs(6) = Text1(6)
            
    End Select
    
    rs.Update
    
    Unload Me
    Set frmedit = Nothing

Exit Sub
ErrorSub:
    MsgBox Err.Description

End Sub

Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub Form_Activate()
    If Me.ACCION = AGREGAR_REGISTRO Then
       Me.Caption = "Agregar nuevo registro"
    ElseIf Me.ACCION = EDITAR_REGISTRO Then
       Me.Caption = "Editar registro"
    End If
    Me.Text1(7).SetFocus
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyEscape Then
       Unload Me
    End If
End Sub

