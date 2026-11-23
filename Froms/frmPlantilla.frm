VERSION 5.00
Begin VB.Form frmPlantilla 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Fomulario Base"
   ClientHeight    =   4935
   ClientLeft      =   4635
   ClientTop       =   3480
   ClientWidth     =   7200
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4935
   ScaleWidth      =   7200
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton btnComandos 
      Caption         =   ">>"
      Height          =   375
      Index           =   8
      Left            =   6600
      TabIndex        =   1
      Top             =   4440
      Width           =   495
   End
   Begin VB.CommandButton btnComandos 
      Caption         =   ">"
      Height          =   375
      Index           =   7
      Left            =   6120
      TabIndex        =   2
      Top             =   4440
      Width           =   495
   End
   Begin VB.CommandButton btnComandos 
      Caption         =   "<"
      Height          =   375
      Index           =   6
      Left            =   5640
      TabIndex        =   3
      Top             =   4440
      Width           =   495
   End
   Begin VB.CommandButton btnComandos 
      Caption         =   "Cancelar"
      Height          =   375
      Index           =   4
      Left            =   3600
      TabIndex        =   0
      Top             =   4440
      Width           =   855
   End
   Begin VB.CommandButton btnComandos 
      Caption         =   "Baja"
      Height          =   375
      Index           =   2
      Left            =   1800
      TabIndex        =   4
      Top             =   4440
      Width           =   855
   End
   Begin VB.CommandButton btnComandos 
      Caption         =   "Alta"
      Height          =   375
      Index           =   1
      Left            =   960
      TabIndex        =   5
      Top             =   4440
      Width           =   855
   End
   Begin VB.CommandButton btnComandos 
      Caption         =   "<<"
      Height          =   375
      Index           =   5
      Left            =   5160
      TabIndex        =   8
      Top             =   4440
      Width           =   495
   End
   Begin VB.CommandButton btnComandos 
      Caption         =   "Modificar"
      Height          =   375
      Index           =   0
      Left            =   120
      TabIndex        =   7
      Top             =   4440
      Width           =   855
   End
   Begin VB.CommandButton btnComandos 
      Caption         =   "Guardar"
      Height          =   375
      Index           =   3
      Left            =   2760
      TabIndex        =   6
      Top             =   4440
      Width           =   855
   End
   Begin VB.Label Label1 
      Caption         =   "ATENCION NO USAR ESTE FORMULARIO.... ES UNA PLANTILLA NO USAR....OK !!!"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1815
      Left            =   120
      TabIndex        =   9
      Top             =   360
      Width           =   6855
   End
End
Attribute VB_Name = "frmPlantilla"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim lFirstActivate As Boolean
Dim lInEdit As Boolean


Dim sRs As New ADODB.Recordset
Dim sConn As New ADODB.Connection

Private Sub btnComandos_Click(Index As Integer)
    Select Case Index
        Case MODIFICAR
            If ADOEdit(sRs) Then
                EnableEdit True
            End If
        
        Case ALTA
            If ADONew(sRs) Then
                ResetData
                EnableEdit True
            End If
            
        Case BAJA
            If ADODel(sRs) Then
                DeleteData
            End If
            
        Case GUARDAR
            GuardarRegistro
            If ADOSave(sRs) Then
                EnableEdit False
            End If
       
        Case CANCELAR
            If lInEdit Then
                ADOCancel sRs
                EnableEdit False
            Else
                Unload Me
            End If
        
        Case MOVFIRST
            If ADOFirst(sRs) Then
                MostrarRegistro
            End If
        
        Case MOVPREV
            If ADOPrev(sRs) Then
                MostrarRegistro
            End If
        
        Case MOVNEXT
            If ADONext(sRs) Then
                MostrarRegistro
            End If
        
        Case MOVLAST
            If ADOLast(sRs) Then
                MostrarRegistro
            End If
    End Select
End Sub

Private Sub Form_Activate()
    If lFirstActivate Then
        lFirstActivate = False
    End If
End Sub

Private Sub Form_Load()
    CenterWin Me
    lFirstActivate = True
    
    'sConn.Open sConBdQuilmes_bs
    Call PieDeFormulario(Me)
End Sub

Function EnableEdit(lEdit As Boolean)

    lInEdit = lEdit
    
    

    'HABILITAR - DESHABILITAR COMANDOS
    btnComandos(MODIFICAR).Enabled = Not lEdit                              'Modificar
    btnComandos(ALTA).Enabled = Not lEdit                                   'Alta
    btnComandos(BAJA).Enabled = Not lEdit                                    'Baja
    btnComandos(GUARDAR).Enabled = lEdit                                'Guardar
    btnComandos(CANCELAR).Caption = IIf(lEdit, "Cancelar", "Cerrar")    'Cancelar
    
    btnComandos(MOVFIRST).Enabled = Not lEdit     '<<
    btnComandos(MOVPREV).Enabled = Not lEdit      ' <
    btnComandos(MOVNEXT).Enabled = Not lEdit      ' >
    btnComandos(MOVLAST).Enabled = Not lEdit      '>>
End Function

Private Sub Form_Unload(Cancel As Integer)

    On Error Resume Next
    
    sRs.Close
    sConn.Close
    Set sConn = Nothing
    Set sRs = Nothing
End Sub

Private Sub ResetData()
    'Tesetear los valores para un registro nuevo
End Sub

Private Sub DeleteData()
    'Borra el registro
End Sub

Private Sub MostrarRegistro()
    'Actualiza los controles de muestra de registyro
End Sub


Private Sub GuardarRegistro()
    'Actuliza la base con los controles
    On Error GoTo UnError
    
    With sRs
    
    
    End With
    Exit Sub
    
UnError:
    MsgBox Err.Description, vbOKOnly + vbExclamation, "Error"
    Rem ADOCancel rsEquipos
End Sub
