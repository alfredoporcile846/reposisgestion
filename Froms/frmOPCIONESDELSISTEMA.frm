VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmOPCIONESDELSISTEMA 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Opciones del Sistema"
   ClientHeight    =   5325
   ClientLeft      =   2370
   ClientTop       =   3690
   ClientWidth     =   7350
   Icon            =   "frmOPCIONESDELSISTEMA.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5325
   ScaleWidth      =   7350
   Begin VB.TextBox txtDescuentoXPack 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00C0FFFF&
      Height          =   285
      Left            =   6000
      TabIndex        =   14
      Text            =   "0.00"
      Top             =   1920
      Width           =   1215
   End
   Begin VB.CommandButton Command4 
      Caption         =   "Modif. alicuota de IVA"
      Height          =   375
      Left            =   3960
      TabIndex        =   12
      Top             =   1320
      Width           =   3255
   End
   Begin VB.CheckBox Check1 
      Caption         =   "Factura con IVA"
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
      Left            =   240
      TabIndex        =   11
      Top             =   720
      Width           =   2655
   End
   Begin VB.CommandButton btncodmaestros 
      Caption         =   "Modif. de Codigos de Tablas"
      Height          =   375
      Left            =   3960
      TabIndex        =   10
      Top             =   960
      Width           =   3255
   End
   Begin VB.CommandButton Command3 
      Caption         =   "Mod. alicuota de Perc. a clientes"
      Height          =   375
      Left            =   3960
      TabIndex        =   9
      Top             =   600
      Width           =   3255
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Mod. alicuota de Ret. a proveedores"
      Height          =   375
      Left            =   3960
      TabIndex        =   8
      Top             =   240
      Width           =   3255
   End
   Begin MSComDlg.CommonDialog Controles 
      Left            =   3720
      Top             =   3840
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.CommandButton Command2 
      Caption         =   ".."
      Height          =   255
      Left            =   6840
      TabIndex        =   5
      Top             =   3360
      Width           =   375
   End
   Begin VB.CommandButton btnModificacion 
      Caption         =   "Modificar"
      Height          =   600
      Left            =   5520
      Picture         =   "frmOPCIONESDELSISTEMA.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   4440
      Width           =   810
   End
   Begin VB.CommandButton btnCancelar 
      Cancel          =   -1  'True
      Caption         =   "Cerrar"
      Height          =   600
      Left            =   6360
      Picture         =   "frmOPCIONESDELSISTEMA.frx":058C
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   4440
      Width           =   870
   End
   Begin VB.CheckBox CheckretIIBB 
      Caption         =   "Aplicar Ret. de IIBB"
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
      Left            =   240
      TabIndex        =   1
      Top             =   480
      Width           =   2655
   End
   Begin VB.CheckBox Checkperciibb 
      Caption         =   "Aplicar Perc. de IIBB"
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
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   2655
   End
   Begin VB.Label Label2 
      Caption         =   "Descuento de venta a producto por pack:"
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
      Left            =   2040
      TabIndex        =   13
      Top             =   1920
      Width           =   3855
   End
   Begin VB.Label lblcuenta 
      Alignment       =   1  'Right Justify
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   240
      TabIndex        =   7
      Top             =   3720
      Width           =   2175
   End
   Begin VB.Label lblrutapatron 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   285
      Left            =   240
      TabIndex        =   6
      Top             =   3360
      Width           =   6615
   End
   Begin VB.Label Label1 
      Caption         =   "Archivo de actualizacion del Patrón"
      Height          =   255
      Left            =   240
      TabIndex        =   4
      Top             =   3120
      Width           =   2895
   End
End
Attribute VB_Name = "frmOPCIONESDELSISTEMA"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim STSQL As String
Dim conn As New ADODB.Connection

Dim rsComp As New ADODB.Recordset


Private Sub btnCancelar_Click()

Unload Me

End Sub

Private Sub btnModificacion_Click()


MousePointer = vbHourglass



If Me.Checkperciibb.Value = 1 Then
    STSQL = " UPDATE Auxiliar SET Auxiliar.NroCod = 1 WHERE ((( Auxiliar.Tabla)='PercibeIIBB')) "
    conn.Execute STSQL

Else
    STSQL = " UPDATE Auxiliar SET Auxiliar.NroCod = 0 WHERE ((( Auxiliar.Tabla)='PercibeIIBB')) "
    conn.Execute STSQL

End If




If Me.CheckRetIIBB.Value = 1 Then
    STSQL = " UPDATE Auxiliar SET Auxiliar.NroCod = 1 WHERE ((( Auxiliar.Tabla)='RetieneIIBB')) "
    conn.Execute STSQL

Else
    STSQL = " UPDATE Auxiliar SET Auxiliar.NroCod = 0 WHERE ((( Auxiliar.Tabla)='RetieneIIBB')) "
    conn.Execute STSQL

End If




If Len(Trim$(Me.lblrutapatron.Caption)) > 0 Then
    'Call Leerpatrontxt(Me.lblrutapatron.Caption)
End If




STSQL = " UPDATE Auxiliar SET Auxiliar.Dato = " & Me.txtDescuentoXPack.Text & "  WHERE (((Auxiliar.Tabla)='DECXPACK'))"
conn.Execute STSQL




MousePointer = vbDefault




MsgBox "Datos Actualizados ", vbInformation, "Atención"


Call cargacheck



End Sub

Private Sub Command1_Click()

FormMODALICUOTASPROVEEDORES.Show vbModal


End Sub

Private Sub Command2_Click()

lblrutapatron.Caption = ""

On Error GoTo cancelar
Controles.Flags = 4
Controles.Filter = "Archivos de texto (*.txt)|*.txt| "
Controles.FilterIndex = 1
Controles.ShowOpen

'If Right(Controles.FileName, 3) <> "rtf" Then
'Texto.LoadFile Controles.FileName, rtfText
'Else
'Texto.LoadFile Controles.FileName, rtfRTF
'End If

If Not Controles.FileName = "" Then
    Me.lblrutapatron.Caption = Controles.FileName
End If



cancelar:
Exit Sub

End Sub

Private Sub Command3_Click()

FormMODALICUOTASCLIENTES.Show vbModal



End Sub

Private Sub Form_Load()

Call CenterWin(Me)
'lFirstActivate = True
Set conn = New ADODB.Connection

If Principal.lblflato.BorderStyle = 0 Then
    Me.BackColor = &H8000000F
    conn.ConnectionString = Connect
Else
    Me.BackColor = &H80&
    conn.ConnectionString = ConnectPRUEBA
End If
conn.Open


Call cargacheck


    Call PieDeFormulario(Me)
End Sub

Private Sub cargacheck()

Set rsComp = New ADODB.Recordset

STSQL = " SELECT * FROM Auxiliar "
rsComp.Open STSQL, conn, adOpenDynamic, adLockOptimistic
If (rsComp.BOF And rsComp.EOF) = False Then
    rsComp.MoveFirst
    Do While Not rsComp.EOF
        If rsComp.Fields!Tabla = "PercibeIIBB" Then
            If rsComp.Fields!NroCod = 0 Then
                Checkperciibb.Value = 0
            Else
                Checkperciibb.Value = 1
            End If
        End If
        
        If rsComp.Fields!Tabla = "RetieneIIBB" Then
            If rsComp.Fields!NroCod = 0 Then
                CheckRetIIBB.Value = 0
            Else
                CheckRetIIBB.Value = 1
            End If
        End If
        
        If rsComp.Fields!Tabla = "DECXPACK" Then
            txtDescuentoXPack.Text = Format(rsComp.Fields!Dato, fmtIMPORTE2)
        End If
        
        rsComp.MoveNext
    Loop

End If












End Sub

Private Sub Form_Unload(Cancel As Integer)


    On Error Resume Next
    rsComp.Close
    conn.Close


End Sub








Private Function Leerpatrontxt(ruta As String)

Dim sql As String

Dim mivariable As String

Dim BN As String
Dim CUITIIBB As String
Dim tasaperc As Double
Dim tasaretencion As Double


Me.lblcuenta.Caption = 0

Open ruta For Input As #1

While Not EOF(1)
    Line Input #1, mivariable
    If Not Mid$(mivariable, 42, 1) = "B" Then
        BN = Mid$(mivariable, 42, 1)
        CUITIIBB = Mid$(mivariable, 28, 11)
        
        
        
        'If CUITIIBB = "23081085749" Then
        
        
        'MsgBox ""
        
        'End If
        
        
        
        tasaperc = CDbl(Mid$(mivariable, 46, 4))
        tasaperc = tasaperc / 100
        tasaretencion = CDbl(Mid$(mivariable, 51, 4))
        tasaretencion = tasaretencion / 100
        
        sql = "  UPDATE Clientes SET Clientes.TASAPERCEPCION = " & tasaperc & " " & _
              "  WHERE Clientes.CUITPADRON = '" & CUITIIBB & "' "
        conn.Execute sql
        
        sql = "  UPDATE Proveedores SET Proveedores.tasaretiibb = " & tasaretencion & " " & _
              "  WHERE  Proveedores.cuitiibb = '" & CUITIIBB & "' "
        conn.Execute sql
        
        
        
    End If
    
    Me.lblcuenta.Caption = Me.lblcuenta.Caption + 1
    
    
Wend

Close #1


End Function

Private Sub txtDescuentoXPack_KeyPress(KeyAscii As Integer)

If InStr(".,0123456789+ " & Chr(8), Chr(KeyAscii)) = 0 Then KeyAscii = 0


End Sub
