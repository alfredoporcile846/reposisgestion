VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmDatos 
   Caption         =   "Cargar Certificado de Retención pendiente"
   ClientHeight    =   8715
   ClientLeft      =   2250
   ClientTop       =   1710
   ClientWidth     =   13980
   LinkTopic       =   "Form1"
   ScaleHeight     =   8715
   ScaleWidth      =   13980
   Begin VB.CommandButton Command2 
      Caption         =   "MOSTRAR"
      Height          =   375
      Left            =   5640
      TabIndex        =   11
      Top             =   2160
      Width           =   1815
   End
   Begin VB.OptionButton Option2 
      Caption         =   "(Sólo los pendientes)"
      Height          =   255
      Left            =   9600
      TabIndex        =   6
      Top             =   480
      Width           =   2295
   End
   Begin VB.OptionButton Option1 
      Caption         =   "TODOS (los ya cargados y pendientes)"
      Height          =   495
      Left            =   6600
      TabIndex        =   5
      Top             =   360
      Value           =   -1  'True
      Width           =   2535
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Height          =   3975
      Left            =   1560
      TabIndex        =   3
      Top             =   2760
      Width           =   10695
      _ExtentX        =   18865
      _ExtentY        =   7011
      _Version        =   393216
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
            LCID            =   11274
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
            LCID            =   11274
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
   Begin VB.CommandButton Command1 
      Caption         =   "eliminar"
      Height          =   495
      Index           =   2
      Left            =   8280
      TabIndex        =   2
      Top             =   6960
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.CommandButton cmdopciones 
      Caption         =   "editar"
      Height          =   495
      Index           =   1
      Left            =   5640
      TabIndex        =   1
      Top             =   6960
      Width           =   2055
   End
   Begin VB.CommandButton cmdopciones 
      Caption         =   "Nuevo"
      Height          =   495
      Index           =   0
      Left            =   2760
      TabIndex        =   0
      Top             =   6960
      Visible         =   0   'False
      Width           =   2055
   End
   Begin MSComCtl2.DTPicker DTPicker1 
      Height          =   300
      Left            =   7800
      TabIndex        =   7
      Top             =   1440
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   529
      _Version        =   393216
      Format          =   24313857
      CurrentDate     =   38836
   End
   Begin MSComCtl2.DTPicker DTPicker2 
      Height          =   300
      Left            =   10320
      TabIndex        =   8
      Top             =   1440
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   529
      _Version        =   393216
      Format          =   24313857
      CurrentDate     =   38836
   End
   Begin VB.Label Label3 
      Caption         =   "y"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   9720
      TabIndex        =   10
      Top             =   1440
      Width           =   495
   End
   Begin VB.Label Label2 
      Caption         =   "Entre"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   6600
      TabIndex        =   9
      Top             =   1440
      Width           =   735
   End
   Begin VB.Label Label1 
      Caption         =   "Elija el Recibo a cargar certificado:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   480
      TabIndex        =   4
      Top             =   480
      Width           =   6015
   End
End
Attribute VB_Name = "frmDatos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdOpciones_Click(Index As Integer)
    Select Case Index
        Case 0: Call Agregar
        Case 1: Call Editar
        Case 2: Call Eliminar
        Case 3: Unload Me
    End Select
End Sub

Private Sub Command2_Click()
Dim sql, sSql As String

Call Desconectar


sql = ""
sSql = ""
sql = "select * from RetencionesRecibospendientes"

If Me.Option1.Value = True Then
 sSql = ""
Else
 sSql = " where RetencionesRecibospendientes.RETGANCertificadonro is Null"
 sql = sql + sSql
End If

If Me.DTPicker1.Value <> "" Then
  sSql = IIf(sSql <> "", " and ", " where ")
  sql = sql + sSql + "RetencionesRecibospendientes.Fecha>#" & Format(Month(Me.DTPicker1), "00") & "/" & Format(Day(Me.DTPicker1), "00") & "/" & Format(Year(Me.DTPicker1), "0000") & "#"
End If


Call IniciarConexion

 rs.Open sql, cnn, adOpenStatic, adLockOptimistic
    
    With DataGrid1
        .AllowUpdate = False
    End With
    
    Call CargarDataGrid(DataGrid1)
End Sub

Private Sub datagrid1_DblClick()
    Call Editar
End Sub

Private Sub Form_Load()
Dim sql As String
   sql = ""
    Me.DTPicker1 = "01/01/2016"
    Me.DTPicker2 = Now
    
    
    
    Call IniciarConexion
    
    
    
    sql = "select * from RetencionesRecibospendientes where RetencionesRecibospendientes.fecha between #" & Format(Month(Me.DTPicker1), "00") & "/" & Format(Day(Me.DTPicker1), "00") & "/" & Format(Year(Me.DTPicker1), "0000") & "# and #" & Format(Month(Me.DTPicker2), "00") & "/" & Format(Day(Me.DTPicker2), "00") & "/" & Format(Year(Me.DTPicker2), "0000") & "#"
  
    
    
    
    rs.Open sql, cnn, adOpenStatic, adLockOptimistic
    
    With DataGrid1
        .AllowUpdate = False
    End With
    
    Call CargarDataGrid(DataGrid1)
    
    Call PieDeFormulario(Me)
End Sub

' Elimina el registro
'''''''''''''''''''''
Private Sub Eliminar()

    If DataGrid1.Row = -1 Then
        MsgBox "No hay ningún registro para eliminar", vbInformation
        Exit Sub
    End If
    
    With DataGrid1
        If MsgBox("Se va a eliminar el registro : está seguro ", _
                    vbExclamation + vbYesNo, "Eliminar") = vbYes Then
            
            
            rs.Delete
                        
            ' Actualiza el recordset
            rs.Update
            DataGrid1.Refresh
        End If
    End With
End Sub

' agrega uno nuevo
'''''''''''''''''''''''
Sub Agregar()
    
    'With frmedit
    '    frmedit.ACCION = AGREGAR_REGISTRO
    '    frmedit.Lblfecha = Format(Date, "mm/dd/yyyy")
    '    frmedit.Show vbModal
    '    DataGrid1.Refresh
    'End With
    
End Sub


'Abre el formulario para Editar el registro seleccionado
'''''''''''''''''''''''''''''''''''''''''''''''''''''''''
Private Sub Editar()

    Dim i As Integer
    
    If DataGrid1.Row = -1 Then Exit Sub
    
    With frmedit
        ' obtiene el elemento seleccionado, el id
        .lblid = rs("id")
        
        ' llena los campos
        For i = 1 To 6
            .Text1(i).Text = rs(i)
        Next
        
      '  .lblfecha = rs(5)
        .ACCION = EDITAR_REGISTRO
        
        .Show vbModal
        DataGrid1.Refresh
        
    End With

End Sub

Private Sub Form_Unload(Cancel As Integer)
    Call Desconectar
End Sub

Private Sub mnusalir_Click()
    Unload Me
    End
End Sub


