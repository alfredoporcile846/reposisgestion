VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmPRESENTACIONRETIIBB 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Presentacion de retenciones de IIBB"
   ClientHeight    =   6060
   ClientLeft      =   3405
   ClientTop       =   2475
   ClientWidth     =   9960
   Icon            =   "frmPRESENTACIONRETIIBB.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6060
   ScaleWidth      =   9960
   Begin VB.CommandButton btnsalir 
      Caption         =   "Salir"
      Height          =   375
      Left            =   8400
      TabIndex        =   4
      Top             =   5520
      Width           =   1455
   End
   Begin VB.CommandButton btnimprimir 
      Caption         =   "Generar"
      Height          =   375
      Left            =   6960
      TabIndex        =   3
      Top             =   5520
      Width           =   1455
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Mostrar"
      Height          =   615
      Left            =   8760
      TabIndex        =   2
      Top             =   120
      Width           =   1095
   End
   Begin VB.TextBox TextFechaHasta 
      Height          =   285
      Left            =   1440
      TabIndex        =   1
      Top             =   240
      Width           =   1275
   End
   Begin VB.TextBox TextFechaDesde 
      Height          =   285
      Left            =   0
      TabIndex        =   0
      Top             =   240
      Width           =   1275
   End
   Begin MSFlexGridLib.MSFlexGrid gridDetalle 
      Height          =   4575
      Left            =   0
      TabIndex        =   5
      Top             =   840
      Width           =   9855
      _ExtentX        =   17383
      _ExtentY        =   8070
      _Version        =   393216
   End
   Begin MSComDlg.CommonDialog Controles 
      Left            =   5400
      Top             =   120
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      CancelError     =   -1  'True
      FontName        =   "Arial"
   End
   Begin VB.Label Label3 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      Caption         =   "Total de Retencion a presentar:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   0
      TabIndex        =   9
      Top             =   5520
      Width           =   3825
   End
   Begin VB.Label EtiTotal 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      Caption         =   "0.00"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   4920
      TabIndex        =   8
      Top             =   5520
      Width           =   540
   End
   Begin VB.Label Label2 
      Appearance      =   0  'Flat
      BackColor       =   &H00808080&
      BackStyle       =   0  'Transparent
      Caption         =   "Hasta"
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
      Height          =   255
      Left            =   1500
      TabIndex        =   7
      Top             =   0
      Width           =   1455
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Desde"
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
      Left            =   0
      TabIndex        =   6
      Top             =   0
      Width           =   1455
   End
End
Attribute VB_Name = "frmPRESENTACIONRETIIBB"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Option Explicit

Dim conn As New ADODB.Connection

Const fmtNro = "######0.00"




Private Sub BtnImprimir_Click()



On Error GoTo cancelar
Dim NombreArchivo As String


Controles.Filter = "Archivos de texto (*.txt)|*.txt| "


Controles.FilterIndex = 1
Controles.ShowSave
NombreArchivo = Controles.FileName


'If Controles.FilterIndex <> 2 Then
'    Texto.SaveFile NombreArchivo, rtfText
'Else
'    If Right(NombreArchivo, 3) <> "rtf" Then
'        NombreArchivo = Left(NombreArchivo, Len(NombreArchivo) - 3) & "rtf"
'    End If
'    Texto.SaveFile NombreArchivo, rtfRTF
'End If


Call generartxtiibb(NombreArchivo)


cancelar:
Exit Sub




End Sub

Private Sub BtnSalir_Click()

Unload Me

End Sub

Private Sub Command1_Click()

Call InitGrid

Me.EtiTotal.Caption = "0.00"

If IsDate(TextFechaDesde.Text) And IsDate(TextFechaHasta.Text) Then
    Call aplicaremitos
End If



End Sub

Private Sub Form_Load()

    If Principal.lblflato.BorderStyle = 0 Then
        Me.BackColor = &H8000000F
        conn.ConnectionString = Connect
    Else
        Me.BackColor = &H80&
        conn.ConnectionString = ConnectPRUEBA
    End If
    conn.Open



Call CenterWin(Me)


Call InitGrid



Call SetLocaleInfo(GetSystemDefaultLCID(), LOCALE_SDECIMAL, ",")



    Call PieDeFormulario(Me)
End Sub









Private Sub Form_Unload(Cancel As Integer)

    On Error Resume Next
    
    Call SetLocaleInfo(GetSystemDefaultLCID(), LOCALE_SDECIMAL, ".")

    conn.Close


End Sub




Private Sub TextFechaDesde_KeyPress(KeyAscii As Integer)
    KeyAscii = fmtFecha(TextFechaDesde, KeyAscii)
End Sub

Private Sub TextFechaHasta_KeyPress(KeyAscii As Integer)
    KeyAscii = fmtFecha(TextFechaHasta, KeyAscii)
End Sub



Private Sub InitGrid()
    Dim nDesp As Long
    Dim s As Integer
    
    With gridDetalle
        .Clear
        .Cols = 7
        .Rows = 1
        .Font.Size = 8
        
        .TextMatrix(0, 0) = ""
        .TextMatrix(0, 1) = "CUIT"
        .TextMatrix(0, 2) = "Fecha"
        .TextMatrix(0, 3) = "Suc"
        .TextMatrix(0, 4) = "Nro"
        .TextMatrix(0, 5) = "Impte Ret"
        .TextMatrix(0, 6) = "Tipo"
        
        
        
        
        
        '.TextMatrix(0, 0) = ""
        '.TextMatrix(0, 1) = "CUIT"
        '.TextMatrix(0, 2) = "Fecha Ret"
        '.TextMatrix(0, 3) = "Sucursal"
        '.TextMatrix(0, 4) = "Nro. Emisión"
        '.textMatrix(0, 5) = "Importe_Ret"
        '.textMatrix(0, 6) = "TipodeOP"

        .ColWidth(0) = 0
        .ColWidth(1) = 1300
        .ColWidth(2) = 1200
        .ColWidth(3) = 800
        .ColWidth(4) = 1500
        .ColWidth(5) = 1500
        .ColWidth(6) = 500
   
        
        .ColAlignment(1) = 1
        .ColAlignment(2) = 1
        .ColAlignment(3) = 1
        .ColAlignment(4) = 1
        .ColAlignment(5) = 7
        .ColAlignment(6) = 1

        
        
        
        For s = 0 To 6
            .Row = 0
            .Col = s
            .CellFontBold = True
            .CellBackColor = vbCyan
        Next s

        
    
    
    
    End With
End Sub


         
         
         
Private Function aplicaremitos()

Dim sql As String
Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

Dim xneto As Double
Dim xpercep As Double


Dim fdesde As String
Dim fhasta As String


xpercep = 0


'sql = "  SELECT Ctacte.NroCuit, Ctacte.Fecha, Ctacte.Letra, Ctacte.Nrosuc, Ctacte.NroCompbte, Ctacte.Neto, Ctacte.Retenibr, Ctacte.Fecha, Ctacte.Tipo, Ctacte.Anulado " & _
      "  From Ctacte " & _
      "  WHERE (((Ctacte.Neto)>0) AND ((Ctacte.Retenibr)>0) AND ((Ctacte.Fecha) Between       #" & Format(TextFechaDesde.Text, "mm/dd/yyyy") & "#" & " and # " & Format(TextFechaHasta.Text, "mm/dd/yyyy") & "# ) AND ((Ctacte.Tipo)=1 Or (Ctacte.Tipo)=2 Or (Ctacte.Tipo)=3) AND ((Ctacte.Anulado)=False)) " & _
      "  ORDER BY Ctacte.NroCompbte, Ctacte.Fecha "



sql = " SELECT altas_de_datos.ID, altas_de_datos.NROSUC, altas_de_datos.NUMERO, altas_de_datos.NUMEROIIBB, altas_de_datos.FECHA, altas_de_datos.CODIGO, altas_de_datos.RAZONSOCIAL, altas_de_datos.CUIT, altas_de_datos.RETENIBR, altas_de_datos.TOTAL, altas_de_datos.TIPO, altas_de_datos.Anulado, altas_de_datos.coefIIBB, altas_de_datos.NetoIIBB " & _
      " From altas_de_datos " & _
      " WHERE (((altas_de_datos.FECHA) Between  #" & Format(TextFechaDesde.Text, "mm/dd/yyyy") & "#" & " and # " & Format(TextFechaHasta.Text, "mm/dd/yyyy") & "# ) AND ((altas_de_datos.RETENIBR)>0) AND ((altas_de_datos.TIPO)=7) AND ((altas_de_datos.Anulado)=False)) " & _
      " ORDER BY altas_de_datos.NUMEROIIBB, altas_de_datos.FECHA "

rs.Open sql, conn, adLockOptimistic

'.TextMatrix(0, 0) = ""
'.TextMatrix(0, 1) = "CUIT"
'.TextMatrix(0, 2) = "Fecha Ret"
'.TextMatrix(0, 3) = "Sucursal"
'.TextMatrix(0, 4) = "Nro. Emisión"
'.textMatrix(0, 5) = "Importe_Ret"
'.textMatrix(0, 6) = "TipodeOP"

        
If (rs.EOF And rs.BOF) = False Then
    rs.MoveFirst
    Do While Not rs.EOF
        With gridDetalle
            .AddItem ""
            .TextMatrix(.Rows - 1, 1) = Trim$(rs!Cuit)
            .TextMatrix(.Rows - 1, 2) = rs!Fecha
            .TextMatrix(.Rows - 1, 3) = Format(1, "0000")
            .TextMatrix(.Rows - 1, 4) = Format(rs.Fields!NUMEROIIBB, "00000000")
            .TextMatrix(.Rows - 1, 5) = Format(rs.Fields!retenibr, "00000000.00")
            .TextMatrix(.Rows - 1, 6) = "A"
        
            
            xpercep = xpercep + CDbl(rs.Fields!retenibr)
            
        End With
        rs.MoveNext
    Loop
End If

rs.Close



Me.EtiTotal.Caption = xpercep



End Function
         
         
Private Function generartxtiibb(nombruta As String)

Dim BL As String
Dim nDesp As Integer
BL$ = "                                                                                                            "
    
Open nombruta For Output As #1

'.TextMatrix(0, 0) = ""
'.TextMatrix(0, 1) = "CUIT"
'.TextMatrix(0, 2) = "Fecha Ret"
'.TextMatrix(0, 3) = "Sucursal"
'.TextMatrix(0, 4) = "Nro. Emisión"
'.textMatrix(0, 5) = "Importe_Ret"
'.textMatrix(0, 6) = "TipodeOP"

For nDesp = 1 To gridDetalle.Rows - 1
    Print #1, Spc(0); Trim$(gridDetalle.TextMatrix(nDesp, 1)) & Trim$(gridDetalle.TextMatrix(nDesp, 2)) & Trim$(gridDetalle.TextMatrix(nDesp, 3)) & Trim$(gridDetalle.TextMatrix(nDesp, 4)) & Trim$(gridDetalle.TextMatrix(nDesp, 5)) & Trim$(gridDetalle.TextMatrix(nDesp, 6))
Next nDesp

Close #1
    

End Function


