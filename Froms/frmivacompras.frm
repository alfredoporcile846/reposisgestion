VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmivacompras 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Compras"
   ClientHeight    =   9075
   ClientLeft      =   4920
   ClientTop       =   840
   ClientWidth     =   12255
   Icon            =   "frmivacompras.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9075
   ScaleWidth      =   12255
   Begin VB.CommandButton BtanExportarexcel 
      Caption         =   "&Exportar Excel"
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
      Left            =   10080
      TabIndex        =   48
      Top             =   1080
      Width           =   1455
   End
   Begin VB.CommandButton cmdimprimir 
      Caption         =   "&Imprimir"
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
      Left            =   10080
      TabIndex        =   9
      Top             =   600
      Width           =   1455
   End
   Begin VB.CommandButton cmdaceptar 
      Caption         =   "Aceptar"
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
      Left            =   10080
      TabIndex        =   8
      Top             =   120
      Width           =   1455
   End
   Begin VB.CommandButton cmdsalir 
      Caption         =   "&Salir"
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
      Left            =   10080
      TabIndex        =   10
      Top             =   1560
      Width           =   1455
   End
   Begin VB.Frame Frame1 
      Height          =   1935
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   9375
      Begin VB.ComboBox cmbcentro1 
         Height          =   315
         Left            =   6360
         TabIndex        =   46
         Top             =   3000
         Visible         =   0   'False
         Width           =   2175
      End
      Begin VB.Frame Frame4 
         Caption         =   "Mes de imputación"
         Height          =   735
         Left            =   4320
         TabIndex        =   44
         Top             =   240
         Width           =   2295
         Begin VB.TextBox txtimputacion 
            Height          =   285
            Left            =   1080
            MaxLength       =   7
            TabIndex        =   3
            Top             =   240
            Width           =   1095
         End
         Begin VB.Label Label10 
            Caption         =   "Mes/Anio"
            Height          =   255
            Left            =   240
            TabIndex        =   45
            Top             =   240
            Width           =   855
         End
      End
      Begin VB.Frame Frame3 
         Caption         =   "Rango de fechas"
         Height          =   735
         Left            =   120
         TabIndex        =   41
         Top             =   240
         Width           =   4095
         Begin VB.TextBox txtdesde 
            Height          =   285
            Left            =   960
            TabIndex        =   1
            Top             =   240
            Width           =   1095
         End
         Begin VB.TextBox txthasta 
            Height          =   285
            Left            =   2760
            TabIndex        =   2
            Top             =   240
            Width           =   1095
         End
         Begin VB.Label Label2 
            Caption         =   "Desde"
            Height          =   255
            Left            =   240
            TabIndex        =   43
            Top             =   240
            Width           =   615
         End
         Begin VB.Label Label1 
            Caption         =   "Hasta"
            Height          =   255
            Left            =   2160
            TabIndex        =   42
            Top             =   240
            Width           =   495
         End
      End
      Begin VB.ComboBox cmbtipocompbte 
         Height          =   315
         Left            =   5880
         TabIndex        =   6
         Top             =   1440
         Width           =   1455
      End
      Begin VB.ComboBox cmbPcias 
         Enabled         =   0   'False
         Height          =   315
         ItemData        =   "frmivacompras.frx":0442
         Left            =   2400
         List            =   "frmivacompras.frx":0444
         Style           =   2  'Dropdown List
         TabIndex        =   5
         Top             =   1440
         Width           =   3375
      End
      Begin VB.ComboBox cmbTipo 
         Height          =   315
         Left            =   120
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   1440
         Width           =   2175
      End
      Begin VB.ComboBox cmborder 
         Height          =   315
         Left            =   7440
         TabIndex        =   7
         Top             =   1440
         Width           =   1455
      End
      Begin VB.Label Label19 
         Caption         =   "Centro de Costos"
         Height          =   255
         Left            =   5160
         TabIndex        =   47
         Top             =   3000
         Visible         =   0   'False
         Width           =   1455
      End
      Begin VB.Label Label7 
         Caption         =   "Tipo"
         Height          =   255
         Left            =   6000
         TabIndex        =   40
         Top             =   1200
         Width           =   1215
      End
      Begin VB.Label Título 
         BackStyle       =   0  'Transparent
         Caption         =   "Provincia"
         Height          =   315
         Left            =   2400
         TabIndex        =   37
         Top             =   1200
         Width           =   975
      End
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo de Listado"
         Height          =   315
         Left            =   120
         TabIndex        =   36
         Top             =   1200
         Width           =   1095
      End
      Begin VB.Label Label3 
         Caption         =   "Ordenado por:"
         Height          =   255
         Left            =   7440
         TabIndex        =   31
         Top             =   1200
         Width           =   1095
      End
   End
   Begin MSFlexGridLib.MSFlexGrid grdcompras 
      Height          =   4935
      Left            =   120
      TabIndex        =   11
      Top             =   2040
      Width           =   12015
      _ExtentX        =   21193
      _ExtentY        =   8705
      _Version        =   393216
   End
   Begin VB.Frame Frame2 
      Height          =   1455
      Left            =   120
      TabIndex        =   12
      Top             =   6960
      Width           =   12015
      Begin VB.Label Label9 
         Caption         =   "Ret Gan."
         Height          =   255
         Left            =   8760
         TabIndex        =   39
         Top             =   600
         Width           =   855
      End
      Begin VB.Label lblretgan 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   9600
         TabIndex        =   38
         Top             =   600
         Width           =   1695
      End
      Begin VB.Label Label8 
         Caption         =   "Ret IIBB"
         Height          =   255
         Left            =   8760
         TabIndex        =   35
         Top             =   240
         Width           =   855
      End
      Begin VB.Label lblretiibb 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   9600
         TabIndex        =   34
         Top             =   240
         Width           =   1695
      End
      Begin VB.Label lblretiva 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   7320
         TabIndex        =   33
         Top             =   960
         Width           =   1335
      End
      Begin VB.Label Label5 
         Caption         =   "Ret. IVA"
         Height          =   255
         Left            =   6240
         TabIndex        =   32
         Top             =   960
         Width           =   855
      End
      Begin VB.Label Label4 
         Caption         =   "NETO 21% / 2.5%"
         Height          =   255
         Left            =   120
         TabIndex        =   30
         Top             =   240
         Width           =   1335
      End
      Begin VB.Label lblneto21 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   1800
         TabIndex        =   29
         Top             =   240
         Width           =   1335
      End
      Begin VB.Label lbliva27 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   4800
         TabIndex        =   28
         Top             =   960
         Width           =   1215
      End
      Begin VB.Label lbliva105 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   4800
         TabIndex        =   27
         Top             =   600
         Width           =   1215
      End
      Begin VB.Label lbliva21 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   4800
         TabIndex        =   26
         Top             =   240
         Width           =   1215
      End
      Begin VB.Label lblneto27 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   1800
         TabIndex        =   25
         Top             =   960
         Width           =   1335
      End
      Begin VB.Label lblneto105 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   1800
         TabIndex        =   24
         Top             =   600
         Width           =   1335
      End
      Begin VB.Label Label11 
         Caption         =   "NETO 10.5%"
         Height          =   255
         Left            =   120
         TabIndex        =   23
         Top             =   600
         Width           =   975
      End
      Begin VB.Label Label12 
         Caption         =   "NETO 27%"
         Height          =   255
         Left            =   120
         TabIndex        =   22
         Top             =   960
         Width           =   975
      End
      Begin VB.Label Label13 
         Caption         =   "IVA 21 % / 2.5 % "
         Height          =   255
         Left            =   3500
         TabIndex        =   21
         Top             =   240
         Width           =   1300
      End
      Begin VB.Label Label14 
         Caption         =   "IVA 10.5%"
         Height          =   255
         Left            =   3500
         TabIndex        =   20
         Top             =   600
         Width           =   1300
      End
      Begin VB.Label Label15 
         Caption         =   "IVA 27%"
         Height          =   255
         Left            =   3500
         TabIndex        =   19
         Top             =   960
         Width           =   1300
      End
      Begin VB.Label Label16 
         Caption         =   "TOTAL:"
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
         Left            =   8760
         TabIndex        =   18
         Top             =   960
         Width           =   735
      End
      Begin VB.Label Label17 
         Caption         =   "No gravado"
         Height          =   255
         Left            =   6240
         TabIndex        =   17
         Top             =   240
         Width           =   975
      End
      Begin VB.Label Label18 
         Caption         =   "Exento"
         Height          =   255
         Left            =   6240
         TabIndex        =   16
         Top             =   600
         Width           =   735
      End
      Begin VB.Label lblexento 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   7320
         TabIndex        =   15
         Top             =   600
         Width           =   1335
      End
      Begin VB.Label lblng 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   7320
         TabIndex        =   14
         Top             =   240
         Width           =   1335
      End
      Begin VB.Label lbltotal 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   9600
         TabIndex        =   13
         Top             =   960
         Width           =   1695
      End
   End
   Begin MSComDlg.CommonDialog Controles 
      Left            =   14040
      Top             =   1800
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Label lblflato 
      Height          =   375
      Left            =   120
      TabIndex        =   49
      Top             =   8520
      Width           =   855
   End
End
Attribute VB_Name = "frmivacompras"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Db As DAO.Database
Const cm = 563
Dim Renglón  As Long

'Const fmtNUMERO = "#########0.00"
'Const sfmtNUMBER = "#########0.00"
'Global Const fmtIMPORTE2 = "#######,##0.00"



Const fmtNUMERO = "#######,##0.00"
Const sfmtNUMBER = "#######,##0.00"



Dim aux As String



Dim conn As New ADODB.Connection


Private Sub BtanExportarexcel_Click()




    
On Error GoTo cancelar
Dim NombreArchivo As String

'Controles.Filter = "Archivos de texto (*.txt)|*.txt|texto enriquecido_(*.rtf)|*.rtf|archivos de cllipper5(*.prg)|*.prg| todos los archivos(*.*)|*.* "

Controles.Filter = "Archivos de Excel (*.xls)|*.xls|*.* "
Controles.FilterIndex = 1
Controles.ShowSave
NombreArchivo = Controles.FileName

'If Controles.FilterIndex <> 2 Then
'    Texto.SaveFile NombreArchivo, rtfText
'Else
'If Right(NombreArchivo, 3) <> "rtf" Then
'    NombreArchivo = Left(NombreArchivo, Len(NombreArchivo) - 3) & "rtf"
'End If
'Texto.SaveFile NombreArchivo

'If Exportar_Excel(App.Path & "\libro1.xls", Grd) Then
If Exportar_Excel(NombreArchivo, Me.grdcompras) Then
    MsgBox " Datos exportados en " & NombreArchivo, vbInformation
End If



cancelar:
Exit Sub

    




End Sub

Private Sub cmbtipo_Click()
cmbPcias.Enabled = IIf(cmbTipo.ListIndex = 1, True, False)
End Sub
Private Sub CentrodeCostos()

'Dim rs As DAO.Recordset
'Dim sql As String
'sql = "select * from centro_de_costos"
'Set rs = db.OpenRecordset(sql, dbOpenSnapshot)
'If rs.RecordCount > 0 Then
'    Do While Not rs.EOF
'        cmbcentro1.AddItem rs!nombre
'        rs.MoveNext
'    Loop
'End If

End Sub

Private Sub cmdaceptar_Click()

grdcompras.Rows = 1

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset


Dim sql, sqltotales As String
Dim Fila As Integer
Dim tneto21, tneto105, tneto27 As Double
Dim tiva21, tiva105, tiva27 As Double
Dim tnograv, texento, ttotal As Double
Dim treteniibb, treteniva, tretengan As Double
tneto105 = 0
tneto21 = 0
tneto21 = 0
tiva105 = 0
tiva21 = 0
tiva27 = 0
texento = 0
tnograv = 0
ttotal = 0
treteniibb = 0
treteniva = 0
tretengan = 0
Fila = 1


sql = ""
    



If cmbtipocompbte.Text = "Gasto" Then
    sql = sql & " AND ((altas_de_datos.GOC)='Gasto bancario' Or (altas_de_datos.GOC)='Gasto') "
ElseIf cmbtipocompbte.Text = "Compra" Then
    sql = sql & " AND  (altas_de_datos.GOC)='Compra' "
Else
    sql = sql & ""
End If

      sql = sql & " AND NOT (ISNULL(GOC,'')='Gasto bancario' AND ISNULL(COMPBTE,'')='Extracto') "
      sql = sql & " AND   FLATO  =  " & Me.lblflato.BorderStyle




If txtdesde.Text <> "" And txthasta <> "" Then
    
    sql = " select * from altas_de_datos where fecha between ' " & Format(txtdesde.Text, "yyyymmdd") & _
          " ' and ' " & Format(txthasta.Text, "yyyymmdd") & "'" & _
          " AND COMPBTE <> 'orden de pago'  " & IIf(cmbTipo.Text = "Provincial", " and provincia='" & cmbPcias.Text & "'", "") & _
            IIf(sql <> "", sql, "") & _
            IIf(Me.cmbcentro1.Text <> "", " and centrocostos1 like'" & Me.cmbcentro1 & "'", "") & _
            IIf(cmborder.Text = "Fecha", " order by fecha,numero", " order by fecha,numero")
    
    rs.Open sql, conn, adLockOptimistic
          
    'IIf(cmbtipocompbte = "Compras", " and goc='" & "compra" & "'", "and goc<>'" & "Compra" & "'") & _


Else
    
    sql = " select * from altas_de_datos where imputacion='" & Trim(txtimputacion.Text) & "'" & _
          " and COMPBTE<>'" & "orden de pago" & "'" & IIf(cmbTipo.Text = "Provincial", " and provincia='" & cmbPcias.Text & "'", "") & _
            IIf(sql <> "", sql, "") & _
            IIf(Me.cmbcentro1.Text <> "", " and centrocostos1 like'" & Me.cmbcentro1 & "'", "") & _
            IIf(cmborder.Text = "Fecha", " order by fecha,numero", " order by id,fecha,numero")
    
    
    rs.Open sql, conn, adLockOptimistic
    
    

End If

If (rs.BOF And rs.EOF) = False Then
    rs.MoveFirst
    Do While Not rs.EOF
        With grdcompras
            .Rows = .Rows + 1
            .TextMatrix(Fila, 1) = rs!Fecha
            .TextMatrix(Fila, 2) = rs!RazonSocial
            .TextMatrix(Fila, 3) = IIf(IsNull(rs!CUIT), "", rs!CUIT)
            .TextMatrix(Fila, 4) = rs!Compbte
            .TextMatrix(Fila, 5) = rs!letra
            .TextMatrix(Fila, 6) = rs!NroSuc & "-" & rs!Numero
            
            
            .TextMatrix(Fila, 19) = IIf(IsNull(rs!Provincia), "nulo", rs!Provincia)
            
            
            
            If rs!Anulado = True Then
                .TextMatrix(Fila, 7) = 0
                .TextMatrix(Fila, 8) = 0
                .TextMatrix(Fila, 9) = 0
                .TextMatrix(Fila, 10) = 0
                .TextMatrix(Fila, 11) = 0
                .TextMatrix(Fila, 12) = 0
                .TextMatrix(Fila, 13) = 0
                .TextMatrix(Fila, 14) = 0
                .TextMatrix(Fila, 15) = 0
                .TextMatrix(Fila, 16) = 0
                .TextMatrix(Fila, 17) = 0
                .TextMatrix(Fila, 18) = 0
            Else
                If rs!Tipo <> 3 Then
                    '.TextMatrix(Fila, 7) = Rs!neto
                    .TextMatrix(Fila, 7) = (rs!neto + rs!NETO4)
                    tneto21 = tneto21 + (rs!neto + rs!NETO4)
                Else
                    .TextMatrix(Fila, 7) = (rs!neto + rs!NETO4) * -1
                    tneto21 = tneto21 - (rs!neto + rs!NETO4)
                End If
                
                .TextMatrix(Fila, 7) = Format(.TextMatrix(Fila, 7), fmtNUMERO)
                
                If rs!Tipo <> 3 Then
                    .TextMatrix(Fila, 8) = rs!neto2
                    tneto105 = tneto105 + rs!neto2
                Else
                    .TextMatrix(Fila, 8) = rs!neto2 * -1
                    tneto105 = tneto105 - rs!neto2
                End If
                .TextMatrix(Fila, 8) = Format(.TextMatrix(Fila, 8), fmtNUMERO)
            
                If rs!Tipo <> 3 Then
                    .TextMatrix(Fila, 9) = rs!neto3
                    tneto27 = tneto27 + rs!neto3
                Else
                    .TextMatrix(Fila, 9) = rs!neto3 * -1
                    tneto27 = tneto27 - rs!neto3
                End If
                .TextMatrix(Fila, 9) = Format(.TextMatrix(Fila, 9), fmtNUMERO)
                
                
                
                If rs!Tipo <> 3 Then
                    .TextMatrix(Fila, 10) = (rs![IVA 21] + rs!iva25)
                    tiva21 = tiva21 + rs![IVA 21] + rs!iva25
                Else
                    .TextMatrix(Fila, 10) = (rs![IVA 21] + rs!iva25) * -1
                    tiva21 = tiva21 - (rs![IVA 21] + rs!iva25)
                End If
                
                .TextMatrix(Fila, 10) = Format(.TextMatrix(Fila, 10), fmtNUMERO)
             
                If rs!Tipo <> 3 Then
                    .TextMatrix(Fila, 11) = rs![iva 105]
                    tiva105 = tiva105 + rs![iva 105]
                Else
                    .TextMatrix(Fila, 11) = rs![iva 105] * -1
                    tiva105 = tiva105 - rs![iva 105]
                End If
                .TextMatrix(Fila, 11) = Format(.TextMatrix(Fila, 11), fmtNUMERO)
                
                If rs!Tipo <> 3 Then
                    .TextMatrix(Fila, 12) = rs!iva27
                    tiva27 = tiva27 + rs!iva27
                Else
                    .TextMatrix(Fila, 12) = rs!iva27 * -1
                    tiva27 = tiva27 - rs!iva27
                End If
                .TextMatrix(Fila, 12) = Format(.TextMatrix(Fila, 12), fmtNUMERO)
                
                If rs!Tipo <> 3 Then
                    .TextMatrix(Fila, 13) = rs!NOGRAVADO
                    tnograv = tnograv + rs!NOGRAVADO
                Else
                    .TextMatrix(Fila, 13) = rs!NOGRAVADO * -1
                    tnograv = tnograv - rs!NOGRAVADO
                End If
                .TextMatrix(Fila, 13) = Format(.TextMatrix(Fila, 13), fmtNUMERO)
                
                If rs!Tipo <> 3 Then
                    .TextMatrix(Fila, 14) = rs!EXENTO
                    texento = texento + rs!EXENTO
                Else
                    .TextMatrix(Fila, 14) = rs!EXENTO * -1
                    texento = texento - rs!EXENTO
                End If
                .TextMatrix(Fila, 14) = Format(.TextMatrix(Fila, 14), fmtNUMERO)
             
                If rs!Tipo <> 3 Then
                    .TextMatrix(Fila, 15) = rs!reteniva
                    treteniva = treteniva + rs!reteniva
                Else
                    .TextMatrix(Fila, 15) = rs!reteniva * -1
                    treteniva = treteniva - rs!reteniva
                End If
                .TextMatrix(Fila, 15) = Format(.TextMatrix(Fila, 15), fmtNUMERO)
                
                If rs!Tipo <> 3 Then
                    .TextMatrix(Fila, 16) = rs!retenibr
                    treteniibb = treteniibb + rs!retenibr
                Else
                    .TextMatrix(Fila, 16) = rs!retenibr * -1
                    treteniibb = treteniibb - rs!retenibr
                End If
                .TextMatrix(Fila, 16) = Format(.TextMatrix(Fila, 16), fmtNUMERO)
                
                
                If rs!Tipo <> 3 Then
                    .TextMatrix(Fila, 17) = rs!RETGANAN
                    tretengan = tretengan + rs!RETGANAN
                Else
                    .TextMatrix(Fila, 17) = rs!RETGANAN * -1
                    tretengan = tretengan - rs!RETGANAN
                End If
                .TextMatrix(Fila, 17) = Format(.TextMatrix(Fila, 17), fmtNUMERO)
                
                
                
                If rs!Tipo <> 3 Then
                    .TextMatrix(Fila, 18) = rs!total
                    ttotal = ttotal + rs!total
                Else
                    .TextMatrix(Fila, 18) = rs!total * -1
                    ttotal = ttotal - rs!total
                End If
                .TextMatrix(Fila, 18) = Format(.TextMatrix(Fila, 18), fmtNUMERO)
                
                
            End If
            
            Fila = Fila + 1
            rs.MoveNext
        End With
    Loop

    lbltotal.Caption = Format(ttotal, fmtNUMERO)
    lblneto21.Caption = Format(tneto21, fmtNUMERO)
    lblneto105.Caption = Format(tneto105, fmtNUMERO)
    lblneto27.Caption = Format(tneto27, fmtNUMERO)
    lbliva21.Caption = Format(tiva21, fmtNUMERO)
    lbliva105.Caption = Format(tiva105, fmtNUMERO)
    lbliva27.Caption = Format(tiva27, fmtNUMERO)
    lblexento.Caption = Format(texento, fmtNUMERO)
    lblng.Caption = Format(tnograv, fmtNUMERO)
    lblretiibb.Caption = Format(treteniibb, fmtNUMERO)
    lblretiva.Caption = Format(treteniva, fmtNUMERO)
    lblretgan.Caption = Format(tretengan, fmtNUMERO)


End If


rs.Close

End Sub

Private Sub cmdimprimir_Click()
If grdcompras.Rows > 1 Then
    Call ImprimirListadoCompras
Else
    MsgBox "Primero debe ingresar los períodos y cargar la grilla", vbInformation, "Aviso"
End If
End Sub

Private Sub cmdsalir_Click()
Unload Me
End Sub

Private Sub IniciarGrilla()
With grdcompras
.Cols = 2
.Rows = 1
.Cols = 20


.ColWidth(0) = 50
.ColWidth(1) = 1000
.ColWidth(2) = 1500
.ColWidth(3) = 1500
.ColWidth(4) = 1500
.ColWidth(5) = 500
.ColWidth(6) = 1500
.ColWidth(7) = 1300
.ColWidth(8) = 1300
.ColWidth(9) = 1300
.ColWidth(10) = 1300
.ColWidth(11) = 1300
.ColWidth(12) = 1300
.ColWidth(13) = 1500
.ColWidth(14) = 1500
.ColWidth(15) = 1500
.ColWidth(16) = 1500
.ColWidth(17) = 1500

.ColWidth(19) = 0




.TextMatrix(0, 1) = "Fecha"
.TextMatrix(0, 2) = "Cliente"
.TextMatrix(0, 3) = "C.U.I.T."
.TextMatrix(0, 4) = "Compbte."
.TextMatrix(0, 5) = "Letra"
.TextMatrix(0, 6) = "Numero"
.TextMatrix(0, 7) = "Neto 21%/2.5%"
.TextMatrix(0, 8) = "Neto 10.5%"
.TextMatrix(0, 9) = "Neto 27%"
.TextMatrix(0, 10) = "I.V.A. 21/2.5"
.TextMatrix(0, 11) = "I.V.A. 10.5"
.TextMatrix(0, 12) = "I.V.A. 27"
.TextMatrix(0, 13) = "No Grav."
.TextMatrix(0, 14) = "Exento"
.TextMatrix(0, 15) = "Reten. Iva"
.TextMatrix(0, 16) = "Reten IIBB"
.TextMatrix(0, 17) = "Reten Gan."
.TextMatrix(0, 18) = "Total"




End With

End Sub





Private Sub Form_Activate()
Call LoadComboPcia
Call LoadComboTipo
Call CentrodeCostos
cmbtipocompbte.AddItem "Gasto"
cmbtipocompbte.AddItem "Compra"
cmbtipocompbte.AddItem "Ambos"
cmbtipocompbte.ListIndex = 0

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
Call IniciarGrilla




cmborder.AddItem "Fecha"
cmborder.AddItem "Ingreso"
cmborder.ListIndex = 0


    Call PieDeFormulario(Me)
End Sub

Private Sub Form_Unload(Cancel As Integer)

    On Error Resume Next
    conn.Close


End Sub

Private Sub lblflato_Click()

If lblflato.BorderStyle = 0 Then
    lblflato.BorderStyle = 1
    Me.BackColor = &H80&
    
Else
    
    Me.BackColor = &H8000000F
    
    lblflato.BorderStyle = 0
End If




End Sub

Private Sub txtDesde_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    txtdesde.Text = Format(Date, "dd/mm/yyyy")
    
Else
    KeyAscii = fmtFecha(txtdesde, KeyAscii)
End If
End Sub

Private Sub txtHasta_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    txthasta.Text = Format(Date, "dd/mm/yyyy")
Else
    KeyAscii = fmtFecha(txthasta, KeyAscii)
End If
End Sub
Private Sub ImprimirListadoCompras()
Dim nLinea As Long
Dim nMax As Long
Dim lHeadPrinted As Boolean
Dim sData As String
Dim nCar As Long
Dim lTrasportado  As Boolean

Dim currTransporte(6) As Double
Dim currTotal(6) As Double

Dim ngravado As Double
Dim Iva As Double
Dim nngravado As Double
Dim riva As Double
Dim riibb As Double
Dim rgan As Double
Dim ttotal As Double

Printer.ScaleMode = vbCentimeters
Printer.Orientation = 2



    currTotal(0) = 0
    currTotal(1) = 0
    currTotal(2) = 0
    currTotal(3) = 0
    currTotal(4) = 0
    currTotal(5) = 0
    currTotal(6) = 0
    
    currTransporte(0) = 0
    currTransporte(1) = 0
    currTransporte(2) = 0
    currTransporte(3) = 0
    currTransporte(4) = 0
    currTransporte(5) = 0
    currTransporte(6) = 0

    lHeadPrinted = False
    nMax = grdcompras.Rows - 1
    nLinea = 1
    While nLinea <= nMax
    ngravado = 0
    Iva = 0
    nngravado = 0
    riva = 0
    riibb = 0
    rgan = 0
    ttotal = 0
        If Not lHeadPrinted Then
            'Inmicializo el trasnporte
            PrintHeadCompras (cmbTipo.ListIndex = 1)
            
            lHeadPrinted = True
            
            If currTransporte(6) > 0 Then
                lTrasportado = True
                Printer.CurrentX = 0
                Printer.Print "Transporte";
                Printer.CurrentX = 13.8 - Printer.TextWidth(currTransporte(0))
                Printer.Print currTransporte(0);
                Printer.CurrentX = 16 - Printer.TextWidth(currTransporte(1))
                Printer.Print currTransporte(1);
                Printer.CurrentX = 18.2 - Printer.TextWidth(currTransporte(2))
                Printer.Print currTransporte(2);
                Printer.CurrentX = 20.4 - Printer.TextWidth(currTransporte(3))
                Printer.Print currTransporte(3);
                Printer.CurrentX = 22.6 - Printer.TextWidth(currTransporte(4))
                Printer.Print currTransporte(4);
                Printer.CurrentX = 24.8 - Printer.TextWidth(currTransporte(5))
                Printer.Print currTransporte(5);
                Printer.CurrentX = 27 - Printer.TextWidth(currTransporte(6))
                Printer.Print currTransporte(6)

            End If
            
        End If
    
        'Imprimo hasta que falten 3 cm del borde de la hoja
        Printer.FontSize = 10
        If CDbl(Printer.CurrentY) < 16 Then
            
            'MsgBox (CDbl(Printer.Height) - CDbl(Printer.CurrentY))
            
            Printer.CurrentX = 0 'fecha
            'Printer.Print Day(grdcompras.TextMatrix(nLinea, 1))
            Printer.Print grdcompras.TextMatrix(nLinea, 1);
            
            Printer.CurrentX = 1.8
            Printer.Print Left(grdcompras.TextMatrix(nLinea, 2), 10);
            
            Printer.CurrentX = 4.3
            Printer.Print grdcompras.TextMatrix(nLinea, 3);
            
            Printer.CurrentX = 6.8
            Printer.Print grdcompras.TextMatrix(nLinea, 4) & " " & grdcompras.TextMatrix(nLinea, 5);
            
            Printer.CurrentX = 8.7
            Printer.Print grdcompras.TextMatrix(nLinea, 6);
            
            ngravado = (CDbl(grdcompras.TextMatrix(nLinea, 7)) + CDbl(grdcompras.TextMatrix(nLinea, 8)) + CDbl(grdcompras.TextMatrix(nLinea, 9)))
            'Printer.CurrentX = 13.8 - Printer.TextWidth(ngravado)                  'grav
            'Printer.Print ngravado;
            aux = Right("00,000.00", Len(Format(ngravado, "#,##0.00")))
            Printer.CurrentX = 12.3 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
            Printer.Print Format(ngravado, "#,##0.00");
            
            nngravado = (CDbl(grdcompras.TextMatrix(nLinea, 13)) + CDbl(grdcompras.TextMatrix(nLinea, 14)))
            aux = Right("00,000.00", Len(Format(nngravado, "#,##0.00")))
            Printer.CurrentX = 14.4 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
            Printer.Print Format(nngravado, "#,##0.00");
            
            
            Iva = (CDbl(grdcompras.TextMatrix(nLinea, 10)) + CDbl(grdcompras.TextMatrix(nLinea, 11)) + CDbl(grdcompras.TextMatrix(nLinea, 12)))
            aux = Right("00,000.00", Len(Format(Iva, "#,##0.00")))
            Printer.CurrentX = 17 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
            Printer.Print Format(Iva, "#,##0.00");

            
            
            
            
            
            riva = grdcompras.TextMatrix(nLinea, 15)
            'Printer.CurrentX = 20.4 - Printer.TextWidth(riva) 'riva
            'Printer.Print riva;    'Format(riva, "#,##0.00");
            
            aux = Right("00,000.00", Len(Format(riva, "#,##0.00")))
            Printer.CurrentX = 19.2 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
            Printer.Print Format(riva, "#,##0.00");
            
            
            
            
            
            riibb = grdcompras.TextMatrix(nLinea, 16)
            'Printer.CurrentX = 22.6 - Printer.TextWidth(riibb) 'riibb
            'Printer.Print riibb;
            
            aux = Right("00,000.00", Len(Format(riibb, "#,##0.00")))
            Printer.CurrentX = 21.2 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
            Printer.Print Format(riibb, "#,##0.00");
            
            
            
            
            
            
            
            
            rgan = grdcompras.TextMatrix(nLinea, 17)
            'Printer.CurrentX = 24.8 - Printer.TextWidth(rgan) 'rgan
            'Printer.Print rgan;
            
            aux = Right("00,000.00", Len(Format(rgan, "#,##0.00")))
            Printer.CurrentX = 23.2 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
            Printer.Print Format(rgan, "#,##0.00");
            
            
            
            
            
            
            
            ttotal = grdcompras.TextMatrix(nLinea, 18)
            aux = Right("00,000.00", Len(Format(ttotal, "#,##0.00")))
            Printer.CurrentX = 26 + Printer.TextWidth("00,000.00") - Printer.TextWidth(aux)
            Printer.Print Format(ttotal, "#,##0.00")
            
            
            
            currTransporte(0) = Format(currTransporte(0) + CDbl(grdcompras.TextMatrix(nLinea, 7)) + CDbl(grdcompras.TextMatrix(nLinea, 8)) + CDbl(grdcompras.TextMatrix(nLinea, 9)), sfmtNUMBER)
            currTransporte(1) = Format(currTransporte(1) + CDbl(grdcompras.TextMatrix(nLinea, 13)) + CDbl(grdcompras.TextMatrix(nLinea, 14)), sfmtNUMBER)
            currTransporte(2) = Format(currTransporte(2) + CDbl(grdcompras.TextMatrix(nLinea, 10)) + CDbl(grdcompras.TextMatrix(nLinea, 11)) + CDbl(grdcompras.TextMatrix(nLinea, 12)), sfmtNUMBER)
            currTransporte(3) = Format(currTransporte(3) + CDbl(grdcompras.TextMatrix(nLinea, 15)), sfmtNUMBER)
            currTransporte(4) = Format(currTransporte(4) + CDbl(grdcompras.TextMatrix(nLinea, 16)), sfmtNUMBER)
            currTransporte(5) = Format(currTransporte(5) + CDbl(grdcompras.TextMatrix(nLinea, 17)), sfmtNUMBER)
            currTransporte(6) = Format(currTransporte(6) + CDbl(grdcompras.TextMatrix(nLinea, 18)), sfmtNUMBER)
            
            nLinea = nLinea + 1
        Else
            'Si sobrepase el limite del pie einferior de la impresion
            'Paso a la siguiente hoja
            
            'TRANSPORTE DE HOJAS
            
            Printer.Print
            Printer.FontBold = True
            Printer.CurrentX = 13.8 - Printer.TextWidth(currTransporte(0))
            Printer.Print currTransporte(0);
            Printer.CurrentX = 16 - Printer.TextWidth(currTransporte(1))
            Printer.Print currTransporte(1);
            Printer.CurrentX = 18.2 - Printer.TextWidth(currTransporte(2))
            Printer.Print currTransporte(2);
            Printer.CurrentX = 20.4 - Printer.TextWidth(currTransporte(3))
            Printer.Print currTransporte(3);
            Printer.CurrentX = 22.6 - Printer.TextWidth(currTransporte(4))
            Printer.Print currTransporte(4);
            Printer.CurrentX = 24.8 - Printer.TextWidth(currTransporte(5))
            Printer.Print currTransporte(5);
            Printer.CurrentX = 27 - Printer.TextWidth(currTransporte(6))
            Printer.Print currTransporte(6)
            Printer.FontBold = False
            
            
            Printer.NewPage
            lHeadPrinted = False
            lTrasportado = False
        End If
        
    Wend
    
    'TOTALES
    Printer.Print
    Printer.FontBold = True
    Printer.CurrentX = 0
    Printer.Print "TOTAL";
    
    Printer.CurrentX = 13.8 - Printer.TextWidth(currTransporte(0))
    Printer.Print currTransporte(0);
    Printer.CurrentX = 16 - Printer.TextWidth(currTransporte(1))
    Printer.Print currTransporte(1);
    Printer.CurrentX = 18.2 - Printer.TextWidth(currTransporte(2))
    Printer.Print currTransporte(2);
    Printer.CurrentX = 20.4 - Printer.TextWidth(currTransporte(3))
    Printer.Print currTransporte(3);
    Printer.CurrentX = 22.6 - Printer.TextWidth(currTransporte(4))
    Printer.Print currTransporte(4);
    Printer.CurrentX = 24.8 - Printer.TextWidth(currTransporte(5))
    Printer.Print currTransporte(5);
    Printer.CurrentX = 27 - Printer.TextWidth(currTransporte(6))
    Printer.Print currTransporte(6)
    
    Printer.FontBold = False
    Printer.EndDoc
    
End Sub

Private Sub PrintHeadCompras(Optional lPorProvincia As Boolean = False)
Dim sTitulo As String
    
    Printer.Orientation = 2
    Printer.PaperSize = vbPRPSA4
    Printer.ScaleMode = vbCentimeters


    
    'Printer.FontName = "Times New Roman"
    'Printer.FontSize = 12
    'Printer.CurrentX = 1
    'Printer.CurrentY = 200
    'Printer.Print "Meditecnica"
    
    Printer.FontName = "Times New Roman"
    Printer.FontSize = 12
    
     sTitulo = IIf(lPorProvincia, _
                    "Listado de IVA Compras por provincia", _
                    "Listado de IVA Compras")
    
    Printer.FontName = "Times New Roman"
    Printer.FontSize = 12
    Printer.FontBold = True
    Printer.CurrentX = 0 '(Printer.Width - Printer.TextWidth(sTitulo)) / 2
    Printer.CurrentY = 1
    Printer.Print sTitulo
    
    Printer.CurrentX = 0
    Printer.Print "Desde: " & txtdesde.Text & " hasta el: " & txthasta.Text;
    
    Printer.CurrentX = 27 - Printer.TextWidth("Pagina Nº: " & Printer.Page)
    Printer.Print "Pagina Nº: " & Printer.Page
    
    

    If lPorProvincia Then
        Printer.FontSize = 12
        Printer.FontBold = False
        Printer.CurrentX = 0
        Printer.Print "Provincia:  " & frmivacompras.cmbPcias.Text
    End If


    'Encabezado del Listado
    Printer.FontBold = True
    Printer.FontName = "Times New Roman"
    
    Printer.FontSize = 10
    Printer.CurrentY = Printer.CurrentY + 0.5
    
    Printer.CurrentX = 0
    Printer.Print "Fecha";

    Printer.CurrentX = 1.8
    Printer.Print "Cliente";

    Printer.CurrentX = 4.3
    Printer.Print "C.U.I.T.";

    Printer.CurrentX = 6.8
    Printer.Print "Cbte";

    Printer.CurrentX = 8.7
    Printer.Print "Nº Compbte.";

    Printer.CurrentX = 13.8 - Printer.TextWidth("Grav")
    Printer.Print "Grav";

    Printer.CurrentX = 16 - Printer.TextWidth("No Grav.")
    Printer.Print "No Grav.";

    Printer.CurrentX = 18.2 - Printer.TextWidth("IVA")
    Printer.Print "IVA";
    
    Printer.CurrentX = 20.4 - Printer.TextWidth("Ret. IVA")
    Printer.Print "Ret. IVA";
    
    Printer.CurrentX = 22.6 - Printer.TextWidth("Ret. IIBB")
    Printer.Print "Ret. IIBB";

    Printer.CurrentX = 24.8 - Printer.TextWidth("Ret. Gan.")
    Printer.Print "Ret. Gan.";

    Printer.CurrentX = 27 - Printer.TextWidth("Total")
    Printer.Print "Total"
    
    Printer.Print
    Printer.FontBold = False
    Printer.FontSize = 10
    
End Sub

Private Sub LoadComboPcia()

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset
Dim sql As String

sql = " SELECT Provincias.Id, Provincias.Descripcion From Provincias ORDER BY Provincias.Descripcion "

rs.Open sql, conn, adOpenDynamic, adLockOptimistic
cmbPcias.Clear

If (rs.BOF And rs.EOF) = False Then
    rs.MoveFirst
    Do While Not rs.EOF
        cmbPcias.AddItem rs!Descripcion
        rs.MoveNext
    Loop
End If

rs.Close


End Sub

Private Sub LoadComboTipo()
    cmbTipo.Clear
    cmbTipo.AddItem "General"
    cmbTipo.AddItem "Provincial"
    cmbTipo.ListIndex = 0
End Sub























Private Function Exportar_Excel(sOutputPath As String, FlexGrid As Object) As Boolean
      
        On Error GoTo Error_Handler
      
        Dim o_Excel     As Object
        Dim o_Libro     As Object
        Dim o_Hoja      As Object
        Dim Fila        As Long
        Dim Columna     As Long
          
        ' -- Crea el objeto Excel, el objeto workBook y el objeto sheet
        Set o_Excel = CreateObject("Excel.Application")
        Set o_Libro = o_Excel.Workbooks.Add
        Set o_Hoja = o_Libro.Worksheets.Add
          
        ' -- Bucle para Exportar los datos
        With FlexGrid
            For Fila = 0 To .Rows - 1
                For Columna = 0 To .Cols - 1
                    'o_Hoja.Cells(Fila + 1, Columna + 1).Value = .TextMatrix(Fila, Columna)
                    If Columna = 1 And Fila >= 1 Then
                        o_Hoja.Cells(Fila + 1, Columna + 1).Value = .TextMatrix(Fila, Columna) & "."
                        'o_Excel.Columns(Columna).Select
                        'o_Excel.Selection.NumberFormat = "DD/MM/AAAA"
                    Else
                        o_Hoja.Cells(Fila + 1, Columna + 1).Value = .TextMatrix(Fila, Columna)
                    End If
                Next Columna
            Next Fila
        End With
        o_Libro.Close True, sOutputPath
        ' -- Cerrar Excel
        o_Excel.Quit
        ' -- Terminar instancias
        Call ReleaseObjects(o_Excel, o_Libro, o_Hoja)
        Exportar_Excel = True
    Exit Function
      
    ' -- Controlador de Errores
Error_Handler:
        ' -- Cierra la hoja y el la aplicación Excel
        If Not o_Libro Is Nothing Then: o_Libro.Close False
        If Not o_Excel Is Nothing Then: o_Excel.Quit
        Call ReleaseObjects(o_Excel, o_Libro, o_Hoja)
        If Err.Number <> 1004 Then MsgBox Err.Description, vbCritical
    End Function











  
    ' -------------------------------------------------------------------
    ' \\ -- Eliminar objetos para liberar recursos
    ' -------------------------------------------------------------------
    Private Sub ReleaseObjects(o_Excel As Object, o_Libro As Object, o_Hoja As Object)
        If Not o_Excel Is Nothing Then Set o_Excel = Nothing
        If Not o_Libro Is Nothing Then Set o_Libro = Nothing
        If Not o_Hoja Is Nothing Then Set o_Hoja = Nothing
    End Sub
    
    












Private Sub lblflato_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)
lblflato.Caption = "*"
End Sub




Private Sub Form_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)
lblflato.Caption = ""
End Sub








