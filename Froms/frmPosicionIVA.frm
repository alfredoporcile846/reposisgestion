VERSION 5.00
Begin VB.Form frmPosicionIVA 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "   Resumen de posición de IVA"
   ClientHeight    =   5745
   ClientLeft      =   2475
   ClientTop       =   3180
   ClientWidth     =   9720
   Icon            =   "frmPosicionIVA.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5745
   ScaleWidth      =   9720
   Begin VB.CommandButton BtnImprimir 
      Caption         =   "&Imprimir"
      Height          =   615
      Left            =   2160
      TabIndex        =   24
      Top             =   5040
      Width           =   1095
   End
   Begin VB.CommandButton BtnSalir 
      Caption         =   "&Salir"
      Height          =   615
      Left            =   8520
      TabIndex        =   23
      Top             =   5040
      Width           =   1095
   End
   Begin VB.CommandButton BtnIVAVtas 
      Caption         =   "&IVA Vtas"
      Height          =   615
      Left            =   0
      TabIndex        =   22
      Top             =   5040
      Width           =   1095
   End
   Begin VB.CommandButton BtnIVACompras 
      Caption         =   "&IVA Compras"
      Height          =   615
      Left            =   1080
      TabIndex        =   21
      Top             =   5040
      Width           =   1095
   End
   Begin VB.Frame Frame2 
      Height          =   975
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   9615
      Begin VB.Frame Frame4 
         Caption         =   "Mes de imputación"
         Height          =   735
         Left            =   3000
         TabIndex        =   25
         Top             =   120
         Width           =   4455
         Begin VB.ComboBox cmbtipocompbte 
            Height          =   315
            Left            =   2760
            TabIndex        =   28
            Top             =   360
            Width           =   1455
         End
         Begin VB.TextBox txtimputacion 
            Height          =   285
            Left            =   1080
            MaxLength       =   7
            TabIndex        =   26
            Top             =   360
            Width           =   1095
         End
         Begin VB.Label Label9 
            Caption         =   "Tipo"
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
            Left            =   2760
            TabIndex        =   29
            Top             =   120
            Width           =   735
         End
         Begin VB.Label Label10 
            Caption         =   "Mes/Anio"
            Height          =   255
            Left            =   240
            TabIndex        =   27
            Top             =   360
            Width           =   855
         End
      End
      Begin VB.CommandButton Command1 
         Caption         =   "&Mostrar"
         Height          =   615
         Left            =   8040
         TabIndex        =   5
         Top             =   240
         Width           =   1095
      End
      Begin VB.TextBox TextFechaHasta 
         Height          =   285
         Left            =   1560
         TabIndex        =   4
         Top             =   480
         Width           =   1275
      End
      Begin VB.TextBox TextFechaDesde 
         Height          =   285
         Left            =   120
         TabIndex        =   3
         Top             =   480
         Width           =   1275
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
         Left            =   1620
         TabIndex        =   7
         Top             =   240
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
         Left            =   120
         TabIndex        =   6
         Top             =   240
         Width           =   1455
      End
   End
   Begin VB.Frame Frame1 
      Height          =   4095
      Left            =   0
      TabIndex        =   0
      Top             =   840
      Width           =   9615
      Begin VB.PictureBox Picture1 
         Height          =   2055
         Left            =   600
         ScaleHeight     =   1995
         ScaleWidth      =   8115
         TabIndex        =   9
         Top             =   960
         Width           =   8175
         Begin VB.Label lblIVAComprasPercepcion 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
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
            Height          =   300
            Left            =   5400
            TabIndex        =   20
            Top             =   1560
            Width           =   2655
         End
         Begin VB.Label lblIVACompras25 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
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
            Height          =   300
            Left            =   5400
            TabIndex        =   19
            Top             =   1200
            Width           =   2655
         End
         Begin VB.Label lblIVACompras27 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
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
            Height          =   300
            Left            =   5400
            TabIndex        =   18
            Top             =   840
            Width           =   2655
         End
         Begin VB.Label lblIVACompras105 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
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
            Height          =   300
            Left            =   5400
            TabIndex        =   17
            Top             =   480
            Width           =   2655
         End
         Begin VB.Label lblIVACompras21 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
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
            Height          =   300
            Left            =   5400
            TabIndex        =   16
            Top             =   120
            Width           =   2655
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Percep. IVA"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000C0&
            Height          =   300
            Left            =   3000
            TabIndex        =   15
            Top             =   1560
            Width           =   2200
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "IVA 2.5 %"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000C0&
            Height          =   300
            Left            =   3000
            TabIndex        =   13
            Top             =   1200
            Width           =   2200
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "IVA  27 % "
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000C0&
            Height          =   300
            Left            =   3000
            TabIndex        =   12
            Top             =   840
            Width           =   2200
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "IVA  10.5 %"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000C0&
            Height          =   300
            Left            =   3000
            TabIndex        =   11
            Top             =   480
            Width           =   2200
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "IVA 21%"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000C0&
            Height          =   300
            Left            =   3000
            TabIndex        =   10
            Top             =   120
            Width           =   2200
         End
      End
      Begin VB.Label lbltotal 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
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
         Height          =   375
         Left            =   6360
         TabIndex        =   32
         Top             =   3240
         Width           =   2415
      End
      Begin VB.Label lblsubtotalcompras 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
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
         Height          =   375
         Left            =   3720
         TabIndex        =   31
         Top             =   3240
         Width           =   2415
      End
      Begin VB.Label lblsubtotalvtas 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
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
         Height          =   375
         Left            =   1080
         TabIndex        =   30
         Top             =   3240
         Width           =   2415
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Resumen de IVA compras"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   300
         Left            =   720
         TabIndex        =   14
         Top             =   600
         Width           =   3150
      End
      Begin VB.Label lbltotalIVAVtas 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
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
         Height          =   375
         Left            =   6000
         TabIndex        =   8
         Top             =   240
         Width           =   2655
      End
      Begin VB.Label Label23 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "IVA Ventas"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   300
         Left            =   4440
         TabIndex        =   1
         Top             =   240
         Width           =   1395
      End
   End
End
Attribute VB_Name = "frmPosicionIVA"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim conn As New ADODB.Connection

Const fmtNro = "######0.00"


Dim Y As Double




Private Sub BtnImprimir_Click()


Printer.PaperSize = vbPRPSA4
Printer.ScaleMode = vbCentimeters

Dim aux As String


Call Header

With Printer
    
    .CurrentY = Y
    
    .CurrentY = .CurrentY + 1
    
    .CurrentX = 1
    
    
    .Font.Size = 14
    .FontBold = True
    Printer.Print "IVA Ventas";
    
    
    .CurrentX = 4
    .Font.Size = 14
    .FontBold = True
    Printer.Print "Desde: " & TextFechaDesde.Text & " al " & TextFechaHasta.Text
    
    
    
    
    
    
    
    .Font.Size = 12
    .FontBold = False
    
    aux = Right("000,000.00", Len(Format(lbltotalIVAVtas.Caption, "#,##0.00")))
    Printer.CurrentX = 16 + Printer.TextWidth("000,000.00") - Printer.TextWidth(aux)
    Printer.Print Format(lbltotalIVAVtas.Caption, "#,##0.00")

    
    .CurrentY = .CurrentY + 0.3
    
    Printer.Line (0, .CurrentY)-(.ScaleWidth, .CurrentY)
    
    
    .CurrentY = .CurrentY + 0.3
    
    
    
    
    
    .Font.Size = 13
    .FontBold = True
    .CurrentX = 1
    Printer.Print "IVA Compras";
    
    
    .CurrentX = 4.5
    Printer.Print "Conceptos de " & IIf(Me.cmbtipocompbte.Text = "Ambos", " compras y gastos ", cmbtipocompbte.Text) & " al " & txtimputacion.Text
    
    
    
    'cmbtipocompbte.AddItem "Ambos"
    'cmbtipocompbte.AddItem "Gasto"
    'cmbtipocompbte.AddItem "Compra"
    'cmbtipocompbte.ListIndex = 0


    
    .CurrentY = .CurrentY + 0.5
    
    
    
    
    .Font.Size = 12
    .FontBold = False
    
    
    .CurrentX = 9
    Printer.Print "IVA 21%";
    aux = Right("000,000.00", Len(Format(Me.lblIVACompras21.Caption, "#,##0.00")))
    Printer.CurrentX = 16 + Printer.TextWidth("000,000.00") - Printer.TextWidth(aux)
    Printer.Print Format(lblIVACompras21.Caption, "#,##0.00")
    
    
    .CurrentX = 9
    Printer.Print "IVA 10.5%";
    aux = Right("000,000.00", Len(Format(Me.lblIVACompras105.Caption, "#,##0.00")))
    Printer.CurrentX = 16 + Printer.TextWidth("000,000.00") - Printer.TextWidth(aux)
    Printer.Print Format(lblIVACompras105.Caption, "#,##0.00")
    
    
    
    .CurrentX = 9
    Printer.Print "IVA 27%";
    aux = Right("000,000.00", Len(Format(Me.lblIVACompras27.Caption, "#,##0.00")))
    Printer.CurrentX = 16 + Printer.TextWidth("000,000.00") - Printer.TextWidth(aux)
    Printer.Print Format(lblIVACompras27.Caption, "#,##0.00")
    
    
    .CurrentX = 9
    Printer.Print "IVA 2.5%";
    aux = Right("000,000.00", Len(Format(Me.lblIVACompras25.Caption, "#,##0.00")))
    Printer.CurrentX = 16 + Printer.TextWidth("000,000.00") - Printer.TextWidth(aux)
    Printer.Print Format(lblIVACompras25.Caption, "#,##0.00")
    
    
    .CurrentX = 9
    Printer.Print "Percepción IVA";
    aux = Right("000,000.00", Len(Format(Me.lblIVAComprasPercepcion.Caption, "#,##0.00")))
    Printer.CurrentX = 16 + Printer.TextWidth("000,000.00") - Printer.TextWidth(aux)
    Printer.Print Format(lblIVAComprasPercepcion.Caption, "#,##0.00")
    
    
    
    .CurrentY = .CurrentY + 0.3
    
    
    
    Printer.Line (15, .CurrentY)-(.ScaleWidth, .CurrentY)
    
    
    .CurrentY = .CurrentY + 0.3
    
    
    
    
    
    
    .CurrentX = 9
    Printer.Print "Sub total IVA Compras";
    aux = Right("000,000.00", Len(Format(lblsubtotalcompras.Caption, "#,##0.00")))
    Printer.CurrentX = 16 + Printer.TextWidth("000,000.00") - Printer.TextWidth(aux)
    Printer.Print Format(lblsubtotalcompras.Caption, "#,##0.00")
    
    
    
    
    
    .CurrentY = .CurrentY + 0.3
    
    Printer.Line (15, .CurrentY)-(.ScaleWidth, .CurrentY)
    
    
    .CurrentY = .CurrentY + 0.3
    
    
    
    
    
    
    
    
    
    
    
    
    
    
    .CurrentX = 9
    Printer.Print "Total";
    aux = Right("000,000.00", Len(Format(Me.lbltotal.Caption, "#,##0.00")))
    Printer.CurrentX = 16 + Printer.TextWidth("000,000.00") - Printer.TextWidth(aux)
    Printer.Print Format(Me.lbltotal.Caption, "#,##0.00")
    
    
    
    
    
    .CurrentY = .CurrentY + 0.3
    
    Printer.Line (15, .CurrentY)-(.ScaleWidth, .CurrentY)
    
    
    .CurrentY = .CurrentY + 0.3
    
    
    
    
    
    
    
    
    
    
    
    
    
    
    
    
    
    


    .EndDoc
End With

End Sub

Private Sub BtnIVACompras_Click()


frmivacompras.Show vbModal



End Sub

Private Sub BtnIVAVtas_Click()

frmlistivaventas.Show vbModal




End Sub

Private Sub btnSalir_Click()

Unload Me

End Sub

Private Sub Command1_Click()





If IsDate(TextFechaDesde.Text) And IsDate(TextFechaHasta.Text) Then
    Call calculoIVAVtas
End If


If Me.txtimputacion.Text <> "" Then
    Call calculoCompras
End If



lbltotal.Caption = Format(CDbl(lblsubtotalvtas.Caption) - CDbl(Me.lblsubtotalcompras.Caption), fmtIMPORTE2)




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


cmbtipocompbte.AddItem "Ambos"
cmbtipocompbte.AddItem "Gasto"
cmbtipocompbte.AddItem "Compra"
cmbtipocompbte.ListIndex = 0





    Call PieDeFormulario(Me)
End Sub

Private Sub Form_Unload(Cancel As Integer)
    On Error Resume Next
    conn.Close
End Sub












Private Sub calculoIVAVtas()

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset
Dim sql As String

'sql = " SELECT Ctacte.Anulado, Ctacte.flato, Sum(Ctacte.Neto) AS SumaDeNeto, Sum(Ctacte.IVA21) AS SumaDeIVA21 " & _
        " From Ctacte " & _
        " WHERE (((Ctacte.Fecha) Between #" & Format(TextFechaDesde.Text, "mm/dd/yyyy") & "#" & " and # " & Format(TextFechaHasta.Text, "mm/dd/yyyy") & "# )  AND ((Ctacte.Tipo)=1 Or (Ctacte.Tipo)=2)) " & _
        " GROUP BY Ctacte.Anulado, Ctacte.flato " & _
        " HAVING (((Ctacte.Anulado)=False) AND ((Ctacte.flato)=0)) "
    
    
    
    
'sql = " SELECT Ctacte.Anulado, Ctacte.flato, Sum(Ctacte.Neto) AS SumaDeNeto, Sum(Ctacte.IVA21) AS SumaDeIVA21, Sum(IIf([ctacte].[tipo]=3,[IVA21]*-1,[IVA21])) AS IVAT, Ctacte.Autorizado " & _
        " From Ctacte " & _
        " WHERE (((Ctacte.Tipo)=1 Or (Ctacte.Tipo)=2 Or (Ctacte.Tipo)=3) AND ((Ctacte.Fecha) Between   #" & Format(TextFechaDesde.Text, "mm/dd/yyyy") & "#" & " and # " & Format(TextFechaHasta.Text, "mm/dd/yyyy") & "# )) " & _
        " GROUP BY Ctacte.Anulado, Ctacte.flato, Ctacte.Autorizado " & _
        " HAVING (((Ctacte.Anulado)=False) AND ((Ctacte.flato)=0) AND ((Ctacte.Autorizado)=True)) "
    
    
    
'sql = " SELECT Sum(IIf([letra]='B',IIf([ctacte].[tipo]=3,((([ctacte].[neto])-([ctacte].[neto]/1.21))*-1),([ctacte].[neto])-([ctacte].[neto]/1.21)),IIf([ctacte].[tipo]=3,([ctacte].[IVA21]*-1),[ctacte].[IVA21]))+[ctacte].[IVA10,5]) AS IVAAB " & _
      " From ctacte " & _
      " WHERE (((Ctacte.Anulado)=False) AND ((Ctacte.flato)=0) AND ((Ctacte.Autorizado)=True) AND ((Ctacte.Fecha) Between #" & Format(TextFechaDesde.Text, "mm/dd/yyyy") & "#" & " and # " & Format(TextFechaHasta.Text, "mm/dd/yyyy") & "#   ) AND ((Ctacte.Tipo)=1 Or (Ctacte.Tipo)=2 Or (Ctacte.Tipo)=3))"





sql = "SELECT SUM(CASE WHEN letra='B' THEN " & _
      "CASE WHEN tipo=3 THEN CASE WHEN IVA105>0 THEN ((neto-(neto/1.105))*-1) ELSE ((neto-(neto/1.21))*-1) END " & _
      "ELSE CASE WHEN IVA105>0 THEN (neto-(neto/1.105)) ELSE (neto-(neto/1.21)) END END " & _
      "ELSE CASE WHEN tipo=3 THEN (IVA21*-1) ELSE IVA21 END END) AS IVAAB " & _
      "FROM Ctacte WHERE Anulado=0 AND flato=0 AND Autorizado=1 " & _
      "AND Fecha BETWEEN '" & Format(TextFechaDesde.Text, "yyyyMMdd") & "' " & _
      "AND '" & Format(TextFechaHasta.Text, "yyyyMMdd") & "' " & _
      "AND tipo IN (1,2,3)"


    rs.Open sql, conn, adOpenDynamic, adLockOptimistic
    If (rs.BOF And rs.EOF) = False Then
        Me.lbltotalIVAVtas.Caption = Format(rs.Fields!IVAAB, fmtIMPORTE2)
    End If
    rs.Close

    
    
    
    lblsubtotalvtas.Caption = lbltotalIVAVtas.Caption
    
    
    

End Sub






Private Sub TextFechaDesde_KeyPress(KeyAscii As Integer)
    KeyAscii = fmtFecha(TextFechaDesde, KeyAscii)
End Sub

Private Sub TextFechaHasta_KeyPress(KeyAscii As Integer)
    KeyAscii = fmtFecha(TextFechaHasta, KeyAscii)
End Sub










Private Sub calculoCompras()

    Dim rs As New ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim sql As String
    
    Dim iva21v As Double
    Dim iva105v As Double
    Dim iva27v As Double
    Dim iva25v As Double
    Dim RetIVA As Double
    
    iva21v = 0
    iva105v = 0
    iva27v = 0
    iva25v = 0
    RetIVA = 0
    

    
    
    sql = ""
    
    If cmbtipocompbte.Text = "Gasto" Then
        sql = sql & " AND ((altas_de_datos.GOC)='Gasto bancario' Or (altas_de_datos.GOC)='Gasto') "
    ElseIf cmbtipocompbte.Text = "Compra" Then
        sql = sql & " AND  (altas_de_datos.GOC)='Compra' "
    Else
        sql = sql & ""
    End If

    
    
    sql = " SELECT altas_de_datos.Imputacion, altas_de_datos.COMPBTE, altas_de_datos.IVA21, altas_de_datos.IVA105, altas_de_datos.Iva27, altas_de_datos.RETENIVA " & _
          " ,altas_de_datos.TIPO, altas_de_datos.GOC, altas_de_datos.Anulado, altas_de_datos.FLATO, altas_de_datos.Iva25 " & _
          " From altas_de_datos " & _
          " WHERE (((altas_de_datos.Imputacion)= '" & Me.txtimputacion.Text & "'  ) AND ((altas_de_datos.COMPBTE)<>'orden de pago') AND ((altas_de_datos.Anulado)= 0  ) AND ((altas_de_datos.FLATO)=0)) " & _
           IIf(sql <> "", sql, "")

    
    
    
    rs.Open sql, conn, adOpenDynamic, adLockOptimistic
    If (rs.BOF And rs.EOF) = False Then
        rs.MoveFirst
        Do While Not rs.EOF
            If rs.Fields!tipo = 3 Then
                
                iva21v = iva21v + (rs.Fields("IVA 21").Value * -1)
                iva105v = iva105v + (rs.Fields("IVA 105").Value * -1)
                iva27v = iva27v + (rs.Fields("Iva27").Value * -1)
                iva25v = iva25v + (rs.Fields("Iva25").Value * -1)
                RetIVA = RetIVA + (rs.Fields("RETENIVA").Value * -1)
    
            Else
                
                iva21v = iva21v + rs.Fields("IVA 21").Value
                iva105v = iva105v + rs.Fields("IVA 105").Value
                iva27v = iva27v + rs.Fields("Iva27").Value
                iva25v = iva25v + rs.Fields("Iva25").Value
                RetIVA = RetIVA + rs.Fields("RETENIVA").Value
            
            
            End If
            rs.MoveNext
        Loop
    End If
    rs.Close

    
    lblIVACompras21.Caption = Format(iva21v, fmtIMPORTE2)
    lblIVACompras105.Caption = Format(iva105v, fmtIMPORTE2)
    lblIVACompras27.Caption = Format(iva27v, fmtIMPORTE2)
    lblIVACompras25.Caption = Format(iva25v, fmtIMPORTE2)
    lblIVAComprasPercepcion.Caption = Format(RetIVA, fmtIMPORTE2)
    
    
    lblsubtotalcompras.Caption = CDbl(lblIVACompras21.Caption) + CDbl(Me.lblIVACompras105.Caption) + CDbl(Me.lblIVACompras27.Caption) + CDbl(Me.lblIVACompras25.Caption) + CDbl(Me.lblIVAComprasPercepcion.Caption)
    
    lblsubtotalcompras.Caption = Format(lblsubtotalcompras.Caption, fmtIMPORTE2)
    
    
    
    
    
    

End Sub











Private Sub Header()



Y = 0
With Printer
    'encabezado
    
    
    Printer.PaperSize = vbPRPSA4
    Printer.ScaleMode = vbCentimeters

    .FontBold = True
    .CurrentX = 17.5
    .CurrentY = 1
    .Font.Size = 8
    Printer.Print "Página: " & Printer.Page
    
    
    .Font.Size = 14
    .CurrentX = 0.5
    .CurrentY = .CurrentY + 1
    .FontBold = True
    Printer.Print "Posicion de IVA"
    
    .CurrentY = .CurrentY + 0.1
    
    
    Printer.Line (0, .CurrentY)-(.ScaleWidth, .CurrentY)
    
    .CurrentY = .CurrentY + 0.3
    
    
    Y = .CurrentY


End With

End Sub



