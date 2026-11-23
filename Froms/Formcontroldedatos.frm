VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form Formcontroldedatos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Control de Datos"
   ClientHeight    =   6870
   ClientLeft      =   2970
   ClientTop       =   2820
   ClientWidth     =   13740
   Icon            =   "Formcontroldedatos.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6870
   ScaleWidth      =   13740
   Begin VB.CommandButton btnquit 
      Cancel          =   -1  'True
      Caption         =   "Salir"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   915
      Left            =   11760
      Picture         =   "Formcontroldedatos.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   240
      Width           =   1170
   End
   Begin VB.Frame Frame1 
      Height          =   1455
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   13095
      Begin VB.TextBox txtIDDesde 
         Height          =   285
         Left            =   120
         TabIndex        =   16
         Top             =   480
         Width           =   1275
      End
      Begin VB.TextBox txtIDHasta 
         Height          =   285
         Left            =   1560
         TabIndex        =   15
         Top             =   480
         Width           =   1275
      End
      Begin VB.TextBox txtNroSuc 
         Height          =   285
         Left            =   8040
         TabIndex        =   12
         Top             =   480
         Width           =   1515
      End
      Begin VB.TextBox TextFechaHasta 
         Height          =   285
         Left            =   17160
         TabIndex        =   6
         Top             =   720
         Width           =   1275
      End
      Begin VB.TextBox TextFechaDesde 
         Height          =   285
         Left            =   15720
         TabIndex        =   5
         Top             =   720
         Width           =   1275
      End
      Begin VB.CommandButton btnOk 
         Caption         =   "Buscar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   915
         Left            =   10680
         Picture         =   "Formcontroldedatos.frx":0884
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   240
         Width           =   1035
      End
      Begin VB.ComboBox cmbTipo 
         Height          =   315
         Left            =   4560
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   480
         Width           =   2055
      End
      Begin VB.ComboBox cmbletra 
         Height          =   315
         Left            =   6720
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   480
         Width           =   855
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Pto de Venta"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   8040
         TabIndex        =   13
         Top             =   240
         Width           =   1125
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
         Left            =   1560
         TabIndex        =   9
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
         TabIndex        =   8
         Top             =   240
         Width           =   1455
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo de comprobantes"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   4560
         TabIndex        =   7
         Top             =   240
         Width           =   1905
      End
   End
   Begin VB.PictureBox Picture1 
      Height          =   375
      Left            =   15720
      ScaleHeight     =   315
      ScaleWidth      =   3915
      TabIndex        =   0
      Top             =   3240
      Visible         =   0   'False
      Width           =   3975
   End
   Begin MSFlexGridLib.MSFlexGrid Grid 
      Height          =   4875
      Left            =   0
      TabIndex        =   14
      Top             =   1440
      Width           =   13095
      _ExtentX        =   23098
      _ExtentY        =   8599
      _Version        =   393216
      Rows            =   100
      Cols            =   7
      BackColor       =   16777215
      BackColorBkg    =   16777215
      GridLines       =   0
      MergeCells      =   3
      AllowUserResizing=   1
      FormatString    =   ""
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label lblEstado 
      Alignment       =   1  'Right Justify
      Caption         =   "..."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   16080
      TabIndex        =   11
      Top             =   4320
      Width           =   2295
   End
End
Attribute VB_Name = "Formcontroldedatos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim conn As New ADODB.Connection
Dim i As Integer
Dim Id As Long
Const fmtNro = "####,##0.00"





Private Sub btnOk_Click()

If IsNumeric(txtIDDesde.Text) Or IsNumeric(Me.txtIDHasta.Text) Then

Call IniGrid

Call busfactu

End If


End Sub

Private Sub btnquit_Click()

Unload Me


End Sub

Private Sub Form_Load()


Me.BackColor = &H8000000F
conn.ConnectionString = Connect
conn.Open


Call CenterWin(Me)
Call IniGrid

Call cargocmb


TextFechaDesde.Text = Date
TextFechaHasta.Text = Date




    Call PieDeFormulario(Me)
End Sub

Private Sub Form_Unload(Cancel As Integer)

    On Error Resume Next
    conn.Close




End Sub

Private Sub Grid_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)



With Me.Grid
      
    If .MouseRow <> 0 Then
       Exit Sub
    End If
      
    
    If .MouseCol = 7 Then
        .Col = 7
        .Sort = 5
    End If
    
    
End With




End Sub

Private Sub TextFechaDesde_KeyPress(KeyAscii As Integer)


KeyAscii = fmtFecha(TextFechaDesde, KeyAscii)













End Sub

Private Function cargocmb()

cmbTipo.Clear
cmbTipo.AddItem "FC"
cmbTipo.AddItem "NC"
cmbTipo.AddItem "ND"
cmbTipo.AddItem "PRE"
cmbTipo.AddItem "ID"






Me.cmbletra.Clear
Me.cmbletra.AddItem "A"
Me.cmbletra.AddItem "B"
Me.cmbletra.AddItem "X"





End Function






Private Sub TextFechaHasta_KeyPress(KeyAscii As Integer)

KeyAscii = fmtFecha(TextFechaHasta, KeyAscii)


End Sub









Private Function busfactu()

Dim s As Long
Dim sql As String
Dim PPIDD  As Long



Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset

s = 0
PPIDD = 0




If cmbTipo.Text = "PRE" Then



sql = " SELECT  Ctacte.Fecha, Ctacte.ID , Ctacte.Nrosuc, Ctacte.NroCompbte, Ctacte.flato, Ctacte.Tipo " & _
      " From ctacte " & _
      " WHERE (((Ctacte.NroCompbte) Between   '" & Me.txtIDDesde.Text & "'  And    '" & Me.txtIDHasta.Text & "'  ) AND ((Ctacte.flato)=1) AND ((Ctacte.Tipo)=1)) " & _
      " ORDER BY Ctacte.NroCompbte "



ElseIf cmbTipo.Text = "ID" Then
    
    sql = "  WHERE (((Ctacte.id) Between " & CLng(txtIDDesde.Text) & " AND " & CLng(txtIDHasta.Text) & " ))"

    
    
    sql = " SELECT Ctacte.id, Ctacte.Fecha , Ctacte.Nrosuc, Ctacte.NroCompbte  " & _
      " From ctacte " & _
      IIf(sql <> "", sql, "") & _
      " ORDER BY Ctacte.id "
    
    
    
    
    
Else
    
    
    If Me.cmbletra.Text = "" Then
        MsgBox "Ingrese letra", vbInformation, "Atención"
        Exit Function
    End If
    
    
    If txtNroSuc.Text = "" Then
        MsgBox "Ingrese Pto de venta", vbInformation, "Atención"
        Exit Function
    End If
    
    
    
    
    sql = "  AND  ((IIf([ctacte].[tipo]=1,'FC',IIf([ctacte].[tipo]=2,'ND','NC')))= '" & Me.cmbTipo.Text & "' ) "
    
    
    
    
    
   sql = " SELECT   Ctacte.Fecha, Ctacte.ID, Ctacte.Nrosuc, Ctacte.NroCompbte, Ctacte.flato,  Ctacte.Letra  , IIf([ctacte].[tipo]=1,'FC',IIf([ctacte].[tipo]=2,'ND','NC')) AS FFC   " & _
         " From ctacte " & _
         " WHERE (((Ctacte.Nrosuc)='" & txtNroSuc.Text & "') AND ((Ctacte.NroCompbte) Between   '" & Me.txtIDDesde.Text & "'  And    '" & Me.txtIDHasta.Text & "') AND ((Ctacte.flato)=0) AND ((Ctacte.Letra)= '" & Me.cmbletra.Text & "' ) " & sql & "       ) " & _
         " ORDER BY Ctacte.NroCompbte "

    
    
    
    

End If



'MsgBox sql




rs.Open sql, conn, adOpenStatic, adLockOptimistic


s = 0

If (rs.BOF And rs.EOF) = False Then
    Do While Not rs.EOF
        With Me.Grid
            .Rows = .Rows + 1
            
            .TextMatrix(.Rows - 1, 1) = rs.Fields!Id
            .TextMatrix(.Rows - 1, 2) = rs.Fields!Fecha
            .TextMatrix(.Rows - 1, 3) = s
            .TextMatrix(.Rows - 1, 4) = CLng(.TextMatrix(1, 1)) + s
            .TextMatrix(.Rows - 1, 5) = rs.Fields!NroCompbte
            .TextMatrix(.Rows - 1, 6) = CLng(.TextMatrix(1, 5)) + s
            
            
        End With
        
        s = s + 1
        rs.MoveNext
    Loop



End If


rs.Close

Dim y As Integer

s = 0

For s = 1 To Me.Grid.Rows - 1
    If s <> Me.Grid.Rows - 1 Then
        
        If Me.cmbTipo.Text = "ID" Then
            If CLng(Grid.TextMatrix(s, 1)) = (CLng(Grid.TextMatrix(s + 1, 1)) - 1) Then
            
            Else
                For y = 0 To 7
                    Grid.Row = s + 1
                    Grid.Col = y
                    Grid.CellFontBold = True
                    Grid.CellBackColor = &H8080FF
                    Grid.TextMatrix(s + 1, 7) = "SALTO"
                Next y
            End If
        
        Else
            
            
            
            
            If CLng(Grid.TextMatrix(s, 5)) = (CLng(Grid.TextMatrix(s + 1, 5)) - 1) Then
            
            Else
                For y = 0 To 7
                    Grid.Row = s + 1
                    Grid.Col = y
                    Grid.CellFontBold = True
                    Grid.CellBackColor = &H8080FF
                    Grid.TextMatrix(s + 1, 7) = "SALTO"
                Next y
            End If
            
            
            
            
            
            
            
            
            
        
        End If
        
    End If
Next s




        




End Function



















Private Function IniGrid()

Dim s As Integer


    With Grid
        .Clear
        .Rows = 1
        .Cols = 8
        .ColWidth(0) = 0
        .ColWidth(1) = 1000
        .ColWidth(2) = 1000
        .ColWidth(3) = 1000
        .ColWidth(4) = 1000
        .ColWidth(5) = 1000
        .ColWidth(6) = 1000
        .ColWidth(7) = 2000
        
        .TextMatrix(0, 1) = "Id"
        .TextMatrix(0, 2) = "Fecha"
        .TextMatrix(0, 3) = "Cdor"
        .TextMatrix(0, 4) = "Id+Cdor"
        .TextMatrix(0, 5) = "NroCpt"
        .TextMatrix(0, 6) = "Cpt+Cdor"
        .TextMatrix(0, 7) = "Estado"
          
          
        For s = 0 To 7
            .Row = 0
            .Col = s
            .CellFontBold = True
            .CellBackColor = vbCyan
        Next s
    End With



End Function












Private Sub txtIDDesde_KeyPress(KeyAscii As Integer)

If InStr("0123456789" & Chr(8), Chr(KeyAscii)) = 0 Then KeyAscii = 0



End Sub

Private Sub txtIDDesde_LostFocus()

With txtIDDesde
    .Text = Format(.Text, "00000000")
End With



End Sub

Private Sub txtIDHasta_KeyPress(KeyAscii As Integer)

If InStr("0123456789" & Chr(8), Chr(KeyAscii)) = 0 Then KeyAscii = 0



End Sub

Private Sub txtIDHasta_LostFocus()



With txtIDHasta
    .Text = Format(.Text, "00000000")
End With




End Sub

Private Sub txtNroSuc_KeyPress(KeyAscii As Integer)

If InStr("0123456789" & Chr(8), Chr(KeyAscii)) = 0 Then KeyAscii = 0


End Sub

Private Sub txtNroSuc_LostFocus()


With txtNroSuc
    .Text = Format(.Text, "0000")
End With




End Sub
