VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form FormREMITOSXCLIENTES 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Remitos Pendientes por Cliente"
   ClientHeight    =   6555
   ClientLeft      =   990
   ClientTop       =   2070
   ClientWidth     =   10995
   Icon            =   "FormREMITOSXCLIENTES.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6555
   ScaleWidth      =   10995
   Begin VB.Frame Frame1 
      Height          =   6015
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   10935
      Begin VB.CommandButton btnsalir 
         Caption         =   "&Salir"
         Height          =   495
         Left            =   9600
         TabIndex        =   4
         Top             =   840
         Width           =   1215
      End
      Begin VB.CommandButton Btnconfirmar 
         Caption         =   "&Confirmar"
         Height          =   495
         Left            =   9600
         TabIndex        =   3
         Top             =   240
         Width           =   1215
      End
      Begin MSComctlLib.ListView ListView1 
         Height          =   1695
         Left            =   0
         TabIndex        =   1
         Top             =   120
         Width           =   3135
         _ExtentX        =   5530
         _ExtentY        =   2990
         View            =   3
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         Checkboxes      =   -1  'True
         _Version        =   393217
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         BorderStyle     =   1
         Appearance      =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         NumItems        =   0
      End
      Begin MSFlexGridLib.MSFlexGrid gridDetalle 
         Height          =   3975
         Left            =   0
         TabIndex        =   2
         Top             =   1800
         Width           =   10935
         _ExtentX        =   19288
         _ExtentY        =   7011
         _Version        =   393216
         Rows            =   37
         Cols            =   25
         FixedCols       =   2
         RowHeightMin    =   315
         Appearance      =   0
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
   End
End
Attribute VB_Name = "FormREMITOSXCLIENTES"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Dim Conn As New ADODB.Connection
Const fmtNro = "######0.00"



Private Sub Btnconfirmar_Click()

Call Cargogrild
Call FormFac.remitosdefac
Call FormFac.SumarTotales


Unload Me


End Sub

Private Sub btnSalir_Click()
Unload Me
End Sub

Private Sub Form_Load()

Call CenterWin(Me)

If Principal.lblflato.BorderStyle = 0 Then
    
    Me.BackColor = &H8000000F
    
    Conn.ConnectionString = Connect
Else
    Me.BackColor = &H80&
    
    Conn.ConnectionString = ConnectPRUEBA
End If

Conn.Open

'Set rsComp = New ADODB.Recordset

'STSQL = " SELECT Nrofact.Tipo, Nrofact.Sucursal, Nrofact.Compbte, Nrofact.NroFact, Nrofact.Flato " & _
        " From Nrofact Where  Nrofact.Flato  = 0  ORDER BY Nrofact.Compbte "

'rsComp.Open STSQL, Conn, adOpenDynamic, adLockOptimistic

'Call LimpioPantalla
'Call EnableEdit(False)

Call InitGrid

Call configgrid
Call cargotransporte






    Call PieDeFormulario(Me)
End Sub




Private Sub configgrid()

With ListView1
        ' El tipo de Listview que queremos es del tipo "reporte"
        .View = lvwReport
        
        ' Que muestre las líneas de separación entre datos
        .Gridlines = True
        
        ' Que no se puedan modificar los datos del listview
        .LabelEdit = lvwManual
        
        ' Añadimos las cabeceras
        
        
        .CheckBoxes = True
        
        .ColumnHeaders.Add , , "", 300
        .ColumnHeaders.Add , , "REMITOS", 2500, lvwColumnLeft
        .ColumnHeaders.Add , , "ID", 0
        
        '.ColumnHeaders.Add , , "Descripcion", 3800, lvwColumnLeft
    End With

End Sub






Private Function cargotransporte()

Dim comp As String

Dim sql As String
Dim Rs As New ADODB.Recordset
Set Rs = New ADODB.Recordset

sql = " SELECT Artxfact.IDCompbte, Artxfact.NroCompbte, FactXRem.Idart, Sum(FactXRem.CantS) AS SumaDeCantS, Artxfact.CodigoArt, Artxfact.Descripcion, FactXRem.IdCli, Artxfact.PU, Artxfact.Lote, Artxfact.Partida, Artxfact.UnidadVta, Artxfact.Bonif, Artxfact.IVA " & _
      " FROM FactXRem INNER JOIN Artxfact ON FactXRem.Idart = Artxfact.Idart " & _
      " Where (((ArtXFact.Tipo) = 5)) " & _
      " GROUP BY Artxfact.IDCompbte, Artxfact.NroCompbte, FactXRem.Idart, Artxfact.CodigoArt, Artxfact.Descripcion, FactXRem.IdCli, Artxfact.PU, Artxfact.Lote, Artxfact.Partida, Artxfact.UnidadVta, Artxfact.Bonif, Artxfact.IVA " & _
      " Having (((Sum(FactXRem.CantS)) > 0) And ((FactXRem.IdCli)  = " & idclientefc & "   )) " & _
      " ORDER BY Artxfact.IDCompbte, Artxfact.Descripcion "



Rs.Open sql, Conn, adLockOptimistic

If (Rs.EOF And Rs.BOF) = False Then
    Rs.MoveFirst
    Do While Not Rs.EOF
        If Not comp = Rs.Fields!NroCompbte Then
            With Me.ListView1.ListItems.Add(, , "")
                .SubItems(1) = Rs.Fields("NroCompbte").Value
                .SubItems(2) = Rs.Fields("IDCompbte").Value
                'ListView1.ListItems.Item(1).Selected = False
            End With
        End If
        
        If Not Rs.EOF Then
            comp = Rs.Fields!NroCompbte
        End If
        
        Rs.MoveNext
    Loop
End If

Rs.Close


End Function



Private Sub Form_Unload(Cancel As Integer)
    On Error Resume Next
    Conn.Close
End Sub












Private Sub InitGridoldddd()
    Dim nDesp As Long
    Dim s As Integer
    
    With gridDetalle
        .Clear
        .Cols = 14
        .Rows = 30
        .Font.Size = 8
        
        .TextMatrix(0, 0) = ""
        .TextMatrix(0, 1) = "Fila"
        .TextMatrix(0, 2) = "Código"
        .TextMatrix(0, 3) = "Descripción"
        .TextMatrix(0, 4) = "Cant"
        .TextMatrix(0, 5) = "P. Unit"
        .TextMatrix(0, 6) = "Bonif"
        .TextMatrix(0, 7) = "IVA"
        .TextMatrix(0, 8) = "Importe"
        .TextMatrix(0, 9) = "Bultos"
        .TextMatrix(0, 10) = "Lote"
        .TextMatrix(0, 11) = "Partida"
        .TextMatrix(0, 12) = "UnidadVTA"
        .TextMatrix(0, 13) = "" ' idremito pendiente
        
        
        
        
        
        .ColWidth(0) = 0
        .ColWidth(1) = 400
        .ColWidth(2) = 1000
        .ColWidth(3) = 4000
        .ColWidth(4) = 600
        .ColWidth(5) = 1000
        .ColWidth(6) = 600
        .ColWidth(7) = 600
        .ColWidth(8) = 1000
        .ColWidth(9) = 0
        .ColWidth(10) = 1000
        .ColWidth(11) = 1000
        .ColWidth(12) = 1500
        .ColWidth(13) = 0
        
        
        .ColAlignment(1) = 1
        .ColAlignment(2) = 1
        .ColAlignment(3) = 1
        .ColAlignment(4) = 7
        .ColAlignment(5) = 7
        .ColAlignment(6) = 7
        .ColAlignment(7) = 7
        .ColAlignment(8) = 7
        .ColAlignment(9) = 7
        .ColAlignment(10) = 1
        .ColAlignment(11) = 1
        .ColAlignment(12) = 1
        
        
        
        For s = 0 To 13
            .Row = 0
            .Col = s
            .CellFontBold = True
            .CellBackColor = vbCyan
        Next s

        
    
    
    
    End With
End Sub











Private Sub cargadatos()

Dim i As Integer
Dim a As Integer
Dim tItem As ListItem

Dim sql As String
Dim Rs As New ADODB.Recordset
Set Rs = New ADODB.Recordset

Dim ix As Integer


MousePointer = vbHourglass
Call InitGrid
For i = 1 To Me.ListView1.ListItems.Count
    If Me.ListView1.ListItems.Item(i).Checked = True Then
        'Agrego los datos en el otro formulario
        ListView1.ListItems.Item(i).Selected = True
        Set tItem = ListView1.SelectedItem
        'MsgBox ListView1.SelectedItem.SubItems(2)
        
        'sql = " SELECT Artxfact.IDCompbte, Artxfact.NroCompbte, FactXRem.Idart, Sum(FactXRem.CantS) AS SumaDeCantS, Artxfact.CodigoArt, Artxfact.Descripcion, FactXRem.IdCli, Artxfact.PU, Artxfact.Lote, Artxfact.Partida, Artxfact.UnidadVta, Artxfact.Bonif, Artxfact.IVA " & _
              " FROM FactXRem INNER JOIN Artxfact ON FactXRem.Idart = Artxfact.Idart " & _
              " Where (((ArtXFact.Tipo) = 5)) " & _
              " GROUP BY Artxfact.IDCompbte, Artxfact.NroCompbte, FactXRem.Idart, Artxfact.CodigoArt, Artxfact.Descripcion, FactXRem.IdCli, Artxfact.PU, Artxfact.Lote, Artxfact.Partida, Artxfact.UnidadVta, Artxfact.Bonif, Artxfact.IVA " & _
              " Having (((ArtXFact.IDCompbte)= " & CDbl(ListView1.SelectedItem.SubItems(2)) & ") And ((Sum(FactXRem.CantS)) > 0) And ((FactXRem.IdCli)   = " & idclientefc & " )) " & _
              " ORDER BY Artxfact.IDCompbte, Artxfact.Descripcion "

        
        
        
        
        sql = " SELECT Artxfact.IDCompbte, Artxfact.NroCompbte, FactXRem.Idart, Sum(FactXRem.CantS) AS SumaDeCantS, Artxfact.CodigoArt, Artxfact.Descripcion, FactXRem.IdCli, Artxfact.PU, Artxfact.Lote, Artxfact.Partida, Artxfact.UnidadVta, Artxfact.Bonif, Artxfact.IVA, Artxfact.Tipo " & _
              " FROM FactXRem INNER JOIN Artxfact ON (FactXRem.Idrem = Artxfact.IDCompbte) AND (FactXRem.Idart = Artxfact.Idart) " & _
              " GROUP BY Artxfact.IDCompbte, Artxfact.NroCompbte, FactXRem.Idart, Artxfact.CodigoArt, Artxfact.Descripcion, FactXRem.IdCli, Artxfact.PU, Artxfact.Lote, Artxfact.Partida, Artxfact.UnidadVta, Artxfact.Bonif, Artxfact.IVA, Artxfact.Tipo " & _
              " Having (((ArtXFact.IDCompbte)  = " & CDbl(ListView1.SelectedItem.SubItems(2)) & "    ) And ((Sum(FactXRem.CantS)) > 0) And ((FactXRem.IdCli)= " & idclientefc & ") And ((ArtXFact.Tipo) = 1 Or (ArtXFact.Tipo) = 5)) " & _
              " ORDER BY Artxfact.IDCompbte, Artxfact.Descripcion "

        Rs.Open sql, Conn, adLockOptimistic
        
        If (Rs.EOF And Rs.BOF) = False Then
            Rs.MoveFirst
            Do While Not Rs.EOF
                ix = ix + 1
                gridDetalle.TextMatrix(ix, 0) = IIf(IsNull(Rs!Idart) = False, Rs!Idart, 0)
                gridDetalle.TextMatrix(ix, 1) = ix
                gridDetalle.TextMatrix(ix, 2) = Rs!codigoart
                gridDetalle.TextMatrix(ix, 3) = Rs!Descripcion
                
                
                
                gridDetalle.TextMatrix(ix, 4) = 0
                
                gridDetalle.TextMatrix(ix, 5) = Rs!SumaDeCantS
                
                If FormFac.ComboIva.Text = "1 - Inscripto" Then
                    Dim aa As String
                    aa = "1." & Rs.Fields!Iva
                    gridDetalle.TextMatrix(ix, 7) = (Rs!PU / CDbl(aa))
                    gridDetalle.TextMatrix(ix, 7) = Format(gridDetalle.TextMatrix(ix, 7), fmtNro)
                Else
                    gridDetalle.TextMatrix(ix, 7) = Rs!PU
                    gridDetalle.TextMatrix(ix, 7) = Format(gridDetalle.TextMatrix(ix, 7), fmtNro)
                End If
                
                Dim tt As Double
                
                gridDetalle.TextMatrix(ix, 8) = Rs!bonif
                gridDetalle.TextMatrix(ix, 8) = Format(gridDetalle.TextMatrix(ix, 8), fmtNro)
                
                gridDetalle.TextMatrix(ix, 9) = Rs!Iva
                
                tt = CDbl(gridDetalle.TextMatrix(ix, 7)) - ((CDbl(gridDetalle.TextMatrix(ix, 7)) * CDbl(gridDetalle.TextMatrix(ix, 8))) / 100)
                
                gridDetalle.TextMatrix(ix, 10) = (tt * Rs.Fields!SumaDeCantS)
                gridDetalle.TextMatrix(ix, 10) = Format(gridDetalle.TextMatrix(ix, 10), fmtNro)
                'gridDetalle.TextMatrix(ix, 11) = IIf(IsNull(rs.Fields("Bultos").Value) = False, rs.Fields("Bultos").Value, "")
                
                gridDetalle.TextMatrix(ix, 12) = IIf(IsNull(Rs.Fields("Lote").Value) = False, Rs.Fields("Lote").Value, "")
                gridDetalle.TextMatrix(ix, 13) = IIf(IsNull(Rs.Fields("Partida").Value) = False, Rs.Fields("Partida").Value, "")
                gridDetalle.TextMatrix(ix, 14) = IIf(IsNull(Rs.Fields("UnidadVta").Value) = False, Rs.Fields("UnidadVta").Value, "")
                gridDetalle.TextMatrix(ix, 15) = Rs.Fields("IDCompbte").Value
                
                
                Rs.MoveNext
            Loop
        End If
        Rs.Close
    End If
Next i
MousePointer = vbNormal

End Sub











Private Sub ListView1_Click()

Call cargadatos

End Sub















Private Sub Cargogrild()
Dim i As Integer


For i = 1 To Me.gridDetalle.Rows - 1
    If Not Me.gridDetalle.TextMatrix(i, 2) = "" Then
        With FormFac
            .gridDetalle.TextMatrix(i, 0) = gridDetalle.TextMatrix(i, 0)
            .gridDetalle.TextMatrix(i, 1) = i
            .gridDetalle.TextMatrix(i, 2) = gridDetalle.TextMatrix(i, 2)
            .gridDetalle.TextMatrix(i, 3) = gridDetalle.TextMatrix(i, 3)
            .gridDetalle.TextMatrix(i, 4) = gridDetalle.TextMatrix(i, 4)
            .gridDetalle.TextMatrix(i, 5) = gridDetalle.TextMatrix(i, 5)
            .gridDetalle.TextMatrix(i, 6) = gridDetalle.TextMatrix(i, 6)
            .gridDetalle.TextMatrix(i, 7) = gridDetalle.TextMatrix(i, 7)
            .gridDetalle.TextMatrix(i, 8) = gridDetalle.TextMatrix(i, 8)
            .gridDetalle.TextMatrix(i, 9) = gridDetalle.TextMatrix(i, 9)
            .gridDetalle.TextMatrix(i, 10) = gridDetalle.TextMatrix(i, 10)
            .gridDetalle.TextMatrix(i, 11) = gridDetalle.TextMatrix(i, 11)
            .gridDetalle.TextMatrix(i, 12) = gridDetalle.TextMatrix(i, 12)
            .gridDetalle.TextMatrix(i, 13) = gridDetalle.TextMatrix(i, 13)
            .gridDetalle.TextMatrix(i, 14) = gridDetalle.TextMatrix(i, 14)
            .gridDetalle.TextMatrix(i, 15) = gridDetalle.TextMatrix(i, 15)
            .gridDetalle.TextMatrix(i, 16) = gridDetalle.TextMatrix(i, 16)
            .gridDetalle.TextMatrix(i, 17) = gridDetalle.TextMatrix(i, 17)
            
        End With
    End If
Next i


End Sub






Private Sub InitGrid()
    Dim nDesp As Long
    Dim s As Integer
    
    With gridDetalle
        .Clear
        .Cols = 18
        .Rows = 30
        .Font.Size = 8
        
        .TextMatrix(0, 0) = ""
        .TextMatrix(0, 1) = "Fila"
        .TextMatrix(0, 2) = "Código"
        .TextMatrix(0, 3) = "Descripción"
        
        
        .TextMatrix(0, 4) = "Unid."

        
        .TextMatrix(0, 5) = "Cant"
        
        .TextMatrix(0, 6) = "*?"
        
        .TextMatrix(0, 7) = "P. Unit"
        .TextMatrix(0, 8) = "Bonif"
        .TextMatrix(0, 9) = "IVA"
        .TextMatrix(0, 10) = "Importe"
        
        .TextMatrix(0, 11) = "Bultos"
        .TextMatrix(0, 12) = "Lote"
        .TextMatrix(0, 13) = "Partida"
        .TextMatrix(0, 14) = "UnidadVTA"
        .TextMatrix(0, 15) = "" ' idremito pendiente
        .TextMatrix(0, 16) = "" ' impuestocaperco
        .TextMatrix(0, 17) = "" ' pesoprod
        
        .ColWidth(0) = 0
        .ColWidth(1) = 400
        .ColWidth(2) = 800
        .ColWidth(3) = 3800
        .ColWidth(4) = 0
        .ColWidth(5) = 600
        .ColWidth(6) = 0
        
        .ColWidth(7) = 1000
        .ColWidth(8) = 900
        .ColWidth(9) = 500
        .ColWidth(10) = 1000
        .ColWidth(11) = 0
        .ColWidth(12) = 0 '1000
        .ColWidth(13) = 0 '1000
        .ColWidth(14) = 0 '1500
        .ColWidth(15) = 0
        .ColWidth(16) = 0
        .ColWidth(17) = 0
        
        
        .ColAlignment(1) = 1
        .ColAlignment(2) = 1
        .ColAlignment(3) = 1
        
        .ColAlignment(4) = 7
        .ColAlignment(5) = 7
        .ColAlignment(6) = 7
        .ColAlignment(7) = 7
        .ColAlignment(8) = 7
        .ColAlignment(9) = 7
        .ColAlignment(10) = 7
        
        .ColAlignment(11) = 1
        .ColAlignment(12) = 1
        .ColAlignment(13) = 1
        .ColAlignment(14) = 1
        .ColAlignment(15) = 1
        
        
        .ColAlignment(16) = 7
        .ColAlignment(17) = 7
        
        For s = 0 To 17
            .Row = 0
            .Col = s
            .CellFontBold = True
            .CellBackColor = vbCyan
        Next s

        
    
    
    
    End With
End Sub



