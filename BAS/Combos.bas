Attribute VB_Name = "Combos"
Dim rs As ADODB.Recordset
Dim conn As ADODB.Connection

Sub LoadComboTipos(Combo As ComboBox)

Dim sSql As String
EstablerConnect
Set rs = New ADODB.Recordset

'sSql = "SELECT Id_TEq,Tipo FROM Aux_TEquipo WHERE Id_TEq > 0 Order By Id_TEq "
 
sSql = "SELECT Id_TEq,Tipo FROM Aux_TEquipo WHERE Id_TEq > 0 Order By Id_TEq "

rs.Open sSql, conn, adOpenForwardOnly
If rs.RecordCount = -1 Then
  While Not rs.EOF
    Combo.AddItem rs.Fields(0).Value & " - " & rs.Fields(1).Value
  rs.MoveNext
  Wend
End If
rs.Close
conn.Close
Set conn = Nothing
End Sub

Sub EstablerConnect()
Set conn = New ADODB.Connection
conn.ConnectionString = Connect
conn.Open
End Sub

Sub LoadComboCombustible(Combo As ComboBox)
Dim sSql As String
EstablerConnect
 Set rs = New ADODB.Recordset
 sSql = "SELECT Id_TComb,Combustible From Aux_TComb"
 rs.Open sSql, conn, adOpenForwardOnly
If rs.RecordCount = -1 Then
  While Not rs.EOF
    'Combo.AddItem Rs.Fields(0).Value & " - " & Rs.Fields(1).Value
    Combo.AddItem rs.Fields(1).Value
  rs.MoveNext
  Wend
End If
rs.Close
conn.Close
Set conn = Nothing


End Sub
Sub LoadComboCategoria(Combo As ComboBox)
    Combo.AddItem "P-Propio"
    Combo.AddItem "A-Alquilado"
    Combo.AddItem "S-Subcontratado"
End Sub


Public Function BuscaIndice(Combo As ComboBox, valor As String) As Integer
Dim i As Integer
BuscaIndice = -1
    If Not (valor = "") Then
        For i = 0 To Combo.ListCount
            If UCase(Trim(Mid(Combo.List(i), 1, InStr(1, Combo.List(i), "-") - 1))) = UCase(valor) Then
                BuscaIndice = i
                Exit For
            End If
        Next
    End If
End Function


Public Function BuscaIndiceDer(Combo As ComboBox, valor As String) As Integer
Dim i As Integer
BuscaIndiceDer = -1
    If Not (valor = "") Then
        For i = 0 To Combo.ListCount
            If UCase(GetRightCode(Combo.List(i))) = UCase(valor) Then
                BuscaIndiceDer = i
                Exit For
            End If
        Next
    End If
End Function


Sub LoadComboEmpleados(Combo As ComboBox)
Dim sSql As String
EstablerConnect
 Set rs = New ADODB.Recordset
 sSql = "SELECT Id_Leg,Apellido,Nombres From Empleados Order By Id_Leg"
 rs.Open sSql, conn, adOpenForwardOnly
If rs.RecordCount = -1 Then
  While Not rs.EOF
    Combo.AddItem rs.Fields("Id_Leg").Value & " - " & rs.Fields("Apellido").Value & "," & rs.Fields("Nombres").Value
  rs.MoveNext
  Wend
End If
rs.Close
conn.Close
Set conn = Nothing
End Sub


Sub LoadComboEquipos(Combo As ComboBox)
Dim sSql As String
EstablerConnect
 Set rs = New ADODB.Recordset
 sSql = "SELECT Id_Eq,Marca,Modelo From Equipos Order By Id_Eq"
 rs.Open sSql, conn, adOpenForwardOnly
If rs.RecordCount = -1 Then
  While Not rs.EOF
    Combo.AddItem rs.Fields("Id_Eq").Value & " - " & rs.Fields("Marca").Value & "/" & rs.Fields("Modelo").Value
  rs.MoveNext
  Wend
End If
rs.Close
conn.Close
Set conn = Nothing


End Sub

Sub LoadComboCC(Combo As ComboBox)
Dim sSql As String
EstablerConnect
 Set rs = New ADODB.Recordset
 sSql = "SELECT CC,CC_DESC From Aux_CC"
 rs.Open sSql, conn, adOpenForwardOnly
If rs.RecordCount = -1 Then
  While Not rs.EOF
    Combo.AddItem rs.Fields("CC").Value & " - " & rs.Fields("CC_DESC").Value
  rs.MoveNext
  Wend
End If
rs.Close
conn.Close
Set conn = Nothing
End Sub

Sub LoadComboInsumosGenerales(Combo As ComboBox)
Dim sSql As String
    
    EstablerConnect
    Set rs = New ADODB.Recordset
        sSql = "SELECT * FROM Insumos ORDER BY Insumo"
        rs.Open sSql, conn, adOpenForwardOnly
        If rs.RecordCount = -1 Then
            While Not rs.EOF
                Combo.AddItem rs!Insumo & " - " & rs!id_ins
                rs.MoveNext
            Wend
        End If
        rs.Close
    conn.Close
    Set conn = Nothing

End Sub


Sub LoadComboInsumos(Combo As ComboBox)
Dim sSql As String
    
    EstablerConnect
    Set rs = New ADODB.Recordset
        sSql = "SELECT C_IE,IE From Aux_IEs Order By C_IE"
        rs.Open sSql, conn, adOpenForwardOnly
        If rs.RecordCount = -1 Then
            While Not rs.EOF
                Combo.AddItem rs.Fields("C_IE").Value & " - " & rs.Fields("IE").Value
                rs.MoveNext
            Wend
        End If
        rs.Close
    conn.Close
    Set conn = Nothing

End Sub


Function ObtieneValor(Cad As String) As String
  ObtieneValor = Trim(Mid(Cad, 1, InStr(Cad, "-") - 1))
End Function

Sub LoadComboProveedor(Combo As ComboBox)

Dim sSql As String
EstablerConnect
 Set rs = New ADODB.Recordset
 sSql = "SELECT Distinct I_Proveed From Mov_Insumos Where Len(Trim(I_Proveed))>0"
 rs.Open sSql, conn, adOpenForwardOnly
If rs.RecordCount = -1 Then
  While Not rs.EOF
    Combo.AddItem rs.Fields("I_Proveed").Value
  rs.MoveNext
  Wend
End If
rs.Close
conn.Close
Set conn = Nothing
End Sub

Public Function BuscaIndiceStr(Combo As ComboBox, valor As String) As Integer
Dim i As Integer
BuscaIndiceStr = -1
For i = 0 To Combo.ListCount
    If UCase(Trim(Combo.List(i))) = UCase(valor) Then
        BuscaIndiceStr = i
        Exit For
    End If
Next
End Function

Sub LoadComboAllInsumos(Combo As ComboBox)

Dim sSql As String
EstablerConnect
 Set rs = New ADODB.Recordset
 sSql = "SELECT Id_Ins,INSUMO From Insumos Order By Insumo"
 rs.Open sSql, conn, adOpenForwardOnly
If rs.RecordCount = -1 Then
  While Not rs.EOF
    Combo.AddItem rs.Fields("Id_Ins").Value & " - " & rs.Fields("INSUMO").Value
  rs.MoveNext
  Wend
End If
rs.Close
conn.Close
Set conn = Nothing
End Sub

Sub LoadComboConsumibles(Combo As ComboBox)

Dim sSql As String
EstablerConnect
 Set rs = New ADODB.Recordset
 sSql = "SELECT Id_Cons,Consumible From Consumibles Order By Id_Cons"
 rs.Open sSql, conn, adOpenForwardOnly
If rs.RecordCount = -1 Then
  While Not rs.EOF
    Combo.AddItem rs.Fields("Id_Cons").Value & " - " & rs.Fields("Consumible").Value
  rs.MoveNext
  Wend
End If
rs.Close
conn.Close
Set conn = Nothing
End Sub


Sub LoadComboItemOts(Combo As ComboBox)

Dim sSql As String
EstablerConnect
 Set rs = New ADODB.Recordset
 sSql = "SELECT C_Item,Item From Aux_Items Order By C_Item Asc"
 rs.Open sSql, conn, adOpenForwardOnly
If rs.RecordCount = -1 Then
  While Not rs.EOF
    Combo.AddItem rs.Fields("C_Item").Value & " - " & rs.Fields("Item").Value
  rs.MoveNext
  Wend
End If
rs.Close
conn.Close
Set conn = Nothing
End Sub

Sub LoadComboCategorias(Combo As ComboBox)

Dim sSql As String
EstablerConnect
 Set rs = New ADODB.Recordset
 sSql = "SELECT Id_Cat,Cat From Aux_Categ Order By Id_Cat Asc"
 
 rs.Open sSql, conn, adOpenForwardOnly
If (rs.BOF And rs.EOF) = False Then
'If Rs.RecordCount <> 0 Then
  While Not rs.EOF
    Combo.AddItem rs.Fields("Id_Cat").Value & " - " & rs.Fields("Cat").Value
  rs.MoveNext
  Wend
End If
rs.Close
conn.Close
Set conn = Nothing
End Sub

Sub LoadComboEspecialidades(Combo As ComboBox)

Dim sSql As String
EstablerConnect
 Set rs = New ADODB.Recordset
 sSql = "SELECT Id_Esp,Esp From Aux_Espec Order By Id_Esp Asc"
 
 rs.Open sSql, conn, adOpenForwardOnly
 
If rs.RecordCount <> 0 Then
  While Not rs.EOF
    Combo.AddItem rs.Fields("Id_Esp").Value & " - " & rs.Fields("Esp").Value
  rs.MoveNext
  Wend
End If
rs.Close
conn.Close
Set conn = Nothing
End Sub

Sub LoadComboCausa(Combo As ComboBox)

Dim sSql As String
EstablerConnect
 Set rs = New ADODB.Recordset
 sSql = "SELECT Cod_Caus,Causalidad From Aux_Caus Order By Cod_Caus Asc"
 
 rs.Open sSql, conn, adOpenForwardOnly
 
If rs.RecordCount <> 0 Then
  While Not rs.EOF
    Combo.AddItem rs.Fields("Cod_Caus").Value & " - " & rs.Fields("Causalidad").Value
  rs.MoveNext
  Wend
End If
rs.Close
conn.Close
Set conn = Nothing
End Sub

Sub LoadCombosOts(Combo As ComboBox)
Dim sSql As String
EstablerConnect
 Set rs = New ADODB.Recordset
 sSql = "SELECT Id_OT,OT From Aux_OTs Order By Id_OT Asc"
 
 rs.Open sSql, conn, adOpenForwardOnly
 
If rs.RecordCount <> 0 Then
  While Not rs.EOF
    Combo.AddItem rs.Fields("Id_OT").Value & " - " & rs.Fields("OT").Value
    rs.MoveNext
  Wend
End If
rs.Close
conn.Close
Set conn = Nothing

End Sub

