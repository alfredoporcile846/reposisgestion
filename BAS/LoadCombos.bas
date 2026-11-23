Attribute VB_Name = "LoadCombos"
Option Explicit


'Sub LoadComboTipos(Combo As ComboBox)
'Dim Ssql As String
'Dim sRs As New ADODB.Recordset
'Dim sConn As New ADODB.Connection
'
'    sConn.Open sConBdQuilmes_bs
'    sRs.Open "SELECT Id_TEq,Tipo FROM Aux_TEquipo WHERE Id_TEq > 0 Order By Id_TEq ", sConn, adOpenForwardOnly
'
'    If sRs.RecordCount = -1 Then
'        While Not sRs.EOF
'            Combo.AddItem sRs.Fields(0).Value & " - " & sRs.Fields(1).Value
'            sRs.MoveNext
'        Wend
'    End If
'    sRs.Close
'    sConn.Close
'End Sub


'Sub LoadComboCombustible(Combo As ComboBox)
'Dim sRs As New ADODB.Recordset
'Dim sConn As New ADODB.Connection
'
'    sConn.Open sConBdQuilmes_bs
'    sRs.Open "SELECT Id_TComb,Combustible From Aux_TComb", sConn, adOpenForwardOnly
'    If sRs.RecordCount = -1 Then
'        While Not sRs.EOF
'            Combo.AddItem sRs.Fields(0).Value & " - " & sRs.Fields(1).Value
'            sRs.MoveNext
'        Wend
'    End If
'    sRs.Close
'    sConn.Close
'End Sub

'Sub LoadComboCategoria(Combo As ComboBox)
'    Combo.AddItem "P-Propio"
'    Combo.AddItem "A-Alquilado"
'    Combo.AddItem "S-Subcontratado"
'End Sub

'Public Function BuscaIndice(Combo As ComboBox, valor As String) As Integer
'Dim I As Integer
'BuscaIndice = -1
'For I = 0 To Combo.ListCount
'    If UCase(Trim(Mid(Combo.List(I), 1, InStr(1, Combo.List(I), "-") - 1))) = UCase(valor) Then
'        BuscaIndice = I
'        Exit For
'    End If
'Next
'End Function


'Public Sub LoadComboEmpleados(Combo As ComboBox)
'Dim sRs As New ADODB.Recordset
'Dim sConn As New ADODB.Connection ''
'
'    sConn.Open sConBdQuilmes_bs
'    sRs.Open "SELECT Id_Leg,Apellido,Nombres From Empleados Order By Id_Leg", sConn, adOpenForwardOnly
'    If sRs.RecordCount = -1 Then
'        While Not sRs.EOF
'            Combo.AddItem sRs.Fields("Id_Leg").Value & " - " & sRs.Fields("Apellido").Value & "," & sRs.Fields("Nombres").Value
'            sRs.MoveNext
'        Wend
'    End If
'    sRs.Close
'    sConn.Close
'
'End Sub


'Sub LoadComboEquipos(Combo As ComboBox)
'Dim sRs As New ADODB.Recordset
'Dim sConn As New ADODB.Connection
'
'    sConn.Open sConBdQuilmes_bs
'    sRs.Open "SELECT Id_Eq,Marca,Modelo From Equipos Order By Id_Eq", sConn, adOpenForwardOnly
'    If sRs.RecordCount = -1 Then
'        While Not sRs.EOF
'            Combo.AddItem sRs.Fields("Id_Eq").Value & " - " & sRs.Fields("Marca").Value & "/" & sRs.Fields("Modelo").Value
'            sRs.MoveNext
'        Wend
'    End If
'    sRs.Close
'    sConn.Close
'
'End Sub

'Sub LoadComboCC(Combo As ComboBox)
'Dim Ssql As String
'Dim sRs As New ADODB.Recordset
'Dim sConn As New ADODB.Connection
'
'    sConn.Open sConBdQuilmes_bs
'    sRs.Open "SELECT CC,CC_DESC From Aux_CC", sConn, adOpenForwardOnly
'    If sRs.RecordCount = -1 Then
'        While Not sRs.EOF
'            Combo.AddItem sRs.Fields("CC").Value & " - " & sRs.Fields("CC_DESC").Value
'            sRs.MoveNext
'        Wend
'    End If
'    sRs.Clos 'e
'    sConn.Close '
'End Sub

'Sub LoadComboInsumos(Combo As ComboBox)
'Dim sRs As New ADODB.Recordset
'Dim sConn As New ADODB.Connection
'
'    sConn.Open sConBdQuilmes_bs
'    sRs.Open "SELECT C_IE,IE From Aux_IEs Order By C_IE", sConn, adOpenForwardOnly
'    If sRs.RecordCount = -1 Then
'        While Not sRs.EOF
'            Combo.AddItem sRs.Fields("C_IE").Value & " - " & sRs.Fields("IE").Value
'            sRs.MoveNext
'        Wend
'    End If
'    sRs.Close
'    sConn.Close
'End Sub

'Function ObtieneValor(Cad As String) As String
'    ObtieneValor = Trim(Mid(Cad, 1, InStr(Cad, "-") - 1))
'End Function

Public Sub LoadComboIVA(cmb As ComboBox)
    With cmb
        .Clear
        .AddItem "0 - Consumidor Final"
        .AddItem "1 - Resp. Inscripto"
        .AddItem "2 - Exento"
        .AddItem "3 - Resp. Monotributo"
    End With
End Sub

Public Sub LoadComboEstado(cmb As ComboBox)
Dim sRs As New ADODB.Recordset
Dim sConn As New ADODB.Connection
    
    cmb.Clear
    sConn.Open sConBDSolicitudes
    sRs.Open "SELECT * FROM A_est ORDER BY [Est] ", sConn, adOpenForwardOnly, adLockOptimistic
    If sRs.RecordCount = -1 Then
        While Not sRs.EOF
            cmb.AddItem sRs.Fields("Desc") & " - " & sRs.Fields("Est")
            sRs.MoveNext
        Wend
    End If
    sRs.Close
    sConn.Close
End Sub

Public Sub LoadComboAprueba(cmb As ComboBox)
Dim sRs As New ADODB.Recordset
Dim sConn As New ADODB.Connection
    
    cmb.Clear
    sConn.Open sConBDSolicitudes
    sRs.Open "SELECT * FROM usuarios ORDER BY Apell,Nomb", sConn, adOpenForwardOnly
    If sRs.RecordCount = -1 Then
        While Not sRs.EOF
            cmb.AddItem sRs.Fields("Apell") & "," & sRs.Fields("Nomb") & " - " & sRs.Fields("Cod_Emp")
            sRs.MoveNext
        Wend
    End If
    sRs.Close
    sConn.Close
End Sub

Public Sub LoadComboEmite(cmb As ComboBox)
Dim sRs As New ADODB.Recordset
Dim sConn As New ADODB.Connection
    
    cmb.Clear
    sConn.Open sConBDSolicitudes
    sRs.Open "SELECT * FROM usuarios ORDER BY Apell,Nomb", sConn, adOpenForwardOnly
    If sRs.RecordCount = -1 Then
        While Not sRs.EOF
            cmb.AddItem sRs.Fields("Apell") & "," & sRs.Fields("Nomb") & " - " & sRs.Fields("Cod_Emp")
            sRs.MoveNext
        Wend
    End If
    sRs.Close
    sConn.Close
End Sub

Public Sub LoadComboProveedores(cmb As ComboBox)
Dim sRs As New ADODB.Recordset
Dim sConn As New ADODB.Connection
    
    cmb.Clear
    sConn.Open sConBDSolicitudes
    sRs.Open "SELECT * FROM proveedores ORDER BY Empr", sConn, adOpenForwardOnly
    If sRs.RecordCount = -1 Then
        While Not sRs.EOF
            cmb.AddItem sRs.Fields("Empr") & " - " & sRs.Fields("Cod_pro")
            sRs.MoveNext
        Wend
    End If
    sRs.Close
    sConn.Close
End Sub
Public Sub LoadComboRubros(cmb As ComboBox)
Dim sRs As New ADODB.Recordset
Dim sConn As New ADODB.Connection
    
    cmb.Clear
    sConn.Open sConBDSolicitudes
    sRs.Open "SELECT * FROM rubroppal ORDER BY Descripcion", sConn, adOpenForwardOnly
    If sRs.RecordCount = -1 Then
        While Not sRs.EOF
            cmb.AddItem sRs.Fields("id") & " - " & sRs.Fields("Descripcion")
            sRs.MoveNext
        Wend
    End If
    sRs.Close
    sConn.Close
End Sub
Function LoadComboCargos(cmb As ComboBox, Optional sDefault As String = "") As Boolean
Dim nItems As Long
Dim sRs As New ADODB.Recordset
Dim sConn As New ADODB.Connection

    On Error GoTo UnError
    
    sConn.Open sConBDSolicitudes
    sRs.Open "SELECT Cargo FROM personal GROUP BY cargo", sConn, adOpenKeyset, adLockOptimistic, adCmdText
    nItems = 0
    
    With cmb
        .Clear
        If sRs.RecordCount > 0 Then
            sRs.MoveFirst
            While Not sRs.EOF
                .AddItem sRs!Cargo
                
                If sDefault = sRs!Cargo Then
                    .Text = sRs!Cargo
                End If
                
                sRs.MoveNext
                nItems = nItems + 1
            Wend
        End If
    End With
    
    sRs.Close
    sConn.Close
    
    LoadComboCargos = nItems
UnError:
End Function


'Public Function LoadCCdefault() As String
'Dim sRs As New ADODB.Recordset
'Dim sConn As New ADODB.Connection
    
'    LoadCCdefault = ""
    
'    sConn.Open sConBdQuilmes_bs
'    sRs.Open "SELECT * FROM aux_cc ", sConn, adOpenDynamic
    
    
'    sRs.Find " Default = 1 "
'    If Not sRs.EOF Then
'        LoadCCdefault = sRs!CC_Desc
'    End If
'
'    sRs.Close
'    sConn.Close
    
'End Function

'Public Function LoadCCNroDefault() As String
'Dim sRs As New ADODB.Recordset
'Dim sConn As New ADODB.Connection
    
'    LoadCCNroDefault = ""
    
'    sConn.Open sConBdQuilmes_bs
'    sRs.Open "SELECT * FROM aux_cc ", sConn, adOpenDynamic
    
'    sRs.MoveFirst
'    sRs.Find " Default = 1 "
'    If Not sRs.EOF Then
'        LoadCCNroDefault = sRs!CC
'    End If
    
'    sRs.Close
'    sConn.Close
    
'End Function




Public Sub LoadComboTipoComp(cmb As ComboBox)
    With cmb
        .Clear
        .AddItem "1 - Factura"
        .AddItem "2 - N.Débito"
        .AddItem "3 - N.Crédito"
        .AddItem "4 - Ticket"
        .AddItem "5 - Lote Ticket"
    End With
End Sub

Public Sub LoadComboTipoproveedores(cmb As ComboBox)
    With cmb
        .Clear
        .AddItem "1 - Principal"
        .AddItem "2 - Acreedores Vs"
        .AddItem "3 - Banco"
    End With
End Sub




Public Sub LoadComboTipoCompra(cmb As ComboBox)
    With cmb
        .Clear
        .AddItem "Compra"
        .AddItem "Gasto"
        .AddItem "Gasto bancario"
    End With
End Sub

Public Sub LoadComboLetra(cmb As ComboBox)
    With cmb
        .Clear
        .AddItem "A"
        .AddItem "B"
        .AddItem "C"
        .AddItem "-"
    End With
End Sub







