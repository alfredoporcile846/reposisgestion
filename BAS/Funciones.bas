Attribute VB_Name = "Funciones"
Option Explicit
Dim Y
Dim f
Dim M
Dim MIL
Dim MILLON
Dim MILLONES
Dim BILLON
Dim BILLONES
Dim aGrupos(6)
Dim nGrupo  As Integer
Dim cNumStr As String
Dim cUnidad As String
Dim cDecena As String
Dim cCentena As String
Dim cGenero  As String
Dim nNumero As Currency
Const Separador = " .,;$/-!#%&()=?¿*^[]{}:><\ªº+"

'Global opcionV1 As String

Declare Function FindExecutable Lib "shell32.dll" Alias "FindExecutableA" _
(ByVal lpFile As String, ByVal lpDirectory As String, ByVal lpResult As _
String) As Long

Global Const fmtMoneda = "$ ###,##0.00"
Global Const fmtIMPORTE = "#########0.00"
Global Const fmtIMPORTE2 = "#######,##0.00"
Global Const kATENCION = "Atención"

Global CANTIMPRIMIR As Integer
Global OPIMPRIMIR As String

Global OPBusqueda As String
Global InsEqHer As String
'Global OPBusqueda As String


Global Const COLORSEL = &HFFC0C0
Global Const COLORUNSEL = &H80000005

Global idclientefc As Long   ' lo uso para saber q cliente es y el descuento q le corresponede en la busqueda de articulos
Public Aux1 As Integer
Global Const cm = 567
Public sCol As Integer, Orden As SortSettings
Public gCancelacionAutorizacion As Boolean



Public Enum TipoAccesos
    SinAcceso = 1
    Lectura = 2
    Modificion = 3
    Eliminacion = 4
    CambioDeEstados = 5
    AdministracionDeClaves = 6
    GeneracionDePresupuesto = 7
    GeneracionDeProtocolos = 8
    AdministracionGeneral = 9
End Enum





Public Function GetLeftCode(sData As String) As String
Dim nPos As Long
    
    GetLeftCode = ""
    nPos = InStr(sData, "-")
    If nPos > 0 Then
        GetLeftCode = RTrim(Left(sData, nPos - 1))
    End If

End Function


Public Sub CenterWin(Win As Object)
    Win.Top = (Screen.Height - Win.Height) / 2
    Win.Left = (Screen.Width - Win.Width) / 2
End Sub

Sub ValidaNumero(valor As TextBox)
If Not IsNumeric(valor.Text) Then
If valor.Text <> "" Then
  Beep
 valor.Text = Mid(valor.Text, 1, (Len(valor.Text) - 1))
 valor.SelStart = Len(valor.Text) + 1
End If

End If
End Sub


Sub ColorGrid(Grid As MSFlexGrid)
Dim i As Integer
Dim c As Integer
Dim lEdit As Boolean
For i = 1 To Grid.Rows - 1
   lEdit = IIf(lEdit = True, False, True)
   Grid.Row = i
   For c = 1 To Grid.Cols - 1
      Grid.Col = c
      Grid.CellBackColor = IIf(lEdit = True, &HFFC0C0, vbWhite)
   Next
Next
End Sub



Function DameEjecutable(Extension As String) As String
Dim Programa As String, l As Long, FileName As String

On Local Error Resume Next

FileName = "c:\temporal"
If Left(Extension, 1) <> "." Then FileName = FileName & "."
FileName = FileName & Extension
l = FreeFile()
Open FileName For Output As #l
   Write #l, "fichero temporal"
Close #l
'inicializo la variable
Programa = Space(255)
'busco el ejecutable
l = FindExecutable(FileName, vbNullString, Programa)
'borro el fichero
Kill FileName
'devuelvo el valor
If l > 32 Then
     DameEjecutable = Trim(Programa)
Else
     DameEjecutable = ""
End If

End Function


Function fmtFecha(objtxtbox As TextBox, KeyAscii As Integer) As Integer
Dim txtDate As String
Dim intDia As Integer
Dim intMes As Integer
Dim intAno As Integer
Dim strMes As String
Dim bolBisiesto As Variant
ReDim Mes(12)

    'Cargo los dias por meses
    Mes(1) = 31
    Mes(2) = 28
    Mes(3) = 31
    Mes(4) = 30
    Mes(5) = 31
    Mes(6) = 30
    Mes(7) = 31
    Mes(8) = 31
    Mes(9) = 30
    Mes(10) = 31
    Mes(11) = 30
    Mes(12) = 31

    txtDate = LTrim(RTrim(objtxtbox.Text))
    intDia = Val(Mid(txtDate, 1, 2))
    intMes = Val(Mid(txtDate, 4, 2))
    intAno = Val(Mid(txtDate, 6, 4))
    bolBisiesto = (Int(intAno / 4) * 4 = intAno)
    If bolBisiesto Then Mes(2) = Mes(2) + 1
    
    
    'Si se estan ingersando datos al final del texto "ANEXANDO"
    If Len(objtxtbox.Text) = objtxtbox.SelStart Then
        
        ' Si llego a la longitud maxima salir
        ' solo se queda si pulsa BackSpace
        If (Len(txtDate) >= 10) And KeyAscii <> 8 Then 'Dia Largo=##/##/####
   
            'Mes mal Ingresado
            If intMes < 1 Or intMes > 12 Then
                objtxtbox.SelStart = 5
                objtxtbox.SelLength = 10
                objtxtbox.SelText = ""
                Beep
                Exit Function
            End If
                
            'Dia del mes mal ingresado
            If intDia < 1 Or intDia > Mes(intMes) Then
                objtxtbox.SelStart = 2
                objtxtbox.SelLength = 10
                objtxtbox.SelText = ""
                Beep
                Exit Function
            End If
            
        Else
        
            'Si todavia quedan caracteres por ingresar
            If (KeyAscii - 48 >= 0 And KeyAscii - 48 <= 9) Then
                
                If Len(txtDate) = 2 Or Len(txtDate) = 5 Then
                    txtDate = txtDate & "/"
                    If Len(txtDate) = 6 Then
                        'si se ingresa un numero mayor a 2 se toma como
                        'si se ingresara un numero del 1900 sin poner 4 digitos
                        If (KeyAscii - 48) > 2 Then
                            txtDate = txtDate & "19"
                        ElseIf (KeyAscii - 48 = 0) Then
                            txtDate = txtDate & "20"
                        End If

                    End If
                End If
                
            ElseIf KeyAscii = 8 Then
                ' Solo permite backSpace
            Else
                KeyAscii = 0
            End If

            'If Len(objtxtbox.Text) > 9 Then
            '    If Year(objtxtbox.Text) < 1990 Then
            '        objtxtbox.Text = Left(txtDate, 5)
            '        objtxtbox.SelStart = Len(objtxtbox.Text)
            '        fmtFecha = keyascii
            '    End If
            'Else
                objtxtbox.Text = txtDate
                objtxtbox.SelStart = Len(objtxtbox.Text)
                fmtFecha = KeyAscii
            'End If
            ' La tecla llego rechazada (KeyAscii = 0, por ejemplo una letra o Enter):
            ' se completa el cuarto digito del anio con "0" en forma directa.
            ' Antes se via SendKeys "0", inestable en Windows 10/11 (error 70/5 o tecla
            ' desordenada). El resto de los casos era un no-op: la tecla inyectada
            ' caia con el texto en 10 caracteres y la rama de longitud maxima la tragaba.
            If KeyAscii = 0 Then
                objtxtbox.Text = txtDate & "0"
                objtxtbox.SelStart = Len(objtxtbox.Text)
            End If
        End If
        
    Else
        'Si se estan ingresando caracteres en el medio
        'Del TextBox INSERTANDO - EDITANDO
        objtxtbox.SelLength = 10
        objtxtbox.SelText = ""
        objtxtbox.SelText = Chr$(KeyAscii)
        KeyAscii = 0
    End If
End Function



Sub mensaje()
 MsgBox "No se puede ir al Registro Solicitado.", vbOKOnly + vbExclamation, "Atención!!!"
End Sub

Function NullVacio(xData)
    
    On Error GoTo UnError
    
    If IsNull(xData) Then
        NullVacio = ""
    Else
        NullVacio = xData
    End If
    Exit Function
    
UnError:
    NullVacio = ""

End Function
Public Function GetRightCode(sData As String)
    If sData = "" Then
        GetRightCode = 0
    Else
        GetRightCode = Mid(sData, InStr(sData, " - ") + 3)
    End If
End Function

Public Sub SelectCombo(Cmb As ComboBox, xCod)
Dim nMax As Long
Dim nDesp As Long

    On Error GoTo UnError
    Cmb.ListIndex = -1
    nMax = Cmb.ListCount - 1
    For nDesp = 0 To nMax
        If Val(GetRightCode(Cmb.List(nDesp))) = Val(xCod) Then
            Cmb.ListIndex = nDesp
            Exit For
        End If
    Next
    Exit Sub
    
UnError:

End Sub

Public Function NullCero(sData)
    NullCero = IIf(IsNull(sData), 0, sData)
End Function

Public Function SelectRow(Grd As MSFlexGrid, nLinea As Long, Optional lSel As Boolean = True)
Dim nDesp As Long

    With Grd
        .Row = nLinea
        For nDesp = 1 To .Cols - 1
            Grd.Col = nDesp
            Grd.CellBackColor = IIf(lSel, &HFFC0C0, &H80000005)
        Next
        '&H80000005&
        '&H00FFC0C0&
    End With
End Function




Function GetRightCode2(s As String)
Dim nDesp As Long
Dim nMax As Long
    nMax = Len(s)
    For nDesp = nMax To 1 Step -1
        If Mid(s, nDesp, 1) = "-" Then
            GetRightCode2 = LTrim(RTrim(Mid(s, nDesp + 1)))
            Exit For
        End If
    Next
End Function
Function GetLeftCode2(s As String)
Dim nDesp As Long
Dim nMax As Long

    nMax = Len(s)
    For nDesp = 1 To nMax
        If Mid(s, nDesp, 1) = "-" Then
            GetLeftCode2 = LTrim(RTrim(Left(s, nDesp - 1)))
            Exit For
        End If
    Next
End Function



Function GetLeftCodeNew(s As String)
Dim nDesp As Long
Dim nMax As Long

    nMax = Len(s)
    For nDesp = 1 To nMax
        If Mid(s, nDesp, 1) = " - " Then
            GetLeftCodeNew = LTrim(RTrim(Left(s, nDesp - 1)))
            Exit For
        End If
    Next
End Function




Function limpiarcontrolesauto(formulario As Form)
Dim ctrl As Control
For Each ctrl In formulario
    If TypeOf ctrl Is TextBox Then
        ctrl.Text = ""
    'ElseIf TypeOf ctrl Is ComboBox Then
     '   ctrl.Text = ""
    'ElseIf TypeOf ctrl Is MaskEdBox Then
     '   ctrl.Text = "  -        - "
    End If
Next
End Function





Public Function GrdSelectLinea(Grd As MSFlexGrid, nLinea As Long, Optional lShow As Boolean = True)
Dim nDesp As Long
Dim nMax As Long
Dim nColor As Long
Dim nOldCol As Long
Dim nOldRow As Long

    
    nColor = IIf(lShow, COLORSEL, COLORUNSEL)

    With Grd
        nOldCol = .Col
        nOldRow = .Row
        
        nMax = .Cols - 1
        .Row = nLinea
        For nDesp = 1 To nMax
            .Col = nDesp
            .CellBackColor = nColor
        Next
        
        .Col = nOldCol
        .Row = nOldRow
    End With


End Function



Function valFecha(fecha As String)

    Dim a, B, c, d, e, f, Aux1, Aux2 As String
    Dim Día, Mes, Anio As String

    If Len(fecha) = 4 Or Len(fecha) = 5 Then
        Beep
        MsgBox "Debe ingresar la fecha con el formato ddmmaa", 4144, "Error"
        SendKeys "+" & "{TAB}"
        SendKeys "{HOME}" & "+" & "{END}"
    ElseIf Len(fecha) = 6 Then
        a = Left(fecha, 2)
        B = Right(Left(fecha, 4), 2)
        c = Right(fecha, 2)
        d = Right(a, 1)
        e = Right(B, 1)
        If d = "/" And e = "/" Or d = "-" And e = "-" Then
            fecha = Format(fecha, "dd/mm/yy")
        ElseIf d = "/" And e <> "/" Then
            Aux1 = Left(fecha, 4)
            Aux2 = Right(fecha, 2)
            fecha = Format(Aux1 & "/" & Aux2, "dd/mm/yy")
        ElseIf d = "-" And e <> "-" Then
            Aux1 = Left(fecha, 4)
            Aux2 = Right(fecha, 2)
            fecha = Format(Aux1 & "-" & Aux2, "dd/mm/yy")
        ElseIf d <> "/" And e = "/" Or d <> "-" And e = "-" Then
            Beep
            MsgBox "Debe ingresar la fecha correctamente", 4144, "Error"
            SendKeys "+" & "{TAB}"
            SendKeys "{HOME}" & "+" & "{END}"
        Else
            fecha = a & "/" & B & "/" & c
        End If
    ElseIf Len(fecha) = 7 Then
        a = Left(fecha, 2)
        B = Left(fecha, 3)
        c = Right(fecha, 3)
        d = Right(a, 1)
        e = Right(B, 1)
        f = Left(c, 1)
        If (d = "/" And f = "/") Or (e = "/" And f = "/") Or (d = "-" And f = "-") Or (e = "-" And f = "-") Then
            fecha = Format(fecha, "dd/mm/yy")
        ElseIf (e = "/" And f <> "/") Then
            Aux1 = Left(fecha, 5)
            Aux2 = Right(fecha, 2)
            fecha = Format(Aux1 & "/" & Aux2, "dd/mm/yy")
        ElseIf (e <> "/" And f = "/") Then
            Aux1 = Left(fecha, 2)
            Aux2 = Right(fecha, 5)
            fecha = Format(Aux1 & "/" & Aux2, "dd/mm/yy")
        ElseIf (e = "-" And f <> "-") Then
            Aux1 = Left(fecha, 5)
            Aux2 = Right(fecha, 2)
            fecha = Format(Aux1 & "-" & Aux2, "dd/mm/yy")
        ElseIf (e <> "-" And f = "-") Then
            Aux1 = Left(fecha, 2)
            Aux2 = Right(fecha, 5)
            fecha = Format(Aux1 & "-" & Aux2, "dd/mm/yy")
        End If
    ElseIf Len(fecha) = 8 Then
        fecha = Format(fecha, "dd/mm/yy")
    End If

    If Val(Right(fecha, 2)) < 70 Then
        fecha = Left(fecha, 6) & "20" & Right(fecha, 2)
    End If

    If fecha <> "" And Not IsDate(fecha) Then
        Beep
        MsgBox "La fecha ingresada es incorrecta", 4144, "Error"
        'SendKeys "+" & "{TAB}"
        'SendKeys "{HOME}" & "+" & "{END}"
    End If


    valFecha = Format(fecha, "dd/mm/yyyy")

End Function


Public Sub ClearGrid(grilla As MSFlexGrid)
Dim x As Long
Dim Y As Long
    With grilla
        For x = 1 To .Cols - 1
            For Y = 1 To .Rows - 1
                .TextMatrix(Y, x) = ""
            Next
        Next
    End With
    
End Sub



Function Repite(Cad, cant)
'Repite un caracter tantas veces como se especifique

    Dim a As Integer
    Dim Línea As String

    For a = 1 To cant
        Línea = Línea + Cad
    Next a
    Repite = Línea

End Function




Function Letras(curNumero As Currency, strGenero As String) As String


Dim nDecimales As Currency
Dim cEnLetra As String
    
    On Error GoTo MsgErrorMainLetras

    'Inicializacion de variables
    Y = "y "
    f = "as "
    M = "os "
    MIL = "mil "
    MILLON = "millón "
    MILLONES = "millones "
    BILLON = "billón "
    BILLONES = "billones "
    aGrupos(0) = ""
    aGrupos(1) = ""
    aGrupos(2) = ""
    aGrupos(3) = ""
    aGrupos(4) = ""
    aGrupos(5) = ""
    nGrupo = 0
    cNumStr = ""
    cUnidad = ""
    cDecena = ""
    cCentena = ""
    cGenero = ""
    nNumero = 0

    'Verificacion de generos
    cGenero = IIf(InStr(UCase(strGenero), "MF") = 0, "M", strGenero)
    If curNumero < 0 Then
        Letras = "..."
        GoTo Salida
    End If
    
    nNumero = Int(curNumero)

    'Conversión a carácter del número,
    'justificando con 0 a la izquierda
    cNumStr = Format(nNumero, "000" & "000" & "000" & "000" & "000")

    'Confección de los Grupos
    For nGrupo = 1 To 5
        aGrupos(5 - nGrupo + 1) = Mid(cNumStr, (nGrupo - 1) * 3 + 1, 3)
    Next

    'Proceso
    cEnLetra = ""
    For nGrupo = 5 To 1 Step -1
        'Extraer cada una de las 3 cifras del Grupo en curso
        cUnidad = Right(aGrupos(nGrupo), 1)
        cDecena = Mid(aGrupos(nGrupo), 2, 1)
        cCentena = Left(aGrupos(nGrupo), 1)
        
        'Componer la cifra en letra del Grupo en curso
        cEnLetra = cEnLetra & LetrasCentena(Val(cCentena) + 1)
        cEnLetra = cEnLetra & LetrasDecena(Val(cDecena) + 1, 1)
        cEnLetra = cEnLetra & LetrasUnidad(Val(cUnidad) + 1)
        cEnLetra = cEnLetra & LetrasConector(nGrupo)
        DoEvents
    Next
    

    nDecimales = (curNumero - nNumero) * 100
    If nDecimales > 0 Then
        cEnLetra = cEnLetra & " con " & Format(nDecimales, "00") & "/100"
    End If
    DoEvents
    
    Letras = FUpper(cEnLetra)

Salida:
    Exit Function



MsgErrorMainLetras:
    MsgBox "Error en loop general de LETRAS"
End Function




Private Function LetrasCentena(nCentena) As String
    On Error GoTo MsgError100
    LetrasCentena = ""
    Select Case nCentena
        Case 1: LetrasCentena = ""
        Case 2: LetrasCentena = IIf(cDecena & cUnidad = "00", "cien ", "ciento ")
        Case 3: LetrasCentena = "doscient" & IIf(nGrupo < 3 And cGenero = "F", f, M)
        Case 4: LetrasCentena = "trescient" & IIf(nGrupo < 3 And cGenero = "F", f, M)
        Case 5: LetrasCentena = "cuatrocient" & IIf(nGrupo < 3 And cGenero = "F", f, M)
        Case 6: LetrasCentena = "quinient" & IIf(nGrupo < 3 And cGenero = "F", f, M)
        Case 7: LetrasCentena = "seiscient" & IIf(nGrupo < 3 And cGenero = "F", f, M)
        Case 8: LetrasCentena = "setecient" & IIf(nGrupo < 3 And cGenero = "F", f, M)
        Case 9: LetrasCentena = "ochocient" & IIf(nGrupo < 3 And cGenero = "F", f, M)
        Case 10: LetrasCentena = "novecient" & IIf(nGrupo < 3 And cGenero = "F", f, M)
    End Select
    Exit Function

MsgError100:
    MsgBox "Error en Centena"
End Function

Private Function LetrasConector(nConector) As String
    On Error GoTo MsgError
    LetrasConector = ""
    Select Case nConector
        Case 1: LetrasConector = ""
        Case 2: LetrasConector = IIf(aGrupos(2) > "000", MIL, "")
        Case 3: LetrasConector = IIf(aGrupos(3) > "000" Or aGrupos(4) > "000", IIf(aGrupos(3) = "001", MILLON, MILLONES), "")
        Case 4: LetrasConector = IIf(aGrupos(4) > "000", MIL, "")
        Case 5: LetrasConector = IIf(aGrupos(5) > "000", IIf(aGrupos(5) = "001", BILLON, BILLONES), "")
    End Select
    Exit Function

MsgError:
    MsgBox "Error en conector"
End Function

Private Function LetrasDecena(nDecena, nUnidad) As String
    On Error GoTo MsgError10
    LetrasDecena = ""
    If nDecena = 2 Then
        Select Case nUnidad
            Case 1: LetrasDecena = IIf(cUnidad = "0", "diez ", "")
            Case 2: LetrasDecena = "once "
            Case 3: LetrasDecena = "doce "
            Case 4: LetrasDecena = "trece "
            Case 5: LetrasDecena = "catorce "
            Case 6: LetrasDecena = "quince "
            Case 7: LetrasDecena = "dieciseis "
            Case 8: LetrasDecena = "diecisiete "
            Case 9: LetrasDecena = "dieciocho "
            Case 10: LetrasDecena = "diecinueve "
        End Select
        Exit Function
    End If

    If nDecena > 2 Then
        Select Case nDecena
            Case 3: LetrasDecena = IIf(cUnidad = "0", "veinte ", "veinti")
            Case 4: LetrasDecena = "treinta " & IIf(cUnidad <> "0", Y, "")
            Case 5: LetrasDecena = "cuarenta " & IIf(cUnidad <> "0", Y, "")
            Case 6: LetrasDecena = "cincuenta " & IIf(cUnidad <> "0", Y, "")
            Case 7: LetrasDecena = "sesenta " & IIf(cUnidad <> "0", Y, "")
            Case 8: LetrasDecena = "setenta " & IIf(cUnidad <> "0", Y, "")
            Case 9: LetrasDecena = "ochenta " & IIf(cUnidad <> "0", Y, "")
            Case 10: LetrasDecena = "noventa " & IIf(cUnidad <> "0", Y, "")
        End Select
        Exit Function
    End If

    Exit Function

MsgError10:
    MsgBox "Error en decenas"
End Function

Private Function LetrasUnidad(nUnidad) As String
    On Error GoTo MsgError1
    LetrasUnidad = ""
    Select Case nUnidad
        Case 1: LetrasUnidad = IIf(nNumero = 0 And nGrupo = 1, "cero", "")
        Case 2: LetrasUnidad = IIf(cDecena = "1", LetrasDecena(2, Val(cUnidad) + 1), IIf(aGrupos(nGrupo) = "001" And (nGrupo = 2 Or nGrupo = 4), "", IIf(nGrupo > 2, "un ", IIf(cGenero = "F", "una ", "uno "))))
        Case 3: LetrasUnidad = IIf(cDecena = "1", LetrasDecena(2, Val(cUnidad) + 1), "dos ")
        Case 4: LetrasUnidad = IIf(cDecena = "1", LetrasDecena(2, Val(cUnidad) + 1), "tres ")
        Case 5: LetrasUnidad = IIf(cDecena = "1", LetrasDecena(2, Val(cUnidad) + 1), "cuatro ")
        Case 6: LetrasUnidad = IIf(cDecena = "1", LetrasDecena(2, Val(cUnidad) + 1), "cinco ")
        Case 7: LetrasUnidad = IIf(cDecena = "1", LetrasDecena(2, Val(cUnidad) + 1), "seis ")
        Case 8: LetrasUnidad = IIf(cDecena = "1", LetrasDecena(2, Val(cUnidad) + 1), "siete ")
        Case 9: LetrasUnidad = IIf(cDecena = "1", LetrasDecena(2, Val(cUnidad) + 1), "ocho ")
        Case 10: LetrasUnidad = IIf(cDecena = "1", LetrasDecena(2, Val(cUnidad) + 1), "nueve ")
    End Select
    Exit Function

MsgError1:
    MsgBox "Error en Unidades"
End Function





Function FUpper(cCadena As String) As String
Dim Desp As Long
Dim strOut As String
Dim cChar As String
Dim bolUpper As Integer

    bolUpper = False
    FUpper = ""
    strOut = ""
    cCadena = LTrim(cCadena)
    strOut = strOut & UCase(Left(cCadena, 1))
    
    For Desp = 2 To Len(cCadena)
        cChar = Mid(cCadena, Desp, 1)
        If InStr(Separador, cChar) = 0 Then
            strOut = strOut & IIf(bolUpper And UCase(cChar) <> "Y", UCase(cChar), LCase(cChar))
            bolUpper = False
        Else
            bolUpper = True
            strOut = strOut & cChar
        End If
    Next
    FUpper = strOut

End Function



















      
    Function Ordenar_Columna_FlexGrid( _
                    FlexGrid As MSFlexGrid, _
                    ByVal Columna As Integer) As SortSettings
      
        FlexGrid.Visible = False
        FlexGrid.Refresh
          
        If sCol <> Columna Then
            Orden = 1
        ElseIf Orden = 1 Then
            Orden = 2
        Else
            Orden = 1
        End If
          
        'Ordena la columna del FlexGRid según _
         el valor de la variable Orden
        FlexGrid.Sort = Orden
      
        sCol = Columna
          
        'Devuelve a la función el tipo de orden
        Ordenar_Columna_FlexGrid = Orden
          
        FlexGrid.Visible = True
      
    End Function






Public Function Existe(sArchivo As String) As Integer
Existe = Len(Dir$(sArchivo))
DoEvents
End Function






Public Function UsuarioAccesos(FormName As String) As String


    Dim conn As ADODB.Connection
    Dim rsAsignaciones As ADODB.Recordset


    Set conn = New ADODB.Connection
    conn.ConnectionString = Connect
    conn.Open
    
    Set rsAsignaciones = New ADODB.Recordset
    Dim ssql As String
    
    
    'Set Db = OpenDatabase(GertPathCroma(), False, 0, sPass)
    
    '=========================================================================
    'Selccciono el Area de Aceeso en base al sector que va a trabajas
    '=========================================================================
    ' 1 Clientes,
    ' 2 Administracion De Claves
    ' 3 LAboratorios
    ' 4 Listados
    ' 5 Matrices
    ' 6 Metodologias Generales
    ' 7 Metodos
    ' 8 Parmetros
    ' 9 Precios
    '10 Presupuestos
    '11 Protocolos
    '12 Hoja de Laboratorio
    '13 Protocolo Termninado
    '14 Facturacion
    '=========================================================================
    
    Select Case UCase(FormName)
        'Clientes
        Case UCase("frmABMClientes"):
            ssql = "SELECT * FROM UsuariosNiveles WHERE IdAccesosAreas = 1 AND IdUser = " & nIdGLOBAL_ActualUser
        
        Case UCase("frmLabs"):
            ssql = "SELECT * FROM UsuariosNiveles WHERE IdAccesosAreas = 3 AND IdUser = " & nIdGLOBAL_ActualUser
            
        Case UCase("frmMetGen"):
            ssql = "SELECT * FROM UsuariosNiveles WHERE IdAccesosAreas = 6 AND IdUser = " & nIdGLOBAL_ActualUser
        
        Case UCase("frmABMParametros"):
            ssql = "SELECT * FROM UsuariosNiveles WHERE IdAccesosAreas = 8 AND IdUser = " & nIdGLOBAL_ActualUser
        
        Case UCase("frmMetodos"):
            ssql = "SELECT * FROM UsuariosNiveles WHERE IdAccesosAreas = 7 AND IdUser = " & nIdGLOBAL_ActualUser
            
        Case UCase("frmMatrizPresupuesto")
            ssql = "SELECT * FROM UsuariosNiveles WHERE IdAccesosAreas = 10 AND IdUser = " & nIdGLOBAL_ActualUser
        
        Case UCase("Listados")
            ssql = "SELECT * FROM UsuariosNiveles WHERE IdAccesosAreas = 4 AND IdUser = " & nIdGLOBAL_ActualUser
        
        Case UCase("frmVariacionDePrecios")
            ssql = "SELECT * FROM UsuariosNiveles WHERE IdAccesosAreas = 9 AND IdUser = " & nIdGLOBAL_ActualUser
            
        Case UCase("Matrices")
            ssql = "SELECT * FROM UsuariosNiveles WHERE IdAccesosAreas = 5 AND IdUser = " & nIdGLOBAL_ActualUser

        Case UCase("AnalisisTerminado")
            ssql = "SELECT * FROM UsuariosNiveles WHERE IdAccesosAreas = 13 AND IdUser = " & nIdGLOBAL_ActualUser
            
        Case UCase("Protocolos")
            ssql = "SELECT * FROM UsuariosNiveles WHERE IdAccesosAreas = 11 AND IdUser = " & nIdGLOBAL_ActualUser
            
        Case UCase("Facturacion")
            ssql = "SELECT * FROM UsuariosNiveles WHERE IdAccesosAreas = 14 AND IdUser = " & nIdGLOBAL_ActualUser
        
        Case UCase("AdminClaves")
            ssql = "SELECT * FROM UsuariosNiveles WHERE IdAccesosAreas = 2 AND IdUser = " & nIdGLOBAL_ActualUser
    End Select
    
    '=========================================================================
    'Selecciono las prioridades de Aceesos segun el Modulo "Formulario" y el usuario
    '=========================================================================
    'Set rsAsignaciones = Db.OpenRecordset(sSql, dbOpenDynaset)
    
    
    rsAsignaciones.Open ssql, conn, adOpenStatic, adLockOptimistic
    If (rsAsignaciones.BOF And rsAsignaciones.EOF) = False Then
        UsuarioAccesos = rsAsignaciones!Niveles
    Else
        UsuarioAccesos = "000000000"
    End If
    
    rsAsignaciones.Close
    conn.Close
    Set conn = Nothing
    
    
    'sAccesos(1) = "Sin Acceso"
    'sAccesos(2) = "Lectura"
    'sAccesos(3) = "Modificion"
    'sAccesos(4) = "Eliminacion"
    'sAccesos(5) = "Cambio de Estados"
    'sAccesos(6) = "Administracion de Claves"
    'sAccesos(7) = "Generacion de Presupuesto "
    'sAccesos(8) = "Generacion de Protocolos"
    'sAccesos(9) = "Administracion General"


End Function









Public Function CAN_ADMINKEYS(sNiveles As String) As Boolean
    CAN_ADMINKEYS = (Mid(sNiveles, 6, 1) = "1")
End Function


Public Function GetRightNumber(strToScan As String) As String
Dim strResult As String
Dim intPos As Integer

    strResult = ""
    intPos = Len(strToScan)
    While (intPos > 0)
        If (Mid(strToScan, intPos, 1) <> "-") Then
            strResult = Mid(strToScan, intPos, 1) & strResult
            intPos = intPos - 1
        Else
            intPos = 0
        End If
    Wend
    
    GetRightNumber = strResult
End Function

Public Function AccesoA(sNiveles As String, Acceso As TipoAccesos)
    AccesoA = (Mid(sNiveles, Acceso, 1) = "1")
'    SinAcceso = 1
'    Lectura = 2
'    Modificion = 3
'    Eliminacion = 4
'    CambioDeEstados = 5
'    AdministracionDeClaves = 6
'    GeneracionDePresupuesto = 7
'    GeneracionDeProtocolos = 8
'    AdministracionGeneral = 9
End Function

Public Function FechaToAAAAmmdd(fecha) As String
    FechaToAAAAmmdd = "'" & Format(Year(fecha), "0000") & Format(Month(fecha), "00") & Format(Day(fecha), "00") & "'"
End Function


Public Function FToAAAAmmddSP(fecha) As String
    FToAAAAmmddSP = Format(Year(fecha), "0000") & Format(Month(fecha), "00") & Format(Day(fecha), "00")
End Function


Public Function NumSegBas(ByVal v As Variant) As Double
    NumSegBas = 0
    If IsNumeric(v) Then NumSegBas = CDbl(v)
End Function



Public Function ValidarCUIT(ByVal CUIT As String) As Boolean

    Dim Pesos As Variant
    Dim i As Integer
    Dim Suma As Long
    Dim Resto As Integer
    Dim Digito As Integer

    CUIT = Replace$(CUIT, "-", "")

    If Len(CUIT) <> 11 Then Exit Function

    Pesos = Array(5, 4, 3, 2, 7, 6, 5, 4, 3, 2)

    For i = 1 To 10
        Suma = Suma + Val(Mid$(CUIT, i, 1)) * Pesos(i - 1)
    Next i

    Resto = 11 - (Suma Mod 11)

    Select Case Resto
        Case 11
            Digito = 0
        Case 10
            Digito = 9
        Case Else
            Digito = Resto
    End Select

    ValidarCUIT = (Digito = Val(Right$(CUIT, 1)))

End Function





Public Function RegistrarMovimientoCheque( _
        ByVal idCheque As Long, _
        ByVal TipoCheq As Integer, _
        ByVal FechaMov As Date, _
        ByVal IdOperacion As Long, _
        ByVal IdEstado As Integer) As Boolean

    On Error GoTo ErrorHandler
    
    
    Dim conn As ADODB.Connection
    Set conn = New ADODB.Connection
    'Dim rs As ADODB.Recordset
    'Set rs = New ADODB.Recordset
    conn.ConnectionString = Connect
    conn.Open
    
    

    Dim cmd As ADODB.Command
    Set cmd = New ADODB.Command

    With cmd
        Set .ActiveConnection = conn

        .CommandType = adCmdStoredProc
        .CommandText = "sp_Cheq_Mov_Alta"

        .Parameters.Append .CreateParameter("@IdCheque", adInteger, adParamInput, , idCheque)
        .Parameters.Append .CreateParameter("@TipoCheq", adInteger, adParamInput, , TipoCheq)
        .Parameters.Append .CreateParameter("@Fec_Mov", adDate, adParamInput, , FechaMov)
        .Parameters.Append .CreateParameter("@IdOperacion", adInteger, adParamInput, , IdOperacion)
        .Parameters.Append .CreateParameter("@IdEstado", adInteger, adParamInput, , IdEstado)

        .Execute
    End With

    RegistrarMovimientoCheque = True

    Set cmd = Nothing
    conn.Close
    
    Exit Function

ErrorHandler:

    RegistrarMovimientoCheque = False

    MsgBox Err.Description, vbExclamation, "Registrar Movimiento Cheque"

End Function

' Consulta exclusivamente de lectura para los comprobantes vinculados por su clave.
Public Sub MostrarComprobanteFinanciero(ByVal cn As ADODB.Connection, ByVal clase As String, _
    ByVal idcomprobante As Long, ByVal flato As Long)
    
    Dim cmd As ADODB.Command
    Dim rs As ADODB.Recordset
    Dim detalle As String

    On Error GoTo ErrorConsulta
    Set cmd = New ADODB.Command
    Set cmd.ActiveConnection = cn
    cmd.CommandType = adCmdText
    Select Case clase
        Case "RC"
            cmd.CommandText = "SELECT Nrosuc AS Sucursal, NroCompbte AS Numero, Fecha, Nombre AS Entidad, " & _
                "ImpReci AS Importe, Anulado FROM dbo.Ctacte WHERE Id = ? AND flato = ? AND Tipo = 7"
        Case "OP"
            cmd.CommandText = "SELECT NROSUC AS Sucursal, NUMERO AS Numero, FECHA AS Fecha, RAZONSOCIAL AS Entidad, " & _
                "IMPRECI AS Importe, Anulado FROM dbo.altas_de_datos WHERE ID = ? AND FLATO = ? AND TIPO = 7"
        Case Else
            Exit Sub
    End Select
    cmd.Parameters.Append cmd.CreateParameter("Id", adInteger, adParamInput, , idcomprobante)
    cmd.Parameters.Append cmd.CreateParameter("Flato", adInteger, adParamInput, , flato)
    Set rs = cmd.Execute
    If rs.EOF Then
        detalle = "El comprobante ya no se encuentra en este circuito."
    Else
        detalle = clase & " " & TextoComprobanteFinanciero(rs!sucursal) & "-" & TextoComprobanteFinanciero(rs!Numero) & _
            vbCrLf & "Fecha: " & TextoComprobanteFinanciero(rs!fecha) & _
            vbCrLf & "Entidad: " & TextoComprobanteFinanciero(rs!Entidad)
        If Not IsNull(rs!importe) Then detalle = detalle & vbCrLf & "Importe: " & Format$(rs!importe, fmtIMPORTE2)
        If Not IsNull(rs!Anulado) Then detalle = detalle & vbCrLf & "Anulado: " & CStr(rs!Anulado)
    End If
    rs.Close
    MsgBox detalle, vbInformation, "Consulta de comprobante"
    Exit Sub
ErrorConsulta:
    MsgBox Err.Description, vbExclamation, "Consulta de comprobante"
End Sub

Private Function TextoComprobanteFinanciero(ByVal valor As Variant) As String
    If Not IsNull(valor) Then TextoComprobanteFinanciero = CStr(valor)
End Function


Public Function ValidarCondicionVentaNCND( _
        ByVal AsocTipo As Integer, _
        ByVal AsocNroSuc As String, _
        ByVal AsocNroCpte As String, _
        ByVal CondVtaActual As String, _
        ByVal IdCli As Integer) As Boolean
    
    On Error GoTo ErrorHandler
    
    
    Dim conn As ADODB.Connection
    Set conn = New ADODB.Connection
    
    conn.ConnectionString = Connect
    conn.Open
    
    
    Dim rs As ADODB.Recordset
    Dim sql As String
    Dim CondVtaOrigen As String

    ValidarCondicionVentaNCND = False

    sql = " SELECT CondVta " & _
          " FROM CtaCte " & _
          " WHERE Tipo=" & AsocTipo & _
          " AND Nrosuc='" & Trim(AsocNroSuc) & "'" & _
          " AND NroCompbte='" & Trim(AsocNroCpte) & "'" & _
          " AND Autorizado = 1 " & _
          " AND IDcliente = " & IdCli
    
    Set rs = New ADODB.Recordset
    rs.Open sql, conn, adOpenForwardOnly, adLockReadOnly

    If rs.EOF Then
        MsgBox "El comprobante asociado no se encuentra, no esta autorizado,  " & vbCrLf & vbCrLf & _
               "o no coincide con el cliente al que emite el comprobante ", _
               vbExclamation, "Validación"
        ValidarCondicionVentaNCND = True
        Exit Function
    End If

    CondVtaOrigen = Trim$(rs!CondVta & "")

    rs.Close
    Set rs = Nothing

    If UCase$(CondVtaOrigen) <> UCase$(Trim$(CondVtaActual)) Then

        MsgBox "La condición de venta debe coincidir con la del comprobante asociado. " & vbCrLf & vbCrLf & _
               "Comprobante asociado: " & CondVtaOrigen & vbCrLf & _
               "Comprobante actual: " & CondVtaActual, _
               vbExclamation, "Validación"
        
        ValidarCondicionVentaNCND = True
        Exit Function
    End If

    conn.Close
    Exit Function

ErrorHandler:
    conn.Close
    MsgBox Err.Description, vbCritical
    ValidarCondicionVentaNCND = False

End Function


