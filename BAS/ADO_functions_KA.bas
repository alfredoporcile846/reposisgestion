Attribute VB_Name = "ADO_functions_KA"
Option Explicit

Global Const MODIFICAR = 0
Global Const ALTA = 1
Global Const BAJA = 2

Global Const GUARDAR = 3
Global Const cancelar = 4

Global Const MOVFIRST = 5
Global Const MOVPREV = 6
Global Const MOVNEXT = 7
Global Const MOVLAST = 8


'CONSTENTES DE CONEXION
'= " & App.Path & "\tejada.mdb;
'Global Const sPathBase = "S:\bases\"
'Global Const sBaseSolicitudes = sPathBase & "base.mdb"

'Global sPathBase As String
'0;Data Source= " & App.Path & "\tejada.m
'sPathBase = App.Path
'Global Const sBaseSolicitudes = sPathBase & "\tejada.mdb"
'Global Const sConBDSolicitudes = "Provider=Microsoft.Jet.OLEDB.4.0;" & _
                                 "Data Source=" & sBaseSolicitudes & ";" & _
                                 "Persist Security Info=False"



'Source=S:\PQS\PruebaPQS.mdb;Persist

Global Const sPathBase2 = "S:\PQS\"

Global Const sBaseSolicitudes2 = sPathBase2 & "PruebaPQS.mdb"

Global Const sConBDSolicitudes = "Provider=Microsoft.Jet.OLEDB.4.0;" & _
                                 "Data Source=" & sBaseSolicitudes2 & ";" & _
                                 "Persist Security Info=False"




'FUNCIONES
Function ADOFirst(adc As ADODB.Recordset) As Boolean
    With adc
        If Not .BOF Then
            .MoveFirst
        End If
    End With
    ADOFirst = True
End Function

Function ADOLast(adc As ADODB.Recordset) As Boolean
    With adc
        If Not .EOF Then
            .MoveLast
        End If
    End With
    ADOLast = True
End Function

Function ADOPrev(adc As ADODB.Recordset) As Boolean
    With adc
        If Not .BOF Then
            .MovePrevious
            If .BOF Then .MoveFirst
        End If
    End With
    ADOPrev = True
End Function

Function ADONext(adc As ADODB.Recordset) As Boolean
    With adc
        If Not .EOF Then
            .MoveNext
            If .EOF Then .MoveLast
        End If
    End With
    ADONext = True
End Function

Function ADOEdit(adc As ADODB.Recordset) As Boolean
On Error GoTo UnError
    With adc
        '.edit
    End With
    ADOEdit = True
    Exit Function

UnError:
    ADOEdit = False
End Function

Function ADODel(adc As ADODB.Recordset) As Boolean
On Error GoTo UnError
    With adc
        .Delete adAffectCurrent
    End With
    ADODel = True
    Exit Function

UnError:
    ADODel = False
End Function

Function ADONew(adc As ADODB.Recordset) As Boolean
On Error GoTo UnError
    With adc
        .AddNew
    End With
    ADONew = True
    Exit Function
    
UnError:
    ADONew = False
End Function

Function ADOSave(adc As ADODB.Recordset) As Boolean
On Error GoTo UnError
    With adc
        .Update
    End With
    ADOSave = True
    Exit Function

UnError:
    MsgBox Err.Description, vbCritical, "Atencion"
    ADOSave = False
End Function

Function ADOCancel(adc As ADODB.Recordset) As Boolean
On Error GoTo UnError
    With adc
        .CancelUpdate
    End With
    ADOCancel = True
    Exit Function

UnError:
    'MsgBox Err.Description
    ADOCancel = False
End Function

Public Function ADOFind(adc As ADODB.Recordset, sCriterio As String) As Boolean
    With adc
        .MoveFirst
        .Find sCriterio
        ADOFind = ((Not .EOF) And (Not .BOF))
    End With
End Function


Function FechaToMMDDAAAA(Fecha) As String
    FechaToMMDDAAAA = "#" & Format(Month(Fecha), "00") & "/" & Format(Day(Fecha), "00") & "/" & Format(Year(Fecha), "0000") & "#"
End Function
