Attribute VB_Name = "LoadUser"
Option Explicit

Dim conn As New ADODB.Connection

Public strGLOBAL_ActualUser As String
Public nIdGLOBAL_ActualUser As Long
Public nIdGLOBAL_ActualPuesto As Long
Public strGLOBAL_ActualPuesto As String
Public dGLOBAL_Entrada As Date
Public strGLOBAL_Empresa As String
Public nIdGLOBAL_CODEmpresa As Long





Sub IncorporarUsuarioEnCurso(lIngresar As Boolean, sUsuario As String)

' Sesiones en UsuariosEnElSistema, una fila por IdUser.
' sUsuario se mantiene en la firma por compatibilidad; el dato real
' sale de los globals seteados en el login.

Dim sql As String

    If Principal.lblflato.BorderStyle = 0 Then
        conn.ConnectionString = Connect
    Else
        conn.ConnectionString = ConnectPRUEBA
    End If
    conn.Open

    If lIngresar Then
        If nIdGLOBAL_ActualUser <= 0 Then
            conn.Close
            Exit Sub
        End If
        sql = " SELECT IdUser From UsuariosEnElSistema WHERE IdUser = " & nIdGLOBAL_ActualUser

        Dim rs As New ADODB.Recordset
        Set rs = New ADODB.Recordset
        rs.Open sql, conn, adOpenDynamic, adLockOptimistic

        If (rs.BOF And rs.EOF) Then
            Dim sUser As String
            sUser = Replace(strGLOBAL_ActualUser, Chr(39), Chr(39) & Chr(39))
            rs.Close
            sql = " INSERT INTO UsuariosEnElSistema (IdUser, IdPuesto, Usuario, Entrada) VALUES (" & nIdGLOBAL_ActualUser & ", " & nIdGLOBAL_ActualPuesto & ", '" & sUser & "', GETDATE())"
            conn.Execute sql
        Else
            rs.Close
            sql = " UPDATE UsuariosEnElSistema SET IdPuesto = " & nIdGLOBAL_ActualPuesto & _
                  ", Entrada = GETDATE() WHERE IdUser = " & nIdGLOBAL_ActualUser
            conn.Execute sql
        End If
    Else
        sql = " DELETE FROM UsuariosEnElSistema WHERE IdUser = " & nIdGLOBAL_ActualUser
        conn.Execute sql
    End If

    conn.Close

End Sub


' Caption estandar de los formularios:
' NombreDelFormulario - Empresa - Usuario (Puesto) - Hora de ingreso
Sub PieDeFormulario(frm As Form)

    If strGLOBAL_ActualUser = "" Then Exit Sub   ' antes del login no hace nada

    'frm.Caption = frm.Name
    If Trim$(strGLOBAL_Empresa) <> "" Then
        frm.Caption = frm.Caption & " - " & strGLOBAL_Empresa
    End If
    frm.Caption = frm.Caption & " - " & strGLOBAL_ActualUser & " (" & strGLOBAL_ActualPuesto & ")"
    If dGLOBAL_Entrada <> 0 Then
        frm.Caption = frm.Caption & " - " & Format(dGLOBAL_Entrada, "dd/mm/yyyy hh:nn")
    End If

End Sub



Function CodificarClave(txtClave As String) As String
Dim Desp, nMax As Long
Dim txtOut As String
Dim strTemp As String
Dim Ascii As Long
Dim AsciiLo, AsciiHi As Long
   
    txtClave = RTrim(txtClave)
    nMax = Len(txtClave)
    txtOut = ""
    For Desp = 1 To nMax
        Ascii = Asc(Mid(txtClave, Desp, 1))
        Ascii = Ascii * Ascii
        AsciiLo = Ascii And &HFF
        AsciiHi = (Ascii And &HFF00) / &HFF
        txtOut = txtOut & Chr(AsciiLo) & Chr(AsciiHi)
    Next
    CodificarClave = txtOut
End Function



