VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CEmpresas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' =============================================================
' CEmpresas (20261030)
' Carga los datos de la empresa emisora desde la tabla "empresas"
' para reemplazar los valores hardcodeados de la impresion de
' comprobantes en PDF (pyfepdf.bas -> generaPDFfactura).
'
' Uso:  Dim oEmp As CEmpresas
'       Set oEmp = New CEmpresas
'       oEmp.Cargar            ' empresa activa (fila unica por ahora)
'
' Cuando exista multi-empresa real, Cargar recibira el Codigo de
' la empresa activa de una variable global de la aplicacion.
' =============================================================

Private m_Codigo As Long
Private m_RazonSocial As String
Private m_Domicilio As String
Private m_CP As String
Private m_Localidad As String
Private m_Provincia As String
Private m_CUIT As String
Private m_CondIVA As Long
Private m_CondIVAtexto As String
Private m_NroInscripIIB As String
Private m_InicioActividades As String
Private m_Logo As String
Private m_Plantillas As String
Private m_CarpetaSalida As String
Private m_Membrete1 As String
Private m_Membrete2 As String
Private m_Membrete3 As String
Private m_CondCopias As Long
Private m_Conexion As String
Private m_persona_ref As String
Private m_ImagenTapa As String

Private m_telefono As String
Private m_tipoFC As Integer
Private m_web As String
Private m_mail As String


' ------------------------------------------------------------
' Carga la empresa desde la base.
' Codigo = 0 -> la empresa activa (hoy: la unica fila de empresas).
' ------------------------------------------------------------
Public Sub Cargar(Optional codigo As Long = 0)

Dim rs As ADODB.Recordset
Dim conn2 As ADODB.Connection
Dim sSQL As String

    Set conn2 = New ADODB.Connection
    conn2.ConnectionString = Connect
    conn2.Open

    sSQL = "SELECT * FROM empresas"
    If codigo > 0 Then
        sSQL = sSQL & " WHERE Codigo = " & codigo
    End If

    Set rs = New ADODB.Recordset
    rs.Open sSQL, conn2, adOpenStatic, adLockReadOnly

    If (rs.BOF And rs.EOF) = False Then
        m_Codigo = Val(rs!codigo & "")
        m_RazonSocial = rs!txt_RazonSocial & ""
        m_Domicilio = rs!txt_Domicilo & ""
        m_CP = rs!txt_CP & ""
        m_Localidad = rs!txt_Localidad & ""
        m_Provincia = rs!txt_Provincia & ""
        m_CUIT = rs!txt_CUIT & ""
        m_CondIVA = Val(rs!CondIVA & "")
        m_CondIVAtexto = TextoCondIVA(m_CondIVA)
        m_NroInscripIIB = rs!txt_NroInscripIIB & ""

        If IsNull(rs!fec_IniActividades) Then
            m_InicioActividades = ""
        Else
            m_InicioActividades = Format(rs!fec_IniActividades, "mm/yyyy")
        End If
        
        m_ImagenTapa = rs!txt_tapa & ""
        m_Logo = rs!txt_Logo & ""
        m_Plantillas = rs!txt_Plantillas & ""
        m_CarpetaSalida = rs!txt_CarpetaSalida & ""
        m_Membrete1 = rs!txt_Membrete1 & ""
        m_Membrete2 = rs!txt_Membrete2 & ""
        m_Membrete3 = rs!txt_Membrete3 & ""
        m_persona_ref = rs!txt_persona_ref & ""
        m_CondCopias = Val(rs!CondCopias & "")
        m_telefono = rs!txt_telefono & ""
        m_tipoFC = rs!tipo_fc
        m_web = rs!txt_Web & ""
        m_mail = rs!txt_mail & ""
        
        If m_CondCopias <= 0 Then m_CondCopias = 2   ' legacy: original + duplicado
        
        'm_Conexion = rs!txt_Conexion & ""
    Else
        Err.Raise vbObjectError + 5001, , "No hay ninguna empresa cargada en la tabla empresas"
    End If

    rs.Close
    Set rs = Nothing
    conn2.Close
    Set conn2 = Nothing

End Sub

' ------------------------------------------------------------
' CondIVA (codigo de empresas, mismo catalogo que clientes):
' 0 Consumidor Final / 1 Responsable Inscripto / 2 No Inscripto
' 3 Exento / 4 Resp. Monotributo / 5 Liberado
' ------------------------------------------------------------
Private Function TextoCondIVA(Cod As Long) As String

    Select Case Cod
        Case 0
            TextoCondIVA = "IVA Consumidor Final"
        Case 1
            TextoCondIVA = "IVA Responsable Inscripto"
        Case 2
            TextoCondIVA = "IVA Responsable No Inscripto"
        Case 3
            TextoCondIVA = "IVA Exento"
        Case 4
            TextoCondIVA = "IVA Responsable Monotributo"
        Case 5
            TextoCondIVA = "IVA Liberado"
        Case Else
            TextoCondIVA = ""
    End Select

End Function

' CUIT solo numeros (para PyFEPDF.CUIT, que no lleva guiones)
Public Function CuitSinGuiones() As String
    CuitSinGuiones = Replace(m_CUIT, "-", "")
End Function

' Nro de inscripcion IIBB con formato XX-XXXXXXXX-X
' (la base lo trae sin guiones: 30711541795 -> 30-71154179-5)
Public Function IIBBFormateado() As String

    If InStr(m_NroInscripIIB, "-") > 0 Then
        IIBBFormateado = m_NroInscripIIB     ' ya viene formateado
    ElseIf Len(m_NroInscripIIB) = 11 Then
        IIBBFormateado = Left$(m_NroInscripIIB, 2) & "-" & Mid$(m_NroInscripIIB, 3, 8) & "-" & Right$(m_NroInscripIIB, 1)
    Else
        IIBBFormateado = m_NroInscripIIB
    End If

End Function

' Domicilio completo para el membrete, mismo formato que el legacy:
' "DOMICILIO - (CP) - LOCALIDAD - PROVINCIA"
Public Function DomicilioCompleto() As String

Dim s As String

    s = Trim$(m_Domicilio)
    If Trim$(m_CP) <> "" Then
        s = s & " - (" & Trim$(m_CP) & ")"
    End If
    s = s & " - " & Trim$(m_Localidad) & " - " & Trim$(m_Provincia)
    DomicilioCompleto = s

End Function

Public Property Get codigo() As Long
    codigo = m_Codigo
End Property

Public Property Get RazonSocial() As String
    RazonSocial = m_RazonSocial
End Property

Public Property Get Domicilio() As String
    Domicilio = m_Domicilio
End Property

Public Property Get CP() As String
    CP = m_CP
End Property

Public Property Get Localidad() As String
    Localidad = m_Localidad
End Property

Public Property Get Provincia() As String
    Provincia = m_Provincia
End Property

Public Property Get CUIT() As String
    CUIT = m_CUIT
End Property

Public Property Get CondIVA() As Long
    CondIVA = m_CondIVA
End Property

Public Property Get CondIVATexto() As String
    CondIVATexto = m_CondIVAtexto
End Property

Public Property Get NroInscripIIB() As String
    NroInscripIIB = m_NroInscripIIB
End Property

Public Property Get InicioActividades() As String
    InicioActividades = m_InicioActividades
End Property

Public Property Get Logo() As String
    Logo = m_Logo
End Property

Public Property Get Plantillas() As String
    Plantillas = m_Plantillas
End Property

Public Property Get CarpetaSalida() As String
    CarpetaSalida = m_CarpetaSalida
End Property

Public Property Get Membrete1() As String
    Membrete1 = m_Membrete1
End Property

Public Property Get Membrete2() As String
    Membrete2 = m_Membrete2
End Property

Public Property Get Membrete3() As String
    Membrete3 = m_Membrete3
End Property

Public Property Get CondCopias() As Long
    CondCopias = m_CondCopias
End Property

Public Property Get conexion() As String
    conexion = m_Conexion
End Property

Public Property Get persona_ref() As String
    persona_ref = m_persona_ref
End Property

Public Property Get ImagenTapa() As String
    ImagenTapa = m_ImagenTapa
End Property

Public Property Get telefono() As String
    telefono = m_telefono
End Property

Public Property Get tipoFC() As String
    tipoFC = m_tipoFC
End Property

Public Property Get web() As String
    web = m_web
End Property

Public Property Get mail() As String
    mail = m_mail
End Property

