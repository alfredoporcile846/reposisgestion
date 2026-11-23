Attribute VB_Name = "Buscarfiles"
 Option Explicit
      
Public Declare Function ShellExecute Lib "shell32.dll" _
    Alias "ShellExecuteA" ( _
    ByVal hwnd As Long, _
    ByVal lpOperation As String, _
    ByVal lpFile As String, _
    ByVal lpParameters As String, _
    ByVal lpDirectory As String, _
    ByVal nShowCmd As Long) As Long
      
      
      
    '***************************************************************************
    '*  Codigo fuente del módulo bas
    '***************************************************************************
      
      
      
    'Declaraciones del Api
    '------------------------------------------------------------------------------
      
    'Esta función busca el primer archivo de un Dir
    Private Declare Function FindFirstFile Lib "kernel32" Alias "FindFirstFileA" ( _
        ByVal lpFileName As String, _
        lpFindFileData As WIN32_FIND_DATA) As Long
      
    'Esta el siguiente archivo o directorio
    Private Declare Function FindNextFile Lib "kernel32" Alias "FindNextFileA" ( _
        ByVal hFindFile As Long, _
        lpFindFileData As WIN32_FIND_DATA) As Long
      
    Private Declare Function GetFileAttributes Lib "kernel32" Alias "GetFileAttributesA" ( _
        ByVal lpFileName As String) As Long
      
    'Esta cierra el Handle de búsqueda
    Private Declare Function FindClose Lib "kernel32" (ByVal hFindFile As Long) As Long
    
    
    
    
    Const MAX_PATH = 260
    Const MAXDWORD = &HFFFF
    Const INVALID_HANDLE_VALUE = -1
 
    
    
    Private Type FILETIME
        dwLowDateTime As Long
        dwHighDateTime As Long
    End Type

    
    
    
    
    Private Type WIN32_FIND_DATA
        dwFileAttributes As Long
        ftCreationTime As FILETIME
        ftLastAccessTime As FILETIME
        ftLastWriteTime As FILETIME
        nFileSizeHigh As Long
        nFileSizeLow As Long
        dwReserved0 As Long
        dwReserved1 As Long
        cFileName As String * MAX_PATH
        cAlternate As String * 14
    End Type

    
    
    
    
    
Function FindFilesAPI22(Path As String, SearchStr As String) As Boolean

Dim hSearch As Long
Dim WFD As WIN32_FIND_DATA
Dim Cont As Long

hSearch = FindFirstFile(Path & SearchStr, WFD)

If hSearch <> INVALID_HANDLE_VALUE Then
    FindFilesAPI22 = True
    Cont = FindClose(hSearch)
Else
    FindFilesAPI22 = False
    Cont = FindClose(hSearch)
End If
      
            


End Function


    
    
    
    
    
    
    
    
    
    
    
    
    
    
    
    
    
    
    
      
      

