Attribute VB_Name = "ModVarios"
Option Explicit

Public cnn As New ADODB.Connection
Public rs As New ADODB.Recordset
Public oEmpp As CEmpresas



Sub CargarDataGrid(dg As DataGrid)
    dg.MarqueeStyle = dbgHighlightRow
    Set dg.DataSource = rs
    dg.Refresh
End Sub

Sub Desconectar()
    On Local Error Resume Next
    rs.Close
    Set rs = Nothing
    cnn.Close
    Set cnn = Nothing
End Sub





