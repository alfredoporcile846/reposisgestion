VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form FormPRUEBATXT 
   Caption         =   "Form1"
   ClientHeight    =   8115
   ClientLeft      =   6750
   ClientTop       =   2160
   ClientWidth     =   7485
   LinkTopic       =   "Form1"
   ScaleHeight     =   8115
   ScaleWidth      =   7485
   Begin VB.CommandButton Command3 
      Caption         =   "Command3"
      Height          =   975
      Left            =   480
      TabIndex        =   3
      Top             =   1320
      Width           =   735
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Command2"
      Height          =   1215
      Left            =   1800
      TabIndex        =   2
      Top             =   5640
      Width           =   2175
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      Height          =   1095
      Left            =   1800
      TabIndex        =   1
      Top             =   840
      Width           =   2655
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Height          =   1935
      Left            =   1440
      TabIndex        =   0
      Top             =   3000
      Width           =   4095
      _ExtentX        =   7223
      _ExtentY        =   3413
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   65535
      HeadLines       =   1
      RowHeight       =   15
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   ""
         Caption         =   ""
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   11274
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   ""
         Caption         =   ""
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   11274
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "FormPRUEBATXT"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private Function Leer_Txt_con_Ado() As ADODB.Recordset
        
      Dim rs As ADODB.Recordset
      Set rs = New ADODB.Recordset
      Dim conn As ADODB.Connection
      Set conn = New ADODB.Connection
        
      'Cadena de conexión
      conn.Open "DRIVER={Microsoft Text Driver (*.txt; *.csv)};" & _
                  "DBQ=" & App.Path & ";", "", ""
  
      'Ejecutamos el recordset pasandole el archivo de texto en la cláusula From
      rs.Open "select * from [datos#txt]", conn, adOpenStatic, _
                  adLockReadOnly, adCmdText
        
      
      rs.Requery
      If (rs.BOF And rs.EOF) = False Then
        rs.MoveLast
        rs.MoveFirst
        Do While Not rs.EOF
            MsgBox rs.Fields(0)
            rs.MoveNext
        Loop
      End If
      
      
      'eliminamos las variables
      Set Leer_Txt_con_Ado = rs
      Set rs = Nothing
      Set conn = Nothing
End Function
  
Private Sub Command1_Click()
'Le asignamos  el Datasource del datagrid a la función que devuelve el recordset
Set DataGrid1.DataSource = Leer_Txt_con_Ado
End Sub
  
Private Sub Command3_Click()

Dim mivariable As String

'Open "c:\nombres.txt" For Input As #1


Open App.Path & "\DATOS.TXT" For Input As #1

While Not EOF(1)
    Line Input #1, mivariable
    MsgBox mivariable
Wend

Close #1

End Sub

Private Sub Form_Load()
Command1.Caption = " Cargar Txt "
    Call PieDeFormulario(Me)
End Sub

    Private Sub Imprimir(Archivo As String)
      
      
    ' variable para fso
    'Dim Obj_TextStream As Scripting.TextStream
    'Dim Obj_Fso As New Scripting.FileSystemObject
    'Dim Obj_File As File
      
    'Dim Linea_Actual As String
      
       ' Referencia al archivo con GetFile
       'Set Obj_File = Obj_Fso.GetFile(Archivo)
         
       ' Lo abre con OpenAsTextStream
       'Set Obj_TextStream = Obj_File.OpenAsTextStream(ForReading, TristateUseDefault)
         
       ' recorre todo el contenido del fichero
       'Do While Not Obj_TextStream.AtEndOfStream
          ' lee la linea
       '   Linea_Actual = Obj_TextStream.ReadLine
       '   Printer.Print Linea_Actual ' imprime con
       'Loop
         
       'Printer.EndDoc
         
    End Sub
