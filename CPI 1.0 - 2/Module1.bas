Attribute VB_Name = "Module1"
Option Explicit
'vairaveis
Public Conn As New ADODB.Connection
Public Comando As New ADODB.Command
Public rsdyn As ADODB.Recordset
Public caminho As String
Public Nivel As String


Public Sub AbreConexao()
Dim caminho As String
Dim Conteudo As String

caminho = App.Path & "\SGDB\BD_CPI.mdb"

On Error GoTo erro

    Open caminho For Input As #1
    Line Input #1, Conteudo
    Close #1
    
    If Conteudo = "" Then
        MsgBox "Banco de dados não conectado! Verifique o nome do servidor", vbCritical, "Atenção!"
        Exit Sub
    End If
'On Error GoTo erro

    'Open Caminho For Input As #1
    'Line Input #1, Conteudo
    'Close #1
    
    'If Conteudo = "" Then
        'MsgBox "Banco de dados não conectado! Verifique o nome do servidor", vbCritical, "Atenção!"
        'Exit Sub
    'End If
    
    'Conn.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Persist Security Info=False;Data Source=" & Caminho & ";Jet OLEDB:Database password=faulimg141187"

    Conn.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Persist Security Info=False;Data Source=" & caminho & ";Jet OLEDB:Database password=giba141187"
    'Conexao.ConnectionString = "Provider=SQLOLEDB.1;Integrated Security=SSPI;Persist Security Info=False;Initial Catalog=bd_;Data Source=" & Conteudo & ""

erro:

    If Err.Number Then
                                            
         MsgBox "erro : " & Err.Description, vbCritical, "ATENÇÃO!"
                 
         Exit Sub
    End If

Conn.Open
End Sub


Public Sub FechaConexao()
Conn.Close
End Sub


