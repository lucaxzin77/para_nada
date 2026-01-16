VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmSaidaProduto 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "RELATÓRIO SAÍDA MATERIAL TREFILADO"
   ClientHeight    =   9720
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   10245
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9720
   ScaleWidth      =   10245
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command1 
      Caption         =   "&Consulta box"
      Height          =   375
      Left            =   9120
      TabIndex        =   4
      Top             =   120
      Width           =   1095
   End
   Begin VB.CommandButton btnConsLote 
      Caption         =   "&Consulta Lote"
      Height          =   375
      Left            =   8040
      TabIndex        =   5
      Top             =   120
      Width           =   1095
   End
   Begin VB.TextBox Text1 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   2520
      TabIndex        =   2
      Top             =   120
      Width           =   1335
   End
   Begin VB.CommandButton btnCA60 
      Caption         =   "&Consultar"
      Height          =   375
      Left            =   4080
      TabIndex        =   1
      Top             =   120
      Width           =   1095
   End
   Begin MSFlexGridLib.MSFlexGrid grade 
      Height          =   9135
      Left            =   0
      TabIndex        =   0
      Top             =   480
      Width           =   10215
      _ExtentX        =   18018
      _ExtentY        =   16113
      _Version        =   393216
      Cols            =   8
      FixedCols       =   0
      SelectionMode   =   1
      AllowUserResizing=   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Eras Demi ITC"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Digite o Nº do pedido"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   120
      TabIndex        =   3
      Top             =   120
      Width           =   2775
   End
End
Attribute VB_Name = "frmSaidaProduto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Sub GradeProdutos()
Dim sql As String
Dim rs, rt, rg, rf, rj As New ADODB.Recordset

grade.Rows = 2

grade.TextMatrix(1, 0) = ""
grade.TextMatrix(1, 1) = ""
grade.TextMatrix(1, 2) = ""
grade.TextMatrix(1, 3) = ""
grade.TextMatrix(1, 4) = ""
grade.TextMatrix(1, 5) = ""
grade.TextMatrix(1, 6) = ""
grade.TextMatrix(1, 7) = ""


'GRADE
grade.ColAlignment(0) = 3
grade.TextMatrix(0, 0) = "Pedido"

grade.ColAlignment(1) = 3
grade.TextMatrix(0, 1) = "Data"

grade.ColAlignment(2) = 3
grade.TextMatrix(0, 2) = "Bobina"

grade.ColAlignment(3) = 3
grade.TextMatrix(0, 3) = "Lote"
grade.TextMatrix(0, 4) = ""
grade.TextMatrix(0, 5) = ""
grade.TextMatrix(0, 6) = ""
grade.TextMatrix(0, 7) = ""


'TAMANHO GRADE
grade.ColWidth(0) = 2000
grade.ColWidth(1) = 2000
grade.ColWidth(2) = 2000
grade.ColWidth(3) = 2000
grade.ColWidth(4) = 0
grade.ColWidth(5) = 0
grade.ColWidth(6) = 0
grade.ColWidth(7) = 0

AbreConexao

Comando.ActiveConnection = Conn

Comando.CommandType = adCmdText

Comando.CommandText = "Select codEstoque,numPedido,data FROM RASTREIO_PEDIDO WHERE numpedido='" & Me.Text1.Text & "'"
'Comando.CommandText = "SELECT ENTRADA_ESTOQUE.*, LOCAL_ESTOQUE.cod FROM ENTRADA_ESTOQUE INNER JOIN LOCAL_ESTOQUE ON ENTRADA_ESTOQUE.CodLocalEstoque = LOCAL_ESTOQUE.Cod WHERE LOCAL_ESTOQUE.idCategoria=" & Int(Me.txtCod.Text) & " Order by LOCAL_ESTOQUE.cod,LOCAL_ESTOQUE.localizacaoEstoque"
'Group by codigo"

Set rs = Comando.Execute

If rs.EOF And rs.BOF Then
    FechaConexao
    Exit Sub
    
    grade.Rows = 2
    
    grade.TextMatrix(1, 0) = ""
    grade.TextMatrix(1, 1) = ""
    grade.TextMatrix(1, 2) = ""
    grade.TextMatrix(1, 3) = ""
    grade.TextMatrix(1, 4) = ""
    grade.TextMatrix(1, 5) = ""
    grade.TextMatrix(1, 6) = ""
    grade.TextMatrix(1, 7) = ""
    

Else
    Do While Not rs.EOF
            
        Comando.CommandText = "Select * FROM ENTRADA_ESTOQUE2 Where cod=" & Int(rs!codEstoque) & " "           'Group by codigo"
        Set rt = Comando.Execute
        
        Comando.CommandText = "Select * FROM PRODUTO_ACABADO Where cod=" & Int(rt!idproduto) & " order by cod"           'Group by codigo"
        Set rf = Comando.Execute
                
        If (rf!idCategoria) = 2 Then
            grade.TextMatrix(grade.Rows - 1, 0) = rs!numPedido
            grade.TextMatrix(grade.Rows - 1, 1) = rs!Data
            grade.TextMatrix(grade.Rows - 1, 2) = rt!bobina
            grade.TextMatrix(grade.Rows - 1, 3) = rt!corrida
            grade.Rows = grade.Rows + 1
        End If
        
        rs.MoveNext
    Loop
End If

FechaConexao
End Sub

Private Sub btnCA60_Click()
GradeProdutos
End Sub

Private Sub btnConsLote_Click()
frmControlePeso.Show
End Sub

Private Sub Command1_Click()
frmConsBox.Show
End Sub
