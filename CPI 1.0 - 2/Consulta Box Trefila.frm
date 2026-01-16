VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmConsBox1 
   Caption         =   "RELATÓRIO PRODUTO ACABADO"
   ClientHeight    =   8820
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   11610
   LinkTopic       =   "Form1"
   ScaleHeight     =   8820
   ScaleWidth      =   11610
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btnImprimir 
      Caption         =   "&Imprimir"
      Height          =   375
      Left            =   120
      TabIndex        =   20
      Top             =   7320
      Width           =   1335
   End
   Begin VB.OptionButton Option4 
      BackColor       =   &H00C0C0C0&
      Caption         =   "Consulta total de produtos no estoque"
      Height          =   375
      Left            =   120
      TabIndex        =   5
      Top             =   120
      Width           =   4815
   End
   Begin VB.OptionButton Option3 
      BackColor       =   &H00C0C0C0&
      Caption         =   "Consulta por categoria estoque"
      Height          =   375
      Left            =   5640
      TabIndex        =   4
      Top             =   600
      Visible         =   0   'False
      Width           =   4815
   End
   Begin VB.OptionButton Option2 
      BackColor       =   &H00C0C0C0&
      Caption         =   "Consulta por nome local estoque"
      Height          =   375
      Left            =   5640
      TabIndex        =   3
      Top             =   120
      Width           =   4935
   End
   Begin VB.ComboBox cboProduto 
      Height          =   315
      Left            =   120
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   1320
      Width           =   5535
   End
   Begin VB.OptionButton Option1 
      BackColor       =   &H00C0C0C0&
      Caption         =   "Consulta por produto"
      Height          =   285
      Left            =   120
      TabIndex        =   1
      Top             =   600
      Value           =   -1  'True
      Width           =   3375
   End
   Begin VB.TextBox txtRomaneio 
      Height          =   405
      Left            =   8640
      TabIndex        =   0
      Top             =   1080
      Visible         =   0   'False
      Width           =   1695
   End
   Begin MSFlexGridLib.MSFlexGrid grade 
      Height          =   5295
      Left            =   0
      TabIndex        =   6
      Top             =   1800
      Width           =   14295
      _ExtentX        =   25215
      _ExtentY        =   9340
      _Version        =   393216
      Cols            =   9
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
   Begin VB.Shape Shape1 
      BackColor       =   &H000000C0&
      BackStyle       =   1  'Opaque
      BorderStyle     =   0  'Transparent
      Height          =   255
      Left            =   0
      Top             =   8400
      Width           =   1215
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "bobina baixada do estoque"
      Height          =   375
      Left            =   1320
      TabIndex        =   19
      Top             =   8400
      Width           =   4815
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "ESCOLHA O PRODUTO"
      Height          =   375
      Left            =   120
      TabIndex        =   18
      Top             =   1080
      Width           =   7455
   End
   Begin VB.Label lblCodProduto 
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   8400
      TabIndex        =   17
      Top             =   1320
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label20 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "PESO TOTAL CADASTRADO:"
      Height          =   375
      Left            =   6240
      TabIndex        =   16
      Top             =   7800
      Width           =   3615
   End
   Begin VB.Label lblPesoReal 
      Caption         =   "0"
      ForeColor       =   &H00800000&
      Height          =   495
      Left            =   9960
      TabIndex        =   15
      Top             =   7800
      Width           =   2055
   End
   Begin VB.Label lblPesoTotal1 
      Caption         =   "0"
      ForeColor       =   &H00800000&
      Height          =   495
      Left            =   9960
      TabIndex        =   14
      Top             =   7320
      Width           =   2055
   End
   Begin VB.Label Label6 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "SALDO ESTOQUE:"
      Height          =   375
      Left            =   7440
      TabIndex        =   13
      Top             =   7320
      Width           =   2415
   End
   Begin VB.Label lblRolo1 
      Alignment       =   2  'Center
      Caption         =   "0"
      ForeColor       =   &H00800000&
      Height          =   495
      Left            =   4680
      TabIndex        =   12
      Top             =   7320
      Width           =   1695
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "SALDO QTDE. BOBINAS:"
      Height          =   375
      Left            =   120
      TabIndex        =   11
      Top             =   7320
      Width           =   4455
   End
   Begin VB.Label lblTipoAco 
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   9120
      TabIndex        =   10
      Top             =   1320
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label4 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "QTDE. BOBINAS  CADASTRADA:"
      Height          =   375
      Left            =   120
      TabIndex        =   9
      Top             =   7800
      Width           =   4455
   End
   Begin VB.Label lblQtdeBobina 
      Alignment       =   2  'Center
      Caption         =   "0"
      ForeColor       =   &H00800000&
      Height          =   495
      Left            =   4680
      TabIndex        =   8
      Top             =   7800
      Width           =   1695
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Clique 2 vezes na bobina para baixar do estoque"
      ForeColor       =   &H000000C0&
      Height          =   615
      Left            =   10800
      TabIndex        =   7
      Top             =   1200
      Width           =   3495
   End
End
Attribute VB_Name = "frmConsBox1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnImprimir_Click()
Impressao
End Sub

Private Sub cboProduto_Change()
grade.Clear
grade.Row = 2

If Me.Option1.Value = True Then
    BuscaCodLocalEstoque
    GradeProdutos
ElseIf Me.Option2.Value = True Then
    BuscaCodLocalEstoque1
    GradeProdutos1
ElseIf Me.Option3.Value = True Then
    BuscaCodLocalEstoque2
    GradeProdutos2
End If
End Sub

Private Sub cboProduto_DropDown()
grade.Clear

If Me.Option1.Value = True Then
    BuscaLocalEstoque
    BuscaCodLocalEstoque
    GradeProdutos
ElseIf Me.Option2.Value = True Then
    BuscaLocalEstoque1
    BuscaCodLocalEstoque1
    GradeProdutos1
ElseIf Me.Option3.Value = True Then
    BuscaLocalEstoque2
    BuscaCodLocalEstoque2
    GradeProdutos2
End If
End Sub

Public Sub cboProduto_LostFocus()
grade.Clear

If Me.Option1.Value = True Then
    BuscaCodLocalEstoque
    GradeProdutos
ElseIf Me.Option2.Value = True Then
    BuscaCodLocalEstoque1
    GradeProdutos1
ElseIf Me.Option3.Value = True Then
    BuscaCodLocalEstoque2
    GradeProdutos2
End If
End Sub


Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = (13) Then SendKeys "{tab}"
KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub BuscaLocalEstoque()
'abre
Dim sql As String
Dim rs As New ADODB.Recordset

Me.cboProduto.Clear

AbreConexao

Comando.ActiveConnection = Conn

Comando.CommandText = "Select * FROM PRODUTO_ACABADO " 'Group by codigo"

Set rs = Comando.Execute

If rs.EOF And rs.BOF Then
    FechaConexao
    Exit Sub
Else
    Do While Not rs.EOF
    
        Me.cboProduto.AddItem (rs!descricao)
                        
        rs.MoveNext
    Loop
End If
FechaConexao
End Sub

Private Sub BuscaCodLocalEstoque()
'abre
Dim sql As String
Dim rs As New ADODB.Recordset

'Me.cboMovimentacao.Clear

AbreConexao

Comando.ActiveConnection = Conn

Comando.CommandText = "Select * FROM PRODUTO_ACABADO WHERE descricao='" & Me.cboProduto.Text & "'"     'Group by codigo"

Set rs = Comando.Execute

If rs.EOF And rs.BOF Then
    FechaConexao
    Exit Sub
Else
    
    Me.lblCodProduto.Caption = (rs!cod)
                       
End If

FechaConexao
End Sub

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
grade.FormatString = "<|<|<|<|<|<|<"
grade.TextMatrix(0, 0) = "ID.PROD."
grade.TextMatrix(0, 1) = "DESCRIÇÃO"
grade.TextMatrix(0, 2) = "BOBINA"
grade.TextMatrix(0, 3) = "CORRIDA"
grade.TextMatrix(0, 4) = "CARBONO%"
grade.TextMatrix(0, 5) = "PESO ETIQUETA"
grade.TextMatrix(0, 6) = "SALDO ESTOQUE"
grade.TextMatrix(0, 7) = "LOCAL ESTOQUE"


'TAMANHO GRADE
grade.ColWidth(0) = 900
grade.ColWidth(1) = 3000
grade.ColWidth(2) = 1200
grade.ColWidth(3) = 1400
grade.ColWidth(4) = 1400
grade.ColWidth(5) = 1600
grade.ColWidth(6) = 1600
grade.ColWidth(7) = 2800

AbreConexao

Comando.ActiveConnection = Conn

Comando.CommandText = "Select * FROM ENTRADA_ESTOQUE2 Where idProduto=" & Int(Me.lblCodProduto.Caption) & " AND isnull(finaliza) Order by corrida "                 'Group by codigo"

Set rs = Comando.Execute

If rs.EOF And rs.BOF Then
    FechaConexao
        
    grade.Rows = 2
    
    grade.TextMatrix(1, 0) = ""
    grade.TextMatrix(1, 1) = ""
    grade.TextMatrix(1, 2) = ""
    grade.TextMatrix(1, 3) = ""
    grade.TextMatrix(1, 4) = ""
    grade.TextMatrix(1, 5) = ""
    grade.TextMatrix(1, 6) = ""
    grade.TextMatrix(1, 7) = ""
    
    Me.lblRolo1.Caption = 0
    Me.lblQtdeBobina.Caption = 0
    Me.lblPesoReal.Caption = 0
    Me.lblPesoTotal1.Caption = 0
    
    Exit Sub
Else
    Do While Not rs.EOF
    
    If IsNull(rs!finaliza) Then
    
        grade.TextMatrix(grade.Rows - 1, 0) = rs!idproduto
        
        Comando.CommandText = "Select * FROM PRODUTO_ACABADO Where cod=" & Int(rs!idproduto) & " "           'Group by codigo"
        Set rt = Comando.Execute
        
        grade.TextMatrix(grade.Rows - 1, 1) = rt!descricao
        
        grade.TextMatrix(grade.Rows - 1, 2) = rs!bobina
        
        grade.TextMatrix(grade.Rows - 1, 3) = rs!corrida
        
        grade.TextMatrix(grade.Rows - 1, 4) = Format(rs!carbono, "#0.00")
        
        grade.TextMatrix(grade.Rows - 1, 5) = Format(rs!pesoEtiqueta, "##,#0.00")
        
        'grade.TextMatrix(grade.Rows - 1, 6) = Format(rs!pesoReal, "##,#0.00")
        
        If rs!finaliza = "1" Then
            grade.TextMatrix(grade.Rows - 1, 6) = 0
        Else
            grade.TextMatrix(grade.Rows - 1, 6) = Format(CDbl(rs!pesoEtiqueta) - CDbl(rs!SaldoEstoque), "##,#0.00")
        End If
        
        Comando.CommandText = "Select * FROM LOCAL_ESTOQUE2 Where cod=" & Int(rs!codLocalEstoque) & " "           'Group by codigo"
        Set rg = Comando.Execute
        
        grade.TextMatrix(grade.Rows - 1, 7) = Format(rg!localizacaoEstoque)
        
        grade.TextMatrix(grade.Rows - 1, 8) = Format(rs!cod)
        
        
        grade.Rows = grade.Rows + 1
            
        Else
           
        End If
            
        
        
        
        rs.MoveNext
    Loop
End If

Comando.CommandText = "Select SUM(pesoEtiqueta) as peso1 FROM ENTRADA_ESTOQUE2 Where idProduto=" & Int(Me.lblCodProduto.Caption) & " Group by idProduto"
Set rj = Comando.Execute
Me.lblPesoReal.Caption = Format(rj!peso1, "##,#0.00")

Comando.CommandText = "Select SUM(pesoEtiqueta) as peso FROM ENTRADA_ESTOQUE2 Where idProduto=" & Int(Me.lblCodProduto.Caption) & " AND finaliza='" & "1" & "'"
Set rf = Comando.Execute

If IsNull(rf!peso) Then
    Me.lblPesoTotal1.Caption = Format(CDbl(rj!peso1) - CDbl(0), "##,#0.00")
Else
    Me.lblPesoTotal1.Caption = Format(CDbl(rj!peso1) - CDbl(rf!peso), "##,#0.00")
End If


Dim i As Integer

Me.lblQtdeBobina.Caption = 0
Me.lblRolo1.Caption = 0

For i = 1 To grade.Rows - 2

    Me.lblQtdeBobina.Caption = Int(Me.lblQtdeBobina.Caption) + 1
    
    If (grade.TextMatrix(i, 6) = 0) Or (grade.TextMatrix(i, 6) = "") Then
        
    Else
        Me.lblRolo1.Caption = Int(Me.lblRolo1.Caption) + 1
    End If
Next i

FechaConexao
End Sub

Public Sub GradeProdutosTotal()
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
grade.FormatString = "<|<|<|<|<|<|<"
grade.TextMatrix(0, 0) = "ID.PROD."
grade.TextMatrix(0, 1) = "DESCRIÇÃO"
grade.TextMatrix(0, 2) = "BOBINA"
grade.TextMatrix(0, 3) = "CORRIDA"
grade.TextMatrix(0, 4) = "CARBONO%"
grade.TextMatrix(0, 5) = "PESO ETIQUETA"
grade.TextMatrix(0, 6) = "SALDO ESTOQUE"
grade.TextMatrix(0, 7) = "LOCAL ESTOQUE"


'TAMANHO GRADE
grade.ColWidth(0) = 900
grade.ColWidth(1) = 3000
grade.ColWidth(2) = 1200
grade.ColWidth(3) = 1400
grade.ColWidth(4) = 1400
grade.ColWidth(5) = 1600
grade.ColWidth(6) = 1600
grade.ColWidth(7) = 2800

AbreConexao

Comando.ActiveConnection = Conn

Comando.CommandText = "Select * FROM ENTRADA_ESTOQUE2 where isnull(finaliza) Order by idProduto"

Set rs = Comando.Execute

If rs.EOF And rs.BOF Then
    FechaConexao
    
    
    grade.Rows = 2
    
    grade.TextMatrix(1, 0) = ""
    grade.TextMatrix(1, 1) = ""
    grade.TextMatrix(1, 2) = ""
    grade.TextMatrix(1, 3) = ""
    grade.TextMatrix(1, 4) = ""
    grade.TextMatrix(1, 5) = ""
    grade.TextMatrix(1, 6) = ""
    grade.TextMatrix(1, 7) = ""
    
    Me.lblRolo1.Caption = 0
    Me.lblQtdeBobina.Caption = 0
    Me.lblPesoReal.Caption = 0
    Me.lblPesoTotal1.Caption = 0
    
    Exit Sub
Else
    Do While Not rs.EOF
    
        grade.TextMatrix(grade.Rows - 1, 0) = rs!idproduto
        
        Comando.CommandText = "Select * FROM PRODUTO_ACABADO Where cod=" & Int(rs!idproduto) & " "           'Group by codigo"
        Set rt = Comando.Execute
        
        grade.TextMatrix(grade.Rows - 1, 1) = rt!descricao
        
        grade.TextMatrix(grade.Rows - 1, 2) = rs!bobina
        
        grade.TextMatrix(grade.Rows - 1, 3) = rs!corrida
        
        grade.TextMatrix(grade.Rows - 1, 4) = Format(rs!carbono, "#0.00")
        
        grade.TextMatrix(grade.Rows - 1, 5) = Format(rs!pesoEtiqueta, "##,#0.00")
        
        'grade.TextMatrix(grade.Rows - 1, 6) = Format(rs!pesoReal, "##,#0.00")
        
        If rs!finaliza = "1" Then
            grade.TextMatrix(grade.Rows - 1, 6) = 0
        Else
            grade.TextMatrix(grade.Rows - 1, 6) = Format(CDbl(rs!pesoEtiqueta) - CDbl(rs!SaldoEstoque), "##,#0.00")
        End If
        
        Comando.CommandText = "Select * FROM LOCAL_ESTOQUE2 Where cod=" & Int(rs!codLocalEstoque) & " "           'Group by codigo"
        Set rg = Comando.Execute
        
        grade.TextMatrix(grade.Rows - 1, 7) = Format(rg!localizacaoEstoque)
        
        grade.TextMatrix(grade.Rows - 1, 8) = Format(rs!cod)
        
        
        If rs!finaliza = "1" Then
            grade.Col = 7
            grade.Row = grade.Rows - 1
            grade.CellBackColor = vbRed
        Else
            
        End If
        
        If rs!finaliza = "1" Then
            grade.Col = 1
            grade.Row = grade.Rows - 1
            grade.CellBackColor = vbRed
        Else
            
        End If
        
        If rs!finaliza = "1" Then
            grade.Col = 2
            grade.Row = grade.Rows - 1
            grade.CellBackColor = vbRed
        Else
            
        End If
        
        If rs!finaliza = "1" Then
            grade.Col = 3
            grade.Row = grade.Rows - 1
            grade.CellBackColor = vbRed
        Else
            
        End If
        
        If rs!finaliza = "1" Then
            grade.Col = 4
            grade.Row = grade.Rows - 1
            grade.CellBackColor = vbRed
        Else
            
        End If
        
        If rs!finaliza = "1" Then
            grade.Col = 5
            grade.Row = grade.Rows - 1
            grade.CellBackColor = vbRed
        Else
            
        End If
        
        If rs!finaliza = "1" Then
            grade.Col = 6
            grade.Row = grade.Rows - 1
            grade.CellBackColor = vbRed
        Else
            
        End If
        
        grade.Rows = grade.Rows + 1
        
        rs.MoveNext
    Loop
End If

Comando.CommandText = "Select SUM(pesoEtiqueta) as peso1 FROM ENTRADA_ESTOQUE2"
Set rj = Comando.Execute
Me.lblPesoReal.Caption = Format(rj!peso1, "##,#0.00")


Comando.CommandText = "Select SUM(pesoEtiqueta) as peso FROM ENTRADA_ESTOQUE2 WHERE finaliza='" & "1" & "'"
Set rf = Comando.Execute
If IsNull(rf!peso) Then
    Me.lblPesoTotal1.Caption = Format(CDbl(rj!peso1) - CDbl(0), "##,#0.00")
Else
    Me.lblPesoTotal1.Caption = Format(CDbl(rj!peso1) - CDbl(rf!peso), "##,#0.00")
End If


Dim i As Integer

Me.lblQtdeBobina.Caption = 0
Me.lblRolo1.Caption = 0

For i = 1 To grade.Rows - 2

    Me.lblQtdeBobina.Caption = Int(Me.lblQtdeBobina.Caption) + 1
    
    If (grade.TextMatrix(i, 6) = 0) Or (grade.TextMatrix(i, 6) = "") Then
        
    Else
        Me.lblRolo1.Caption = Int(Me.lblRolo1.Caption) + 1
    End If
Next i

FechaConexao
End Sub

Public Sub GradeProdutos1()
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
grade.FormatString = "<|<|<|<|<|<|<"
grade.TextMatrix(0, 0) = "ID.PROD."
grade.TextMatrix(0, 1) = "DESCRIÇÃO"
grade.TextMatrix(0, 2) = "BOBINA"
grade.TextMatrix(0, 3) = "CORRIDA"
grade.TextMatrix(0, 4) = "CARBONO%"
grade.TextMatrix(0, 5) = "PESO ETIQUETA"
grade.TextMatrix(0, 6) = "SALDO ESTOQUE"
grade.TextMatrix(0, 7) = "LOCAL ESTOQUE"


'TAMANHO GRADE
grade.ColWidth(0) = 900
grade.ColWidth(1) = 3000
grade.ColWidth(2) = 1200
grade.ColWidth(3) = 1400
grade.ColWidth(4) = 1400
grade.ColWidth(5) = 1600
grade.ColWidth(6) = 1600
grade.ColWidth(7) = 2800

AbreConexao

Comando.ActiveConnection = Conn

Comando.CommandText = "Select * FROM ENTRADA_ESTOQUE2 Where codLocalEstoque=" & Int(Me.lblCodProduto.Caption) & " Order by corrida"                 'Group by codigo"

Set rs = Comando.Execute

If rs.EOF And rs.BOF Then
    FechaConexao
    
    
    grade.Rows = 2
    
    grade.TextMatrix(1, 0) = ""
    grade.TextMatrix(1, 1) = ""
    grade.TextMatrix(1, 2) = ""
    grade.TextMatrix(1, 3) = ""
    grade.TextMatrix(1, 4) = ""
    grade.TextMatrix(1, 5) = ""
    grade.TextMatrix(1, 6) = ""
    grade.TextMatrix(1, 7) = ""
    
    Me.lblRolo1.Caption = 0
    Me.lblQtdeBobina.Caption = 0
    Me.lblPesoReal.Caption = 0
    Me.lblPesoTotal1.Caption = 0
    
    Exit Sub

Else
    Do While Not rs.EOF
    
        grade.TextMatrix(grade.Rows - 1, 0) = rs!idproduto
        
        Comando.CommandText = "Select * FROM PRODUTO_ACABADO Where cod=" & Int(rs!idproduto) & " "           'Group by codigo"
        Set rt = Comando.Execute
        
        grade.TextMatrix(grade.Rows - 1, 1) = rt!descricao
        
        grade.TextMatrix(grade.Rows - 1, 2) = rs!bobina
        
        grade.TextMatrix(grade.Rows - 1, 3) = rs!corrida
        
        grade.TextMatrix(grade.Rows - 1, 4) = Format(rs!carbono, "#0.00")
        
        grade.TextMatrix(grade.Rows - 1, 5) = Format(rs!pesoEtiqueta, "##,#0.00")
        
        'grade.TextMatrix(grade.Rows - 1, 6) = Format(rs!pesoReal, "##,#0.00")
        If rs!finaliza = "1" Then
            grade.TextMatrix(grade.Rows - 1, 6) = 0
        Else
            grade.TextMatrix(grade.Rows - 1, 6) = Format(CDbl(rs!pesoEtiqueta) - CDbl(rs!SaldoEstoque), "##,#0.00")
        End If
        
        Comando.CommandText = "Select * FROM LOCAL_ESTOQUE2 Where cod=" & Int(rs!codLocalEstoque) & " "           'Group by codigo"
        Set rg = Comando.Execute
        
        grade.TextMatrix(grade.Rows - 1, 7) = Format(rg!localizacaoEstoque)
        
        grade.TextMatrix(grade.Rows - 1, 8) = Format(rs!cod)
        
        If rs!finaliza = "1" Then
            grade.Col = 7
            grade.Row = grade.Rows - 1
            grade.CellBackColor = vbRed
        Else
            
        End If
        
        If rs!finaliza = "1" Then
            grade.Col = 1
            grade.Row = grade.Rows - 1
            grade.CellBackColor = vbRed
        Else
            
        End If
        
        If rs!finaliza = "1" Then
            grade.Col = 2
            grade.Row = grade.Rows - 1
            grade.CellBackColor = vbRed
        Else
            
        End If
        
        If rs!finaliza = "1" Then
            grade.Col = 3
            grade.Row = grade.Rows - 1
            grade.CellBackColor = vbRed
        Else
            
        End If
        
        If rs!finaliza = "1" Then
            grade.Col = 4
            grade.Row = grade.Rows - 1
            grade.CellBackColor = vbRed
        Else
            
        End If
        
        If rs!finaliza = "1" Then
            grade.Col = 5
            grade.Row = grade.Rows - 1
            grade.CellBackColor = vbRed
        Else
            
        End If
        
        If rs!finaliza = "1" Then
            grade.Col = 6
            grade.Row = grade.Rows - 1
            grade.CellBackColor = vbRed
        Else
            
        End If
        
        grade.Rows = grade.Rows + 1
        
        rs.MoveNext
    Loop
End If


Comando.CommandText = "Select SUM(pesoEtiqueta) as peso1 FROM ENTRADA_ESTOQUE2 Where codLocalEstoque=" & Int(Me.lblCodProduto.Caption) & " Group by codLocalEstoque"
Set rj = Comando.Execute
Me.lblPesoReal.Caption = Format(rj!peso1, "##,#0.00")

Comando.CommandText = "Select SUM(pesoEtiqueta) as peso FROM ENTRADA_ESTOQUE2 Where codLocalEstoque=" & Int(Me.lblCodProduto.Caption) & " AND finaliza='" & "1" & "'"
Set rf = Comando.Execute
If IsNull(rf!peso) Then
    Me.lblPesoTotal1.Caption = Format(CDbl(rj!peso1) - CDbl(0), "##,#0.00")
Else
    Me.lblPesoTotal1.Caption = Format(CDbl(rj!peso1) - CDbl(rf!peso), "##,#0.00")
End If

Dim i As Integer

Me.lblQtdeBobina.Caption = 0
Me.lblRolo1.Caption = 0

For i = 1 To grade.Rows - 2

    Me.lblQtdeBobina.Caption = Int(Me.lblQtdeBobina.Caption) + 1
    
    If (grade.TextMatrix(i, 6) = 0) Or (grade.TextMatrix(i, 6) = "") Then
        
    Else
        Me.lblRolo1.Caption = Int(Me.lblRolo1.Caption) + 1
    End If
Next i

FechaConexao
End Sub

Public Sub GradeProdutos2()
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
grade.FormatString = "<|<|<|<|<|<|<"
grade.TextMatrix(0, 0) = "ID.PROD."
grade.TextMatrix(0, 1) = "DESCRIÇÃO"
grade.TextMatrix(0, 2) = "BOBINA"
grade.TextMatrix(0, 3) = "CORRIDA"
grade.TextMatrix(0, 4) = "CARBONO%"
grade.TextMatrix(0, 5) = "PESO ETIQUETA"
grade.TextMatrix(0, 6) = "SALDO ESTOQUE"
grade.TextMatrix(0, 7) = "LOCAL ESTOQUE"


'TAMANHO GRADE
grade.ColWidth(0) = 900
grade.ColWidth(1) = 3000
grade.ColWidth(2) = 1200
grade.ColWidth(3) = 1400
grade.ColWidth(4) = 1400
grade.ColWidth(5) = 1600
grade.ColWidth(6) = 1600
grade.ColWidth(7) = 2800

AbreConexao

Comando.ActiveConnection = Conn

Comando.CommandType = adCmdText

'Comando.CommandText = "Select idProduto,bobina,corrida,carbono,pesoEtiqueta,pesoReal,codLocalEstoque FROM ENTRADA_ESTOQUE,LOCAL_ESTOQUE,CATEGORIA_LOCAL_ESTOQUE Where ENTRADA_ESTOQUE.codLocalEstoque=" & Int(Me.lblCodProduto.Caption) & " "
Comando.CommandText = "SELECT ENTRADA_ESTOQUE2.*, LOCAL_ESTOQUE2.cod FROM ENTRADA_ESTOQUE2 INNER JOIN LOCAL_ESTOQUE2 ON ENTRADA_ESTOQUE2.CodLocalEstoque = LOCAL_ESTOQUE2.Cod WHERE LOCAL_ESTOQUE2.idCategoria=" & Int(Me.lblCodProduto.Caption) & " Order by ENTRADA_ESTOQUE2.corrida"
'Group by codigo"

Set rs = Comando.Execute

If rs.EOF And rs.BOF Then
    FechaConexao
    
    
    grade.Rows = 2
    
    grade.TextMatrix(1, 0) = ""
    grade.TextMatrix(1, 1) = ""
    grade.TextMatrix(1, 2) = ""
    grade.TextMatrix(1, 3) = ""
    grade.TextMatrix(1, 4) = ""
    grade.TextMatrix(1, 5) = ""
    grade.TextMatrix(1, 6) = ""
    grade.TextMatrix(1, 7) = ""
    
    Me.lblRolo1.Caption = 0
    Me.lblQtdeBobina.Caption = 0
    Me.lblPesoReal.Caption = 0
    Me.lblPesoTotal1.Caption = 0
    
    Exit Sub
Else
    Do While Not rs.EOF
    
        grade.TextMatrix(grade.Rows - 1, 0) = rs!idproduto
        
        Comando.CommandText = "Select * FROM PRODUTO_ACABADO Where cod=" & Int(rs!idproduto) & " "           'Group by codigo"
        Set rt = Comando.Execute
        
        grade.TextMatrix(grade.Rows - 1, 1) = rt!descricao
        
        grade.TextMatrix(grade.Rows - 1, 2) = rs!bobina
        
        grade.TextMatrix(grade.Rows - 1, 3) = rs!corrida
        
        grade.TextMatrix(grade.Rows - 1, 4) = Format(rs!carbono, "#0.00")
        
        grade.TextMatrix(grade.Rows - 1, 5) = Format(rs!pesoEtiqueta, "##,#0.00")
        
        'grade.TextMatrix(grade.Rows - 1, 6) = Format(rs!pesoReal, "##,#0.00")
        If rs!finaliza = "1" Then
            grade.TextMatrix(grade.Rows - 1, 6) = 0
        Else
            grade.TextMatrix(grade.Rows - 1, 6) = Format(CDbl(rs!pesoEtiqueta) - CDbl(rs!SaldoEstoque), "##,#0.00")
        End If
        
        Comando.CommandText = "Select * FROM LOCAL_ESTOQUE2 Where cod=" & Int(rs!codLocalEstoque) & " "           'Group by codigo"
        Set rg = Comando.Execute
        
        grade.TextMatrix(grade.Rows - 1, 7) = Format(rg!localizacaoEstoque)
        
        grade.TextMatrix(grade.Rows - 1, 8) = Format(rs!cod)
        'grade.TextMatrix(grade.Rows - 1, 7) = Format(rs!codLocalEstoque)
        
        If rs!finaliza = "1" Then
            grade.Col = 7
            grade.Row = grade.Rows - 1
            grade.CellBackColor = vbRed
        Else
            
        End If
        
        If rs!finaliza = "1" Then
            grade.Col = 1
            grade.Row = grade.Rows - 1
            grade.CellBackColor = vbRed
        Else
            
        End If
        
        If rs!finaliza = "1" Then
            grade.Col = 2
            grade.Row = grade.Rows - 1
            grade.CellBackColor = vbRed
        Else
            
        End If
        
        If rs!finaliza = "1" Then
            grade.Col = 3
            grade.Row = grade.Rows - 1
            grade.CellBackColor = vbRed
        Else
            
        End If
        
        If rs!finaliza = "1" Then
            grade.Col = 4
            grade.Row = grade.Rows - 1
            grade.CellBackColor = vbRed
        Else
            
        End If
        
        If rs!finaliza = "1" Then
            grade.Col = 5
            grade.Row = grade.Rows - 1
            grade.CellBackColor = vbRed
        Else
            
        End If
        
        If rs!finaliza = "1" Then
            grade.Col = 6
            grade.Row = grade.Rows - 1
            grade.CellBackColor = vbRed
        Else
            
        End If
        
        grade.Rows = grade.Rows + 1
        
        rs.MoveNext
    Loop
End If


Comando.CommandText = "SELECT SUM(ENTRADA_ESTOQUE2.pesoEtiqueta)as peso1 FROM ENTRADA_ESTOQUE2 INNER JOIN LOCAL_ESTOQUE2 ON ENTRADA_ESTOQUE2.CodLocalEstoque = LOCAL_ESTOQUE2.Cod WHERE LOCAL_ESTOQUE2.idCategoria=" & Int(Me.lblCodProduto.Caption) & " Group by ENTRADA_ESTOQUE2.idProduto;"
'Comando.CommandText = "Select SUM(pesoReal) as peso1 FROM ENTRADA_ESTOQUE Where codLocalEstoque=" & Int(Me.lblCodProduto.Caption) & " Group by idProduto"
Set rj = Comando.Execute
Me.lblPesoReal.Caption = Format(rj!peso1, "##,#0.00")


Comando.CommandText = "SELECT SUM(ENTRADA_ESTOQUE2.pesoEtiqueta)as peso FROM ENTRADA_ESTOQUE2 INNER JOIN LOCAL_ESTOQUE2 ON ENTRADA_ESTOQUE2.CodLocalEstoque = LOCAL_ESTOQUE2.Cod WHERE LOCAL_ESTOQUE2.idCategoria=" & Int(Me.lblCodProduto.Caption) & " AND ENTRADA_ESTOQUE2.finaliza='" & "1" & "' Group by ENTRADA_ESTOQUE2.idProduto;"
'Comando.CommandText = "Select SUM(pesoEtiqueta) as peso FROM ENTRADA_ESTOQUE Where codLocalEstoque=" & Int(Me.lblCodProduto.Caption) & " Group by idProduto"
Set rf = Comando.Execute
Me.lblPesoTotal1.Caption = Format(CDbl(rj!peso1) - CDbl(rf!peso), "##,#0.00")

Dim i As Integer

Me.lblQtdeBobina.Caption = 0
Me.lblRolo1.Caption = 0

For i = 1 To grade.Rows - 2

    Me.lblQtdeBobina.Caption = Int(Me.lblQtdeBobina.Caption) + 1
    
    If (grade.TextMatrix(i, 6) = 0) Or (grade.TextMatrix(i, 6) = "") Then
        
    Else
        Me.lblRolo1.Caption = Int(Me.lblRolo1.Caption) + 1
    End If
Next i

FechaConexao
End Sub

Private Sub cboFornecedor_Change()
'BuscaCodFornecedor
End Sub

Private Sub cboFornecedor_DropDown()
'BuscaFornecedor
'BuscaCodFornecedor
End Sub

Private Sub cboFornecedor_LostFocus()
'BuscaCodFornecedor
End Sub

Private Sub grade_DblClick()
Dim msg As String

If grade.TextMatrix(grade.Row, 1) = "" Then
    Exit Sub
End If

If grade.TextMatrix(grade.Row, 6) = 0 Then
    Exit Sub
End If

frmBaixarBobinasTrefilada.Show
frmBaixarBobinasTrefilada.lblCod.Caption = (Me.grade.TextMatrix(grade.Row, 8))
frmBaixarBobinasTrefilada.lblLote.Caption = (Me.grade.TextMatrix(grade.Row, 3))
frmBaixarBobinasTrefilada.lblBobina.Caption = (Me.grade.TextMatrix(grade.Row, 2))
frmBaixarBobinasTrefilada.lblPeso.Caption = (Me.grade.TextMatrix(grade.Row, 5))
'If grade.TextMatrix(grade.Row, 0) = "" Then
    'msg = MsgBox("DESEJA BAIXAR BOBINA DO ESTOQUE ? ESSA SOBRA É REAL ? ", vbYesNo, "ATENÇÃO!")
    
    'If msg = vbYes Then
              
            'BaixaBobina
            
            'grade.Clear
            
            'Me.GradeProdutosTotal
              
    'Else
        'Exit Sub
    'End If
    
'End If
End Sub

Public Sub BaixaBobina()
'abre
Dim sql As String
Dim rs As New ADODB.Recordset
Dim soma As Double

soma = 0

AbreConexao

Comando.ActiveConnection = Conn

Comando.CommandText = "Select * FROM ENTRADA_ESTOQUE2 " 'Group by codigo"

Set rs = Comando.Execute

If rs.EOF And rs.BOF Then
    FechaConexao
    Exit Sub
    
Else
    'Do While Not rs.EOF
        'TipoPagamento
            
                sql = "INSERT INTO RASTREIO_PEDIDO(codEstoque,numPedido,data)values(" & Int(frmBaixarBobinasTrefilada.lblCod.Caption) & ",'" & frmBaixarBobinasTrefilada.txtRomaneio.Text & "','" & Format(frmBaixarBobinasTrefilada.txtData.Text, "dd/mm/yyyy") & "')"
    
                Conn.Execute sql
                
                
                If frmBaixarBobinasTrefilada.Option1.Value = True Then
                    Comando.CommandText = "UPDATE ENTRADA_ESTOQUE2 SET " & _
                                             "finaliza='" & "1" & "' " & _
                                                    "Where cod=" & Int(frmBaixarBobinasTrefilada.lblCod.Caption) & " "
                                                                     
                    Comando.Execute
                End If
                
                
                If frmBaixarBobinasTrefilada.Option2.Value = True Then
                    Comando.CommandText = "UPDATE ENTRADA_ESTOQUE2 SET " & _
                                             "finaliza='" & "1" & "', " & _
                                                "finalizaTrelica='" & "1" & "' " & _
                                                    "Where cod=" & Int(frmBaixarBobinasTrefilada.lblCod.Caption) & " "
                                                                     
                    Comando.Execute
                End If
                
                If frmBaixarBobinasTrefilada.Option3.Value = True Then
                    Comando.CommandText = "UPDATE ENTRADA_ESTOQUE2 SET " & _
                                             "finaliza='" & "1" & "', " & _
                                                "finalizaTrelica='" & "1" & "' " & _
                                                    "Where cod=" & Int(frmBaixarBobinasTrefilada.lblCod.Caption) & " "
                                                                     
                    Comando.Execute
                End If
                'MsgBox "ok"
                                
                          
                
        
                MsgBox "BOBINA BAIXADA COM SUCESSO!"
        
      
End If
FechaConexao
End Sub

Private Sub Option1_Click()
grade.Clear
grade.Row = 2

Me.Label2.Caption = "ESCOLHA O PRODUTO"
Me.cboProduto.Visible = True
Me.Label2.Visible = True
End Sub

Private Sub Option2_Click()
grade.Clear

Me.Label2.Caption = "ESCOLHA O NOME DO LOCAL DO ESTOQUE"
Me.cboProduto.Visible = True
Me.Label2.Visible = True
End Sub

Private Sub Option3_Click()
grade.Clear
Me.Label2.Caption = "ESCOLHA A CATEGORIA DO ESTOQUE"
Me.cboProduto.Visible = True
Me.Label2.Visible = True
End Sub

Private Sub BuscaLocalEstoque1()
'abre
Dim sql As String
Dim rs As New ADODB.Recordset

Me.cboProduto.Clear

AbreConexao

Comando.ActiveConnection = Conn

Comando.CommandText = "Select * FROM LOCAL_ESTOQUE2 " 'Group by codigo"

Set rs = Comando.Execute

If rs.EOF And rs.BOF Then
    FechaConexao
    Exit Sub
Else
    Do While Not rs.EOF
    
        Me.cboProduto.AddItem (rs!localizacaoEstoque)
                        
        rs.MoveNext
    Loop
End If
FechaConexao
End Sub

Private Sub BuscaCodLocalEstoque1()
'abre
Dim sql As String
Dim rs As New ADODB.Recordset

'Me.cboMovimentacao.Clear

AbreConexao

Comando.ActiveConnection = Conn

Comando.CommandText = "Select * FROM LOCAL_ESTOQUE2 WHERE localizacaoEstoque='" & Me.cboProduto.Text & "'"     'Group by codigo"

Set rs = Comando.Execute

If rs.EOF And rs.BOF Then
    FechaConexao
    Exit Sub
Else
    
    Me.lblCodProduto.Caption = (rs!cod)
                       
End If

FechaConexao
End Sub

Private Sub BuscaLocalEstoque2()
'abre
Dim sql As String
Dim rs As New ADODB.Recordset

Me.cboProduto.Clear

AbreConexao

Comando.ActiveConnection = Conn

Comando.CommandText = "Select * FROM LOCAL_ESTOQUE2 " 'Group by codigo"

Set rs = Comando.Execute

If rs.EOF And rs.BOF Then
    FechaConexao
    Exit Sub
Else
    Do While Not rs.EOF
    
        Me.cboProduto.AddItem (rs!localizacaoEstoque)
                        
        rs.MoveNext
    Loop
End If
FechaConexao
End Sub

Private Sub BuscaCodLocalEstoque2()
'abre
Dim sql As String
Dim rs As New ADODB.Recordset

'Me.cboMovimentacao.Clear

AbreConexao

Comando.ActiveConnection = Conn

Comando.CommandText = "Select * FROM LOCAL_ESTOQUE2 WHERE localizacaoEstoque='" & Me.cboProduto.Text & "'"     'Group by codigo"

Set rs = Comando.Execute

If rs.EOF And rs.BOF Then
    FechaConexao
    Exit Sub
Else
    
    Me.lblCodProduto.Caption = (rs!cod)
                       
End If

FechaConexao
End Sub

Private Sub Option4_Click()
grade.Clear

Me.cboProduto.Visible = False
Me.Label2.Visible = False
GradeProdutosTotal
End Sub

Public Sub Impressao()
Dim i, j, CONT As Integer

Printer.Orientation = vbPRORLandscape
Printer.FontName = "Eras Demi ITC"
Printer.FontSize = 8
Printer.FontBold = False
Printer.Print
Printer.Print
Printer.Print Tab(5); "RELATÓRIO ESTOQUE TREFILADO"
Printer.Print
Printer.Print Tab(5); "POR AÇO: " & Me.cboProduto.Text
Printer.Print
Printer.Print
Printer.Print Tab(5); "PRODUTO"; Tab(50); "BOBINA"; Tab(65); "CORRIDA"; Tab(90); "CARBONO"; Tab(115); "SALDO ESTOQUE"; Tab(135); "LOCAL ESTOQUE"
Printer.Print Tab(5); "-------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
Printer.Print

For i = 1 To grade.Rows - 2
   
           
    Printer.Print Tab(5); grade.TextMatrix(i, 1); Tab(50); grade.TextMatrix(i, 2); Tab(65); grade.TextMatrix(i, 3); Tab(90); grade.TextMatrix(i, 4); Tab(115); grade.TextMatrix(i, 6); Tab(136); grade.TextMatrix(i, 7)
        
        
Next i

Printer.Print Tab(5); "QTDE. BOBINAS: " & Me.lblRolo1.Caption

Printer.EndDoc
End Sub

