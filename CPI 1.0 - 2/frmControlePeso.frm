VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmControlePeso 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "CONTROLE MASSA BITOLAS TREFILA"
   ClientHeight    =   9000
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   12480
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9000
   ScaleWidth      =   12480
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   975
      Left            =   120
      TabIndex        =   2
      Top             =   120
      Width           =   12255
      Begin VB.CommandButton btnOk 
         Caption         =   "&Ok"
         Height          =   255
         Left            =   2400
         TabIndex        =   4
         Top             =   240
         Width           =   735
      End
      Begin VB.TextBox txtLote 
         Height          =   285
         Left            =   1440
         TabIndex        =   0
         Top             =   240
         Width           =   855
      End
      Begin VB.Label Label2 
         Caption         =   "Para lançar o peso ou alterar clique 2 vezes sobre a bobina desejada."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   375
         Left            =   3600
         TabIndex        =   7
         Top             =   240
         Width           =   8535
      End
      Begin VB.Label Label1 
         Caption         =   "Digite o LOTE:"
         Height          =   255
         Left            =   240
         TabIndex        =   3
         Top             =   240
         Width           =   1215
      End
   End
   Begin MSFlexGridLib.MSFlexGrid grade 
      Height          =   7095
      Left            =   120
      TabIndex        =   1
      Top             =   1200
      Width           =   12255
      _ExtentX        =   21616
      _ExtentY        =   12515
      _Version        =   393216
      Cols            =   11
      FixedCols       =   0
      SelectionMode   =   1
      AllowUserResizing=   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label lblQtdeRolos 
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      Height          =   255
      Left            =   2400
      TabIndex        =   6
      Top             =   8520
      Width           =   1215
   End
   Begin VB.Label lblQtdeKgs 
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      Height          =   255
      Left            =   240
      TabIndex        =   5
      Top             =   8520
      Width           =   1215
   End
End
Attribute VB_Name = "frmControlePeso"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Public Sub GradeProdutos()
Dim sql As String
Dim rs, rt, rg, rf, rj, rh As New ADODB.Recordset

grade.Rows = 2

grade.TextMatrix(1, 0) = ""
grade.TextMatrix(1, 1) = ""
grade.TextMatrix(1, 2) = ""
grade.TextMatrix(1, 3) = ""
grade.TextMatrix(1, 4) = ""
grade.TextMatrix(1, 5) = ""

'GRADE
grade.ColAlignment(0) = 3
grade.ColAlignment(1) = 3
grade.ColAlignment(2) = 3
grade.ColAlignment(3) = 3
grade.ColAlignment(6) = 3
grade.ColAlignment(7) = 1

grade.TextMatrix(0, 0) = "ID"
grade.TextMatrix(0, 1) = "DESCRIÇÃO"
grade.TextMatrix(0, 2) = "BOBINA"
grade.TextMatrix(0, 3) = "PESO"
grade.TextMatrix(0, 4) = ""
grade.TextMatrix(0, 5) = ""
grade.TextMatrix(0, 6) = "Massa kg/m"
grade.TextMatrix(0, 7) = "Observações"


'TAMANHO GRADE
grade.ColWidth(0) = 400
grade.ColWidth(1) = 3500
grade.ColWidth(2) = 1400
grade.ColWidth(3) = 1400
grade.ColWidth(4) = 0
grade.ColWidth(5) = 0
grade.ColWidth(6) = 1400
grade.ColWidth(7) = 6000

AbreConexao

Comando.ActiveConnection = Conn

Comando.CommandText = "Select * FROM LOTE_PRODUTO Where lote=" & Int(Me.txtLote.Text) & " "                 'Group by codigo"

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
    
        grade.TextMatrix(grade.Rows - 1, 0) = rs!cod
        
             
        Comando.CommandText = "Select * FROM PRODUTO_ACABADO Where cod=" & Int(rs!idproduto) & " "           'Group by codigo"
        Set rg = Comando.Execute
        
        grade.TextMatrix(grade.Rows - 1, 1) = rg!descricao
        
        grade.TextMatrix(grade.Rows - 1, 8) = rg!massaMinima
        
        grade.TextMatrix(grade.Rows - 1, 9) = rg!massaMaxima
                
        grade.TextMatrix(grade.Rows - 1, 2) = rs!bobina
        
        grade.TextMatrix(grade.Rows - 1, 3) = Format(rs!peso, "##,#0.00")
        
        Comando.CommandText = "Select * FROM CONTROLE_MASSA Where codigo_bobina=" & Int(rs!cod) & " "           'Group by codigo"
        Set rh = Comando.Execute
        
        If rh.EOF And rh.BOF Then
            'FechaConexao
            'Exit Sub
        Else
            grade.TextMatrix(grade.Rows - 1, 6) = Format(rh!massa, "#0.0000")
        
            grade.TextMatrix(grade.Rows - 1, 7) = rh!obs
            
            If (rh!Status = "1") Or (rh!Status = "") Then
                grade.Col = 7
                grade.Row = grade.Rows - 1
                grade.CellBackColor = vbRed
            End If
        End If
        
        
        'grade.TextMatrix(grade.Rows - 1, 4) = Format(rs!carbono, "#0.00")
        
        'grade.TextMatrix(grade.Rows - 1, 5) = Format(rs!pesoEtiqueta, "##,#0.00")
        
        'grade.TextMatrix(grade.Rows - 1, 6) = Format(rs!pesoReal, "##,#0.00")
        
        'Comando.CommandText = "Select * FROM LOTE_CORRIDA Where idProdutoLote=" & Int(rs!cod) & " "           'Group by codigo"
        'Set rg = Comando.Execute
        If IsNull(rs!Status) Then
           grade.Col = 0
           grade.Row = grade.Rows - 1
           grade.CellBackColor = vbRed
        End If
        
        If IsNull(rs!Status) Then
           grade.Col = 1
           grade.Row = grade.Rows - 1
           grade.CellBackColor = vbRed
        End If
        
        If IsNull(rs!Status) Then
           grade.Col = 2
           grade.Row = grade.Rows - 1
           grade.CellBackColor = vbRed
        End If
        
        If IsNull(rs!Status) Then
           grade.Col = 3
           grade.Row = grade.Rows - 1
           grade.CellBackColor = vbRed
        End If
        
        If IsNull(rs!Status) Then
           grade.Col = 4
           grade.Row = grade.Rows - 1
           grade.TextMatrix(grade.Rows - 1, 4) = ""
           grade.CellBackColor = vbRed
        Else
           grade.TextMatrix(grade.Rows - 1, 4) = "OK"
        End If
        
        grade.TextMatrix(grade.Rows - 1, 5) = Format(rs!Data, "dd/mm/yyyy")
        
        grade.Rows = grade.Rows + 1
        
        rs.MoveNext
    Loop
End If

Comando.CommandText = "Select SUM(peso) as peso FROM LOTE_PRODUTO Where lote=" & Int(Me.txtLote.Text) & " Group by lote"
Set rf = Comando.Execute

Me.lblQtdeKgs.Caption = Format(rf!peso, "##,#0.00")

'Comando.CommandText = "Select SUM(pesoReal) as peso1 FROM ENTRADA_ESTOQUE Where idDocumento='" & (Me.txtIdDocumento.Text) & "' Group by idDocumento"
'Set rj = Comando.Execute

'Me.lblPesoReal.Caption = Format(rj!peso1, "##,#0.00")

Me.lblQtdeRolos.Caption = grade.Rows - 2

FechaConexao
End Sub

Private Sub btnOk_Click()
GradeProdutos
End Sub

Private Sub grade_DblClick()
Dim msg, msg1 As String

If grade.TextMatrix(grade.Row, 6) = "" Then
   
    msg = InputBox("DIGITE A MASSA (kg/m) DA AMOSTRA : ", "MASSA LINEAR")
    
    If Not IsNumeric(msg) Then
        MsgBox "Somente números corretos", vbCritical
        Exit Sub
    End If
    
    grade.TextMatrix(grade.Row, 6) = Format(CDbl(msg), "#0.####")
    
    If (CDbl(grade.TextMatrix(grade.Row, 6)) < CDbl(grade.TextMatrix(grade.Row, 8))) Or (CDbl(grade.TextMatrix(grade.Row, 6)) > CDbl(grade.TextMatrix(grade.Row, 9))) Then
        msg1 = InputBox("DIGITE A OBSERVÇÃO: (MATERIAL FORA DO PADRÃO) ", "OBSERVAÇÃO", grade.TextMatrix(grade.Row, 7))
        grade.TextMatrix(grade.Row, 7) = msg1
    Else
        msg1 = "MASSA OK"
        grade.TextMatrix(grade.Row, 7) = msg1
    End If
    
    SalvarControle
    
    GradeProdutos
Else

    msg = InputBox("DIGITE A MASSA (kg/m) DA AMOSTRA : ", "MASSA LINEAR", grade.TextMatrix(grade.Row, 6))
        
    If msg = "" Then
        Exit Sub
    End If
    
    If Not IsNumeric(msg) Then
        MsgBox "Somente números corretos", vbCritical
        Exit Sub
    End If
    
    grade.TextMatrix(grade.Row, 6) = Format(msg, "#0.####")
    
    If (CDbl(grade.TextMatrix(grade.Row, 6)) < CDbl(grade.TextMatrix(grade.Row, 8))) Or (CDbl(grade.TextMatrix(grade.Row, 6)) > CDbl(grade.TextMatrix(grade.Row, 9))) Then
        msg1 = InputBox("DIGITE A OBSERVÇÃO : ", "OBSERVAÇÃO", "")
        If msg1 = "" Then
            Exit Sub
        End If
        grade.TextMatrix(grade.Row, 7) = msg1
    Else
        msg1 = "MASSA OK"
        grade.TextMatrix(grade.Row, 7) = msg1
        
    End If
    
    AlterarControle
    
    GradeProdutos
End If

End Sub

Private Sub SalvarControle()
'ABRE CALCULO PARA SALVAR
Dim sql As String
Dim rs As ADODB.Recordset
Dim msg As String

'On Error GoTo erro 'inicia o tratamento de erros

  If (CDbl(grade.TextMatrix(grade.Row, 6)) < CDbl(grade.TextMatrix(grade.Row, 8))) Or (CDbl(grade.TextMatrix(grade.Row, 6)) > CDbl(grade.TextMatrix(grade.Row, 9))) Then
        msg = "1"
  Else
        msg = "2"
  End If
    

AbreConexao

Comando.ActiveConnection = Conn

'Comando.CommandText = "Select * From CONTROLE_MASSA where cod=" & Int(gra) & ""

'Set rs = Comando.Execute

'If rs.EOF And rs.BOF Then
    sql = "INSERT INTO CONTROLE_MASSA(codigo_bobina,massa,status,obs)" & _
    "values(" & Int(Me.grade.TextMatrix(grade.Row, 0)) & "," & Replace(CDbl(Me.grade.TextMatrix(Me.grade.Row, 6)), ",", ".") & ",'" & msg & "' ,'" & Me.grade.TextMatrix(Me.grade.Row, 7) & "')"
    Conn.Execute sql
    
    MsgBox "GRAVADO COM SUCESSO!", vbInformation, "GRAVADO!"
    
    'Me.txtCodigo.Text = ""
    'Me.txtNome.Text = ""
    'Me.txtCpf.Text = ""
    'Me.cboTipoCliente.ListIndex = 0
    
    'Me.btnNovo.Enabled = True
    'Me.btnSalvar.Enabled = False
    
       
    'Me.btnNovo.SetFocus
    'frm_dimensoes.txtcomodo.Text = "L " & Contador
    
'    MsgBox " " & Contador
'Else
    'MsgBox "REGISTRO já existe!, aponte a corrida da matéria prima e finalize", vbCritical, "ATENÇÃO!"
    'FechaConexao
    'Exit Sub
'End If
'erro:
        'MsgBox "Erro número : " & Str$(Err.Number) & "  --> CPF já utilizado !!! ", vbCritical
      
        'FechaConexao
        'Exit Sub
        'Resume Next   'retorna a ação para a linha de código subsequente áquela que
        'gerou o erro
FechaConexao

'GradeProdutos
End Sub

Public Sub AlterarControle()
'abre
Dim sql As String
Dim rs As New ADODB.Recordset
Dim soma As Double

soma = 0

AbreConexao

Comando.ActiveConnection = Conn

'Comando.CommandText = "Select * FROM ENTRADA_ESTOQUE " 'Group by codigo"
If (CDbl(grade.TextMatrix(grade.Row, 6)) < CDbl(grade.TextMatrix(grade.Row, 8))) Or (CDbl(grade.TextMatrix(grade.Row, 6)) > CDbl(grade.TextMatrix(grade.Row, 9))) Then
        msg = "1"
  Else
        msg = "2"
  End If
  
'Set rs = Comando.Execute

'If rs.EOF And rs.BOF Then
    'FechaConexao
    'Exit Sub
    
'Else
    'Do While Not rs.EOF
        'TipoPagamento
            
                'Comando.CommandText = "Select * FROM ENTRADA_ESTOQUE Where corrida='" & (Me.txtCorrida.Text) & "' AND idFornecedor=" & Int(Me.lblCodFornecedor.Caption) & " "   'Group by codigo"
                'Set rf = Comando.Execute
                
                
                'soma = rf!SaldoEstoque + CDbl(Me.txtPeso.Text)
                
                
                Comando.CommandText = "UPDATE CONTROLE_MASSA SET " & _
                                         "massa=" & Replace(CDbl(Me.grade.TextMatrix(Me.grade.Row, 6)), ",", ".") & ", " & _
                                                "status='" & msg & "', " & _
                                                    "obs='" & (Me.grade.TextMatrix(grade.Row, 7)) & "' " & _
                                                "Where codigo_bobina=" & Int(Me.grade.TextMatrix(grade.Row, 0)) & " "
                                                                 
                Comando.Execute
                'MsgBox "ok"
                                                    
        
                MsgBox "ALTERAÇÃO OK!"
        
        
'End If
FechaConexao
End Sub


