VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form frmConsBox 
   Caption         =   "RELATÓRIO MATÉRIA PRIMA"
   ClientHeight    =   8355
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   10470
   LinkTopic       =   "Form1"
   ScaleHeight     =   8355
   ScaleWidth      =   10470
   StartUpPosition =   2  'CenterScreen
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   330
      Left            =   840
      Top             =   7920
      Width           =   1935
      _ExtentX        =   3413
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin VB.CommandButton cboOk 
      Caption         =   "Ok"
      Height          =   375
      Left            =   1920
      TabIndex        =   13
      Top             =   720
      Width           =   735
   End
   Begin VB.TextBox txtCod 
      Height          =   285
      Left            =   120
      TabIndex        =   12
      Top             =   720
      Width           =   1815
   End
   Begin VB.CommandButton btnImprimir 
      Caption         =   "&IMPRIMIR"
      Height          =   495
      Left            =   4680
      TabIndex        =   0
      Top             =   7680
      Width           =   1695
   End
   Begin MSFlexGridLib.MSFlexGrid grade 
      Height          =   5295
      Left            =   0
      TabIndex        =   1
      Top             =   1200
      Width           =   14295
      _ExtentX        =   25215
      _ExtentY        =   9340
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
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Digite o nº do Box"
      Height          =   255
      Left            =   120
      TabIndex        =   14
      Top             =   480
      Width           =   2895
   End
   Begin VB.Label lblRolo1 
      Alignment       =   2  'Center
      Caption         =   "0"
      ForeColor       =   &H00800000&
      Height          =   495
      Left            =   4680
      TabIndex        =   11
      Top             =   6720
      Width           =   1695
   End
   Begin VB.Label lblPesoTotal1 
      Caption         =   "0"
      ForeColor       =   &H00800000&
      Height          =   495
      Left            =   9960
      TabIndex        =   10
      Top             =   6720
      Width           =   2055
   End
   Begin VB.Label Label11 
      BackStyle       =   0  'Transparent
      Caption         =   "KGS"
      Height          =   375
      Left            =   12120
      TabIndex        =   9
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Label Label18 
      BackStyle       =   0  'Transparent
      Caption         =   "KGS"
      Height          =   375
      Left            =   12120
      TabIndex        =   8
      Top             =   7200
      Width           =   1335
   End
   Begin VB.Label lblPesoReal 
      Caption         =   "0"
      ForeColor       =   &H00800000&
      Height          =   495
      Left            =   9960
      TabIndex        =   7
      Top             =   7200
      Width           =   2055
   End
   Begin VB.Label lblQtdeBobina 
      Alignment       =   2  'Center
      Caption         =   "0"
      ForeColor       =   &H00800000&
      Height          =   495
      Left            =   4680
      TabIndex        =   6
      Top             =   7200
      Width           =   1695
   End
   Begin VB.Label Label4 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "QTDE. BOBINAS  CADASTRADA:"
      Height          =   375
      Left            =   120
      TabIndex        =   5
      Top             =   7200
      Width           =   4455
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "SALDO QTDE. BOBINAS:"
      Height          =   375
      Left            =   120
      TabIndex        =   4
      Top             =   6720
      Width           =   4455
   End
   Begin VB.Label Label6 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "SALDO ESTOQUE:"
      Height          =   375
      Left            =   7440
      TabIndex        =   3
      Top             =   6720
      Width           =   2415
   End
   Begin VB.Label Label20 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "PESO TOTAL CADASTRADO:"
      Height          =   375
      Left            =   6240
      TabIndex        =   2
      Top             =   7200
      Width           =   3615
   End
End
Attribute VB_Name = "frmConsBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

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
Comando.CommandText = "SELECT ENTRADA_ESTOQUE.*, LOCAL_ESTOQUE.cod FROM ENTRADA_ESTOQUE INNER JOIN LOCAL_ESTOQUE ON ENTRADA_ESTOQUE.CodLocalEstoque = LOCAL_ESTOQUE.Cod WHERE LOCAL_ESTOQUE.idCategoria=" & Int(Me.txtCod.Text) & " Order by LOCAL_ESTOQUE.cod,LOCAL_ESTOQUE.localizacaoEstoque"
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
    
        
        
        'grade.TextMatrix(grade.Rows - 1, 6) = Format(rs!pesoReal, "##,#0.00")
        If rs!finaliza = "1" Then
            'grade.TextMatrix(grade.Rows - 1, 6) = 0
        Else
        
        grade.TextMatrix(grade.Rows - 1, 0) = rs!idProduto
        
        Comando.CommandText = "Select * FROM PRODUTO Where cod=" & Int(rs!idProduto) & " "           'Group by codigo"
        Set rt = Comando.Execute
        
        grade.TextMatrix(grade.Rows - 1, 1) = rt!descricao
        
        grade.TextMatrix(grade.Rows - 1, 2) = rs!bobina
        
        grade.TextMatrix(grade.Rows - 1, 3) = rs!corrida
        
        grade.TextMatrix(grade.Rows - 1, 4) = Format(rs!carbono, "#0.00")
        
            grade.TextMatrix(grade.Rows - 1, 5) = Format(rs!pesoEtiqueta, "##,#0.00")
        
        
            grade.TextMatrix(grade.Rows - 1, 6) = Format(CDbl(rs!pesoEtiqueta) - CDbl(rs!SaldoEstoque), "##,#0.00")
            
            Comando.CommandText = "Select * FROM LOCAL_ESTOQUE Where cod=" & Int(rs!codLocalEstoque) & " "           'Group by codigo"
        Set rg = Comando.Execute
        
        grade.TextMatrix(grade.Rows - 1, 7) = Format(rg!localizacaoEstoque)
        'grade.TextMatrix(grade.Rows - 1, 7) = Format(rs!codLocalEstoque)
        
        If rg!Status = "1" Then
            grade.Col = 7
            grade.Row = grade.Rows - 1
            grade.CellBackColor = vbGreen
        Else
            
       
        
            grade.Rows = grade.Rows + 1
        End If
        
        End If
        
        
        rs.MoveNext
    Loop
End If

Comando.CommandText = "SELECT SUM(ENTRADA_ESTOQUE.pesoEtiqueta)as peso FROM ENTRADA_ESTOQUE INNER JOIN LOCAL_ESTOQUE ON ENTRADA_ESTOQUE.CodLocalEstoque = LOCAL_ESTOQUE.Cod WHERE LOCAL_ESTOQUE.idCategoria=" & Int(Me.txtCod.Text) & " Group by ENTRADA_ESTOQUE.idProduto;"
'Comando.CommandText = "Select SUM(pesoEtiqueta) as peso FROM ENTRADA_ESTOQUE Where codLocalEstoque=" & Int(Me.lblCodProduto.Caption) & " Group by idProduto"
Set rf = Comando.Execute
'Me.lblPesoTotal1.Caption = Format(rf!peso, "##,#0.00")

Comando.CommandText = "SELECT SUM(ENTRADA_ESTOQUE.pesoReal)as peso1 FROM ENTRADA_ESTOQUE INNER JOIN LOCAL_ESTOQUE ON ENTRADA_ESTOQUE.CodLocalEstoque = LOCAL_ESTOQUE.Cod WHERE LOCAL_ESTOQUE.idCategoria=" & Int(Me.txtCod.Text) & " Group by ENTRADA_ESTOQUE.idProduto;"
'Comando.CommandText = "Select SUM(pesoReal) as peso1 FROM ENTRADA_ESTOQUE Where codLocalEstoque=" & Int(Me.lblCodProduto.Caption) & " Group by idProduto"
Set rj = Comando.Execute
'Me.lblPesoReal.Caption = Format(rj!peso1, "##,#0.00")

Dim i As Integer

Me.lblPesoReal.Caption = 0
Me.lblPesoTotal1.Caption = 0
Me.lblQtdeBobina.Caption = 0
Me.lblRolo1.Caption = 0

For i = 1 To grade.Rows - 2
    
    Me.lblQtdeBobina.Caption = Int(Me.lblQtdeBobina.Caption) + 1
    Me.lblPesoReal.Caption = Format(CDbl(Me.lblPesoReal.Caption) + CDbl(grade.TextMatrix(i, 5)), "##,#0.00")
    
    If (grade.TextMatrix(i, 6) = 0) Or (grade.TextMatrix(i, 6) = "") Then
        
    Else
        
        Me.lblPesoTotal1.Caption = Format(CDbl(Me.lblPesoTotal1.Caption) + CDbl(grade.TextMatrix(i, 5)), "##,#0.00")
        Me.lblRolo1.Caption = Int(Me.lblRolo1.Caption) + 1
    End If
Next i

FechaConexao
End Sub

Private Sub btnImprimir_Click()
Impressao
End Sub

Public Sub Impressao()
Dim i, j, CONT As Integer

Printer.Orientation = vbPRORLandscape
Printer.FontName = "Eras Demi ITC"
Printer.FontSize = 8
Printer.FontBold = False
Printer.Print
Printer.Print
Printer.Print Tab(5); "RELATÓRIO ESTOQUE"
Printer.Print
Printer.Print Tab(5); "POR CATEGORIA: " & "BOX " & Me.txtCod.Text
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

Private Sub cboOk_Click()
GradeProdutos2
End Sub
