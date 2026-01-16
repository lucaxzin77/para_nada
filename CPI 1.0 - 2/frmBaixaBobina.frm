VERSION 5.00
Begin VB.Form frmBaixaBobina 
   Caption         =   "Baixa Bobina"
   ClientHeight    =   3690
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   9285
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   3690
   ScaleWidth      =   9285
   StartUpPosition =   2  'CenterScreen
   Begin VB.OptionButton Option3 
      BackColor       =   &H00C0C0C0&
      Caption         =   "Material p/ Tela (Malha)"
      Height          =   285
      Left            =   3840
      TabIndex        =   16
      Top             =   1560
      Width           =   2535
   End
   Begin VB.TextBox txtRomaneio 
      Height          =   405
      Left            =   2760
      TabIndex        =   4
      Top             =   2160
      Width           =   4095
   End
   Begin VB.TextBox txtData 
      Height          =   405
      Left            =   2760
      TabIndex        =   3
      Top             =   2760
      Width           =   1695
   End
   Begin VB.CommandButton btnOk 
      Caption         =   "&Ok"
      Height          =   495
      Left            =   5400
      TabIndex        =   2
      Top             =   2880
      Width           =   1455
   End
   Begin VB.OptionButton Option1 
      BackColor       =   &H00C0C0C0&
      Caption         =   "Material p/ treliças faulim"
      Height          =   285
      Left            =   360
      TabIndex        =   1
      Top             =   1560
      Value           =   -1  'True
      Width           =   3495
   End
   Begin VB.OptionButton Option2 
      BackColor       =   &H00C0C0C0&
      Caption         =   "Material p/ cliente"
      Height          =   285
      Left            =   6360
      TabIndex        =   0
      Top             =   1560
      Width           =   2535
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H00800000&
      Caption         =   "BAIXAR BOBINAS DE AÇO TREFILADO DO ESTOQUE"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   0
      TabIndex        =   15
      Top             =   0
      Width           =   9360
   End
   Begin VB.Label lblCod 
      BackStyle       =   0  'Transparent
      Caption         =   "ID"
      ForeColor       =   &H00C00000&
      Height          =   255
      Left            =   120
      TabIndex        =   14
      Top             =   960
      Width           =   855
   End
   Begin VB.Label lblLote 
      BackStyle       =   0  'Transparent
      Caption         =   "LOTE"
      ForeColor       =   &H00C00000&
      Height          =   255
      Left            =   1200
      TabIndex        =   13
      Top             =   960
      Width           =   1695
   End
   Begin VB.Label lblBobina 
      BackStyle       =   0  'Transparent
      Caption         =   "BOBINA"
      ForeColor       =   &H00C00000&
      Height          =   255
      Left            =   3120
      TabIndex        =   12
      Top             =   960
      Width           =   1695
   End
   Begin VB.Label lblPeso 
      BackStyle       =   0  'Transparent
      Caption         =   "PESO(KG)"
      ForeColor       =   &H00C00000&
      Height          =   255
      Left            =   4920
      TabIndex        =   11
      Top             =   960
      Width           =   1695
   End
   Begin VB.Label lblMaterial 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Nº PEDIDO:"
      Height          =   255
      Left            =   120
      TabIndex        =   10
      Top             =   2160
      Width           =   2535
   End
   Begin VB.Label Label7 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "DATA:"
      Height          =   255
      Left            =   120
      TabIndex        =   9
      Top             =   2760
      Width           =   2535
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "PESO(KG)"
      ForeColor       =   &H00404040&
      Height          =   255
      Left            =   4920
      TabIndex        =   8
      Top             =   600
      Width           =   1695
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "BOBINA"
      ForeColor       =   &H00404040&
      Height          =   255
      Left            =   3120
      TabIndex        =   7
      Top             =   600
      Width           =   1695
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "LOTE"
      ForeColor       =   &H00404040&
      Height          =   255
      Left            =   1200
      TabIndex        =   6
      Top             =   600
      Width           =   1695
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "ID"
      ForeColor       =   &H00404040&
      Height          =   255
      Left            =   120
      TabIndex        =   5
      Top             =   600
      Width           =   855
   End
End
Attribute VB_Name = "frmBaixaBobina"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnOk_Click()
If Me.txtRomaneio.Text = "" Then
    MsgBox "Nº PEDIDO OBRIGATORIO", vbExclamation, "ATENÇÃO!"
    Me.txtRomaneio.SetFocus
    Exit Sub
End If

If Me.txtData.Text = "" Then
    MsgBox "DATA OBRIGATORIO", vbExclamation, "ATENÇÃO!"
    Me.txtData.SetFocus
    Exit Sub
End If
    
frmBaixaProdutoAcabado.BaixaBobina
frmBaixaProdutoAcabado.cboProduto_LostFocus

Unload Me
End Sub

Private Sub Form_Activate()
TipoBaixa
End Sub

Private Sub TipoBaixa()
If Me.Option1.Value = True Then
    Me.txtRomaneio.Text = "TRELIÇAS FAULIM"
    Me.txtRomaneio.Enabled = False
    Me.lblMaterial.Caption = "DESTINO MATERIAL:"
End If

If Me.Option2.Value = True Then
    Me.txtRomaneio.Text = ""
    Me.txtRomaneio.Enabled = True
    Me.lblMaterial.Caption = "Nº PEDIDO:"
    Me.txtRomaneio.SetFocus
End If

If Me.Option3.Value = True Then
    Me.txtRomaneio.Text = "TELAS / MALHAS"
    Me.txtRomaneio.Enabled = False
    Me.lblMaterial.Caption = "DESTINO MATERIAL:"
End If
End Sub
Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = (13) Then SendKeys "{tab}"
KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub Form_Load()
Me.txtData.Text = Format(Date, "dd/mm/yyyy")
End Sub

Private Sub Option1_Click()
TipoBaixa
End Sub

Private Sub Option2_Click()
TipoBaixa
End Sub

Private Sub Option3_Click()
TipoBaixa
End Sub

Private Sub txtData_GotFocus()
Me.txtData.SelStart = 0
Me.txtData.SelLength = Len(Me.txtData.Text)
End Sub

Private Sub txtData_LostFocus()
If Len(Me.txtData.Text) = 8 Then
    Me.txtData.Text = Format(Me.txtData.Text, "0#/0#/####")

    'MsgBox "Data inválida!", vbCritical
    'Me.txtVenc1.Text = ""
End If

If Not IsDate(Me.txtData.Text) Then
    'MsgBox "Data inválida!", vbCritical
    Me.txtData.Text = Format(Date, "dd/mm/yyyy")
    Me.txtData.SetFocus
Exit Sub
End If
End Sub

Private Sub txtRomaneio_GotFocus()
Me.txtRomaneio.SelStart = 0
Me.txtRomaneio.SelLength = Len(Me.txtRomaneio.Text)
End Sub

