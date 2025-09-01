VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form fCadTransacao 
   Caption         =   "Cadastro de Transação"
   ClientHeight    =   8460
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12765
   LinkTopic       =   "Form1"
   ScaleHeight     =   8460
   ScaleWidth      =   12765
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdLimparCampos 
      Caption         =   "Limpar Campos"
      Height          =   495
      Left            =   5400
      TabIndex        =   23
      Top             =   7800
      Width           =   1455
   End
   Begin VB.CommandButton cmdRecarregarTodasTransacoes 
      Caption         =   "Mostrar Todas"
      Height          =   255
      Left            =   10080
      TabIndex        =   22
      Top             =   120
      Width           =   1575
   End
   Begin VB.CommandButton cmdBuscar 
      Caption         =   "Buscar"
      Height          =   495
      Left            =   10080
      TabIndex        =   21
      Top             =   7800
      Width           =   1215
   End
   Begin VB.ComboBox cbStatus_Transacao 
      Height          =   315
      Left            =   6360
      TabIndex        =   18
      Text            =   "Combo1"
      Top             =   6240
      Width           =   1815
   End
   Begin VB.CommandButton cmdSalvar 
      Caption         =   "Salvar"
      Height          =   495
      Left            =   11400
      TabIndex        =   17
      Top             =   7800
      Width           =   1215
   End
   Begin VB.TextBox txtID_Transacao 
      Height          =   375
      Left            =   120
      TabIndex        =   16
      Text            =   "Text1"
      Top             =   6240
      Width           =   975
   End
   Begin VB.TextBox txtDescricao 
      Height          =   375
      Left            =   120
      TabIndex        =   10
      Text            =   "Text1"
      Top             =   7080
      Width           =   12495
   End
   Begin VB.TextBox txtData_Transacao 
      Height          =   375
      Left            =   4800
      TabIndex        =   9
      Text            =   "Text1"
      Top             =   6240
      Width           =   1455
   End
   Begin VB.TextBox txtValor_Transacao 
      Height          =   375
      Left            =   3120
      TabIndex        =   8
      Text            =   "Text1"
      Top             =   6240
      Width           =   1575
   End
   Begin VB.TextBox txtNumero_Cartao 
      Height          =   375
      Left            =   1200
      TabIndex        =   7
      Text            =   "Text1"
      Top             =   6240
      Width           =   1815
   End
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "Cancelar"
      Height          =   495
      Left            =   4080
      TabIndex        =   6
      Top             =   7800
      Width           =   1215
   End
   Begin VB.CommandButton cmdExcluir 
      Caption         =   "Excluir"
      Height          =   495
      Left            =   2760
      TabIndex        =   5
      Top             =   7800
      Width           =   1215
   End
   Begin VB.CommandButton cmdAlterar 
      Caption         =   "Alterar"
      Height          =   495
      Left            =   1440
      TabIndex        =   4
      Top             =   7800
      Width           =   1215
   End
   Begin VB.CommandButton cmdNovo 
      Caption         =   "Novo"
      Height          =   495
      Left            =   120
      TabIndex        =   3
      Top             =   7800
      Width           =   1215
   End
   Begin VB.CommandButton cmdProximaPagina 
      Caption         =   ">"
      Height          =   255
      Left            =   12240
      TabIndex        =   2
      Top             =   120
      Width           =   375
   End
   Begin VB.CommandButton cmdPaginaAnterior 
      Caption         =   "<"
      Height          =   255
      Left            =   11880
      TabIndex        =   1
      Top             =   120
      Width           =   375
   End
   Begin MSDataGridLib.DataGrid dgTransacoes 
      Height          =   5295
      Left            =   120
      TabIndex        =   0
      Top             =   480
      Width           =   12495
      _ExtentX        =   22040
      _ExtentY        =   9340
      _Version        =   393216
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
            LCID            =   1046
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
            LCID            =   1046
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
   Begin VB.Label lblPagina 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000D&
      Height          =   255
      Left            =   120
      TabIndex        =   20
      Top             =   120
      Width           =   8895
   End
   Begin VB.Label lblID_Transacao 
      Caption         =   "ID"
      Height          =   255
      Left            =   120
      TabIndex        =   19
      Top             =   6000
      Width           =   615
   End
   Begin VB.Label lblDescricao 
      Caption         =   "Descrição"
      Height          =   255
      Left            =   120
      TabIndex        =   15
      Top             =   6840
      Width           =   1455
   End
   Begin VB.Label lblStatus_Transacao 
      Caption         =   "Status"
      Height          =   255
      Left            =   6360
      TabIndex        =   14
      Top             =   6000
      Width           =   1455
   End
   Begin VB.Label lblData_Transacao 
      Caption         =   "Data"
      Height          =   255
      Left            =   4800
      TabIndex        =   13
      Top             =   6000
      Width           =   1455
   End
   Begin VB.Label lblValor_Transacao 
      Caption         =   "Valor"
      Height          =   255
      Left            =   3120
      TabIndex        =   12
      Top             =   6000
      Width           =   1455
   End
   Begin VB.Label lbNumeroCartao 
      Caption         =   "Número Cartão"
      Height          =   255
      Left            =   1200
      TabIndex        =   11
      Top             =   6000
      Width           =   1455
   End
End
Attribute VB_Name = "fCadTransacao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public parentForm As Form

Private PageSize As Integer
Private CurrentPage As Integer
Private TotalPaginas As Long
Private TotalRegistros As Long
Private rs As ADODB.Recordset

Private Enum FormStatus
    stVisualizando = 0
    stIncluindo = 1
    stEditando = 2
    stExcluindo = 3
End Enum

Private CurrentStatus As FormStatus
Private ColWidths() As Long
Private sUltimaBuscaSQL As String
Private bBuscaAtiva As Boolean

Private Sub cmdLimparCampos_Click()
    MFLimparCampos
    
    If Not MFSetStatus(CurrentStatus) Then
        MsgBox "Erro ao limpar campos.", vbCritical
        Exit Sub
    End If
End Sub

Private Sub dgTransacoes_ColResize(ByVal ColIndex As Integer, Cancel As Integer)
    If ColIndex >= 0 And ColIndex <= UBound(ColWidths) Then
        ColWidths(ColIndex) = dgTransacoes.Columns(ColIndex).Width
    End If
End Sub

Private Sub Form_Load()
    MFAjustarFormulario Me
    cbStatus_Transacao.Clear
    cbStatus_Transacao.AddItem ""
    cbStatus_Transacao.AddItem "Pendente"
    cbStatus_Transacao.AddItem "Aprovada"
    cbStatus_Transacao.AddItem "Cancelada"
    PageSize = 20
    CurrentPage = 1
    bBuscaAtiva = False
    ReDim ColWidths(5)
    ColWidths(0) = 1506
    ColWidths(1) = 1710
    ColWidths(2) = 1470
    ColWidths(3) = 1575
    ColWidths(4) = 4035
    ColWidths(5) = 1695
    Set rs = New ADODB.Recordset
    MFContarRegistros
    MFLimparCampos
    MFCarregarPagina "Todas as transações"
    MFSetStatus stVisualizando
End Sub

Private Sub MFContarRegistros(Optional ByVal sSQL As String = "")
    Dim rsCount As ADODB.Recordset
    If sSQL = "" Then
        Set rsCount = conn.Execute("SELECT COUNT(*) AS Total FROM TB_TRANSACOES")
    Else
        Set rsCount = conn.Execute("SELECT COUNT(*) AS Total FROM (" & sSQL & ") AS Sub")
    End If
    TotalRegistros = rsCount!Total
    TotalPaginas = Int((TotalRegistros + PageSize - 1) / PageSize)
    Set rsCount = Nothing
End Sub

Private Function MFSetStatus(novoStatus As FormStatus) As Boolean
    On Error GoTo TrataErro
    CurrentStatus = novoStatus
    Select Case CurrentStatus
        Case stIncluindo
            cmdNovo.Enabled = False
            cmdAlterar.Enabled = False
            cmdExcluir.Enabled = False
            cmdCancelar.Enabled = True
            cmdSalvar.Visible = True
            cmdSalvar.Enabled = True
            cbStatus_Transacao.Enabled = False
            txtID_Transacao.Enabled = False
            MFLimparCampos
            cbStatus_Transacao.Text = "Pendente"
            cmdBuscar.Enabled = False
            cmdLimparCampos.Enabled = True
        Case stEditando
            cmdNovo.Enabled = False
            cmdAlterar.Enabled = False
            cmdExcluir.Enabled = False
            cmdCancelar.Enabled = True
            cmdSalvar.Visible = True
            cmdSalvar.Enabled = True
            txtID_Transacao.Enabled = False
            cbStatus_Transacao.Enabled = True
            cmdBuscar.Enabled = False
            cmdLimparCampos.Enabled = False
        Case stExcluindo
            cmdNovo.Enabled = False
            cmdAlterar.Enabled = False
            cmdExcluir.Enabled = False
            cmdCancelar.Enabled = True
            cmdSalvar.Visible = False
            txtID_Transacao.Enabled = False
            cbStatus_Transacao.Enabled = False
            cmdBuscar.Enabled = False
            cmdLimparCampos.Enabled = False
        Case stVisualizando
            cmdNovo.Enabled = True
            cmdAlterar.Enabled = True
            cmdExcluir.Enabled = True
            cmdCancelar.Enabled = False
            cmdSalvar.Visible = False
            txtID_Transacao.Enabled = True
            cbStatus_Transacao.Enabled = True
            cmdBuscar.Enabled = True
            cmdLimparCampos.Enabled = True
    End Select
    MFAtualizarBotoesPagina
    MFSetStatus = True
    Exit Function
TrataErro:
    MsgBox "Ocorreu um erro ao tentar controlar o estado do formulário:" & vbCrLf & _
           Err.Number & " - " & Err.Description, vbCritical, "Erro"
    MFGravarLogErro Me.Name, Err.Number, Err.Description
    MFSetStatus = False
End Function

Private Sub MFLimparCampos()
    txtID_Transacao.Text = ""
    txtNumero_Cartao.Text = ""
    txtValor_Transacao.Text = ""
    txtData_Transacao.Text = ""
    txtDescricao.Text = ""
    cbStatus_Transacao.ListIndex = 0
End Sub

Private Sub MFAtualizarBotoesPagina()
    cmdPaginaAnterior.Enabled = (CurrentPage > 1 And TotalPaginas > 0)
    cmdProximaPagina.Enabled = (CurrentPage < TotalPaginas)
End Sub

Private Sub MFAtualizarLabelPagina(ByVal psMensagem As String)
    lblPagina.Caption = "Mostrando: Página " & CurrentPage & " de " & TotalPaginas & IIf(psMensagem = "", "", " - " & psMensagem)
End Sub

Private Sub MFFormatarColunasGrid()
    Dim i As Integer
    For i = 0 To UBound(ColWidths)
        dgTransacoes.Columns(i).Width = ColWidths(i)
    Next i
End Sub

Private Sub MFCarregarPagina(ByVal psMensagem As String)
    Dim sql As String
    Set dgTransacoes.DataSource = Nothing
    If Not rs Is Nothing Then
        If rs.State = adStateOpen Then rs.Close
    End If
    If bBuscaAtiva And sUltimaBuscaSQL <> "" Then
        sql = sUltimaBuscaSQL & " ORDER BY Id_Transacao OFFSET (" & (CurrentPage - 1) * PageSize & ") ROWS FETCH NEXT " & PageSize & " ROWS ONLY"
    Else
        sql = "SELECT Id_Transacao, Numero_Cartao, Valor_Transacao, Data_Transacao, Descricao, Status_Transacao " & _
              "FROM TB_TRANSACOES ORDER BY Id_Transacao " & _
              "OFFSET (" & (CurrentPage - 1) * PageSize & ") ROWS FETCH NEXT " & PageSize & " ROWS ONLY"
    End If
    If bBuscaAtiva And sUltimaBuscaSQL <> "" Then
        MFContarRegistros sUltimaBuscaSQL
    Else
        MFContarRegistros
    End If
    rs.Open sql, conn, adOpenForwardOnly, adLockReadOnly
    Set dgTransacoes.DataSource = rs
    MFFormatarColunasGrid
    MFAtualizarBotoesPagina
    MFAtualizarLabelPagina psMensagem
End Sub

Private Sub cmdProximaPagina_Click()
    If CurrentPage < TotalPaginas Then
        CurrentPage = CurrentPage + 1
        MFCarregarPagina "Todas as transações"
    End If
End Sub

Private Sub cmdPaginaAnterior_Click()
    If CurrentPage > 1 Then
        CurrentPage = CurrentPage - 1
        MFCarregarPagina "Todas as transações"
    End If
End Sub

Private Sub cmdNovo_Click()
    If Not MFSetStatus(stIncluindo) Then
        MsgBox "Erro ao iniciar inclusão.", vbCritical
        Exit Sub
    End If
End Sub

Private Sub cmdAlterar_Click()
    If txtID_Transacao.Text = "" Then
        MsgBox "Selecione uma transação para alterar.", vbExclamation
        Exit Sub
    End If
    
    If Not rs.EOF Then
        If txtID_Transacao.Text <> rs!Id_Transacao Then
            MsgBox "Selecione novamente a transação a ser alterada.", vbExclamation
            Exit Sub
        End If
    End If
    
    MFCarregarDadosCampos
    
    If cbStatus_Transacao.Text = "Aprovada" Then
        MsgBox "Transações aprovadas não podem ser editadas.", vbExclamation
        Exit Sub
    End If
    
    If Not MFSetStatus(stEditando) Then
        MsgBox "Erro ao iniciar edição.", vbCritical
        Exit Sub
    End If
End Sub

Private Sub cmdExcluir_Click()
    If txtID_Transacao.Text = "" Then
        MsgBox "Selecione uma transação para excluir.", vbExclamation
        Exit Sub
    End If
    
    If Not rs.EOF Then
        If txtID_Transacao.Text <> rs!Id_Transacao Then
            MsgBox "Selecione novamente a transação a ser excluída.", vbExclamation
            Exit Sub
        End If
    End If
    
    MFCarregarDadosCampos
    
    If cbStatus_Transacao.Text = "Aprovada" Then
        MsgBox "Transações aprovadas não podem ser excluídas.", vbExclamation
        Exit Sub
    End If
    
    If MsgBox("Deseja realmente excluir esta transação?", vbYesNo + vbQuestion) = vbYes Then
        On Error GoTo ErroExcluir
        conn.Execute "DELETE FROM TB_TRANSACOES WHERE Id_Transacao=" & txtID_Transacao.Text
        MFLimparCampos
        CurrentPage = 1
        bBuscaAtiva = False
        MFContarRegistros
        MFCarregarPagina "Todas as transações"
        MFSetStatus stVisualizando
    End If
    Exit Sub
ErroExcluir:
    MsgBox "Erro ao excluir transação: " & Err.Description, vbCritical
    MFGravarLogErro Me.Name, Err.Number, Err.Description
End Sub

Private Sub cmdSalvar_Click()
    On Error GoTo TrataErro
    If (CurrentStatus = stEditando Or CurrentStatus = stExcluindo) And txtID_Transacao.Text = "" Then
        MsgBox "ID da transação não definido.", vbExclamation
        Exit Sub
    End If
    If Trim(txtNumero_Cartao.Text) = "" Or Not IsNumeric(txtNumero_Cartao.Text) Or Len(txtNumero_Cartao.Text) <> 16 Then
        MsgBox "Número do cartão deve conter 16 dígitos numéricos.", vbExclamation
        Exit Sub
    End If
    If Trim(txtValor_Transacao.Text) = "" Or Not IsNumeric(txtValor_Transacao.Text) Or CDbl(txtValor_Transacao.Text) <= 0 Then
        MsgBox "Valor da transação deve ser numérico e maior que zero.", vbExclamation
        Exit Sub
    End If
    If Not IsDate(txtData_Transacao.Text) Then
        MsgBox "Data da transação inválida.", vbExclamation
        Exit Sub
    End If
    If Len(txtDescricao.Text) > 255 Then
        MsgBox "Descrição não pode exceder 255 caracteres.", vbExclamation
        Exit Sub
    End If
    If CurrentStatus = stEditando Or CurrentStatus = stIncluindo Then
        If Trim(cbStatus_Transacao.Text) = "" Then
            MsgBox "Status da transação é obrigatório.", vbExclamation
            Exit Sub
        End If
        Select Case cbStatus_Transacao.Text
            Case "Pendente", "Aprovada", "Cancelada"
            Case Else
                MsgBox "Status inválido. Selecione Pendente, Aprovada ou Cancelada.", vbExclamation
                Exit Sub
        End Select
    End If
    If CurrentStatus = stIncluindo Then
        conn.Execute "INSERT INTO TB_TRANSACOES (Numero_Cartao, Valor_Transacao, Data_Transacao, Descricao, Status_Transacao) " & _
                     "VALUES ('" & txtNumero_Cartao.Text & "', " & Replace(txtValor_Transacao.Text, ",", ".") & ", " & _
                     "'" & Format$(CDate(txtData_Transacao.Text), "yyyymmdd") & "', '" & Left(txtDescricao.Text, 255) & "', 'Pendente')"
    ElseIf CurrentStatus = stEditando Then
        conn.Execute "UPDATE TB_TRANSACOES SET " & _
                     "Numero_Cartao='" & txtNumero_Cartao.Text & "', " & _
                     "Valor_Transacao=" & Replace(txtValor_Transacao.Text, ",", ".") & ", " & _
                     "Data_Transacao='" & Format$(CDate(txtData_Transacao.Text), "yyyymmdd") & "', " & _
                     "Descricao=N'" & Left(txtDescricao.Text, 255) & "', " & _
                     "Status_Transacao='" & cbStatus_Transacao.Text & "' " & _
                     "WHERE Id_Transacao=" & txtID_Transacao.Text
    End If
    CurrentPage = 1
    bBuscaAtiva = False
    MFSetStatus stVisualizando
    MFBuscarRegistros "Apenas registros salvos"
    MFLimparCampos
    Exit Sub
TrataErro:
    MsgBox "Erro ao salvar transação: " & Err.Description, vbCritical
    MFGravarLogErro Me.Name, Err.Number, Err.Description
End Sub

Private Sub cmdCancelar_Click()
    MFLimparCampos
    txtID_Transacao.Text = ""
    MFSetStatus stVisualizando
    bBuscaAtiva = False
    MFCarregarPagina "Todas as transações"
End Sub

Private Sub dgTransacoes_DblClick()
    MFCarregarDadosCampos
End Sub

Private Sub MFCarregarDadosCampos()
    On Error GoTo TrataErro
    If rs Is Nothing Then Exit Sub
    If rs.EOF And rs.BOF Then Exit Sub
    If CurrentStatus <> stVisualizando Then
        MsgBox "Não é possível carregar dados do grid fora do modo de visualização.", vbExclamation
        Exit Sub
    End If
    If Not rs.EOF Then
        txtID_Transacao.Text = rs!Id_Transacao
        txtNumero_Cartao.Text = rs!Numero_Cartao
        txtValor_Transacao.Text = rs!Valor_Transacao
        txtData_Transacao.Text = Format$(rs!Data_Transacao, "dd/mm/yyyy")
        txtDescricao.Text = rs!Descricao
        cbStatus_Transacao.Text = rs!Status_Transacao
    End If
    Exit Sub
TrataErro:
    MsgBox "Erro ao carregar dados: " & Err.Description, vbCritical
    MFGravarLogErro Me.Name, Err.Number, Err.Description
End Sub

Private Sub cmdbuscar_Click()
    MFBuscarRegistros "Resultados da busca"
End Sub

Private Sub MFBuscarRegistros(ByVal psMensagem As String)
    Dim filtros() As String
    Dim idx As Integer
    Dim sSQL As String
    
    If CurrentStatus <> stVisualizando Then Exit Sub
    
    idx = -1
    
    If txtID_Transacao.Text <> "" Then
        idx = idx + 1: ReDim Preserve filtros(idx)
        filtros(idx) = "Id_Transacao=" & txtID_Transacao.Text
    End If
    
    If txtNumero_Cartao.Text <> "" Then
        idx = idx + 1: ReDim Preserve filtros(idx)
        filtros(idx) = "Numero_Cartao LIKE '%" & txtNumero_Cartao.Text & "%'"
    End If
    
    If txtValor_Transacao.Text <> "" Then
        If Not IsNumeric(txtValor_Transacao.Text) Then
            MsgBox "Valor da transação inválido para busca.", vbExclamation
            Exit Sub
        End If
        idx = idx + 1: ReDim Preserve filtros(idx)
        filtros(idx) = "Valor_Transacao=" & Replace(txtValor_Transacao.Text, ",", ".")
    End If
    
    If txtData_Transacao.Text <> "" Then
        If Not IsDate(txtData_Transacao.Text) Then
            MsgBox "Data da transação inválida para busca.", vbExclamation
            Exit Sub
        End If
        idx = idx + 1: ReDim Preserve filtros(idx)
        filtros(idx) = "Data_Transacao='" & Format$(CDate(txtData_Transacao.Text), "yyyymmdd") & "'"
    End If
    
    If txtDescricao.Text <> "" Then
        idx = idx + 1: ReDim Preserve filtros(idx)
        filtros(idx) = "Descricao LIKE '%" & txtDescricao.Text & "%'"
    End If
    
    If cbStatus_Transacao.Text <> "" Then
        Select Case cbStatus_Transacao.Text
            Case "Pendente", "Aprovada", "Cancelada"
                idx = idx + 1: ReDim Preserve filtros(idx)
                filtros(idx) = "Status_Transacao='" & cbStatus_Transacao.Text & "'"
            Case Else
                MsgBox "Status inválido para busca.", vbExclamation
                Exit Sub
        End Select
    End If
    
    If idx = -1 Then
        MsgBox "Preencha ao menos um campo para busca.", vbExclamation
        Exit Sub
    End If
    
    sSQL = "SELECT Id_Transacao, Numero_Cartao, Valor_Transacao, Data_Transacao, Descricao, Status_Transacao FROM TB_TRANSACOES WHERE " & _
           Join(filtros, " AND ")
    sUltimaBuscaSQL = sSQL
    bBuscaAtiva = True
    CurrentPage = 1
    MFContarRegistros sSQL
    MFCarregarPagina psMensagem
    
    If rs.EOF Then
        MsgBox "Nenhuma transação encontrada.", vbExclamation
    End If
End Sub

Private Sub cmdRecarregarTodasTransacoes_Click()
    MFLimparCampos
    txtID_Transacao.Text = ""
    bBuscaAtiva = False
    CurrentPage = 1
    MFSetStatus stVisualizando
    MFContarRegistros
    MFCarregarPagina "Todas as transações"
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set dgTransacoes.DataSource = Nothing
    If Not rs Is Nothing Then
        If rs.State = adStateOpen Then rs.Close
    End If
    Set rs = Nothing
End Sub

Private Sub txtData_Transacao_LostFocus()
    If txtData_Transacao.Text <> "" Then
        If Not IsDate(txtData_Transacao.Text) Then
            MsgBox "Data inválida. Use o formato dd/MM/yyyy", vbExclamation
            txtData_Transacao.SetFocus
            Exit Sub
        Else
            txtData_Transacao.Text = Format$(CDate(txtData_Transacao.Text), "dd/MM/yyyy")
        End If
    End If
End Sub

Private Sub txtID_Transacao_LostFocus()
    Dim wsMsg As String
    
    wsMsg = "Informe apenas números inteiros."
    
    If txtID_Transacao.Text <> "" Then
        If Not IsNumeric(txtID_Transacao.Text) Then
            MsgBox wsMsg, vbExclamation
            txtID_Transacao.SetFocus
            Exit Sub
        ElseIf CLng(txtID_Transacao.Text) <> Val(txtID_Transacao.Text) Then
            MsgBox wsMsg, vbExclamation
            txtID_Transacao.SetFocus
            Exit Sub
        End If
    End If
End Sub

Private Sub txtNumero_Cartao_LostFocus()
    Dim valor As String
    valor = Trim(txtNumero_Cartao.Text)
    
    If valor <> "" Then
        If Len(valor) <> 16 Or Not IsNumeric(valor) Or InStr(valor, ",") > 0 Then
            MsgBox "O número do cartão deve conter exatamente 16 dígitos numéricos.", vbExclamation
            txtNumero_Cartao.SetFocus
        End If
    End If
End Sub

Private Sub txtValor_Transacao_LostFocus()
    Dim valor As String
    Dim partes() As String
    Dim wsMsg As String
    
    valor = Trim(txtValor_Transacao.Text)
    
    wsMsg = "Informe um número com no máximo 2 casas decimais."
    
    If valor <> "" Then
        If Not IsNumeric(valor) Then
            MsgBox wsMsg, vbExclamation
            txtValor_Transacao.SetFocus
            Exit Sub
        End If
        
        partes = Split(valor, ".")
        If UBound(partes) = 1 Then
            If Len(partes(1)) > 2 Then
                MsgBox wsMsg, vbExclamation
                txtValor_Transacao.SetFocus
                Exit Sub
            End If
        End If
        
        txtValor_Transacao.Text = Format$(valor, "0.00")
    End If
End Sub

Private Sub cbStatus_Transacao_LostFocus()
    Dim valor As String
    valor = Trim(cbStatus_Transacao.Text)
    
    Select Case valor
        Case "", "Pendente", "Aprovada", "Cancelada"
            ' Valor válido, não faz nada
        Case Else
            MsgBox "Status inválido. Use apenas: Pendente, Aprovada ou Cancelada.", vbExclamation
            cbStatus_Transacao.SetFocus
    End Select
End Sub

Private Sub txtDescricao_LostFocus()
    If Len(txtDescricao.Text) > 255 Then
        MsgBox "A descrição não pode ter mais que 255 caracteres.", vbExclamation
        txtDescricao.SetFocus
    End If
End Sub
