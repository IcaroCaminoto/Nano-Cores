' ==============================================================================
' UserForm: frmSelecionarPrecificacao                      [spec-010, Module 4]
' Camada: UI (apenas apresentação)
' Finalidade: Listar as precificações salvas (lista recebida da spec-011 pelo
'             adapter) e devolver a escolhida, com a condição de pagamento e a
'             data de publicação da tabela (RF-11, RF-12).
'   - NÃO lê disco nem planilhas e NÃO chama o gerador: quem chama
'     (PriceTable_AbrirGeracao) entrega a lista por Carregar e lê o resultado
'     por ArquivoEscolhido / CondicaoPagamento / DataPublicacao.
'   - Ordena a lista pela data, da mais recente para a mais antiga, com a
'     função pura PriceTable_OrdenarPorDataDesc.
'   - Segue o padrão visual do frmPacoteCustos (controles criados em tempo de
'     execução, sem arquivo .frx).
' Instalação: no Editor VBA, Inserir > UserForm; na janela Propriedades, mude
'   (Name) para frmSelecionarPrecificacao; cole este código no módulo do
'   formulário.
' ==============================================================================
Option Explicit

Private Const COR_CERULEO As Long = 7488020          ' RGB(20, 66, 114)
Private Const COR_AVISO As Long = 24767              ' RGB(191, 96, 0)
Private Const MARGEM As Single = 12
Private Const ALTURA_CAMPO As Single = 20
Private Const ALTURA_ROTULO As Single = 14
Private Const CONDICAO_PADRAO As String = "30 dias"
Private Const CONDICAO_MAX As Long = 40

' Larguras das colunas visíveis (a 1ª coluna, o caminho do .csv, tem largura 0)
Private Const LARG_NOME As Single = 190
Private Const LARG_NUMERO As Single = 52
Private Const LARG_REVISAO As Single = 52
Private Const LARG_DATA As Single = 112

Private WithEvents lstPrecificacoes As MSForms.ListBox
Private WithEvents txtCondicaoPagamento As MSForms.TextBox
Private WithEvents txtDataPublicacao As MSForms.TextBox
Private WithEvents btnGerar As MSForms.CommandButton
Private WithEvents btnCancelar As MSForms.CommandButton

Private lblVazio As MSForms.Label
Private lblDataInvalida As MSForms.Label

Private m_ArquivoEscolhido As String
Private m_CondicaoPagamento As String
Private m_DataPublicacao As Date

' ------------------------------------------------------------------------------
' Interface pública (usada por PriceTable_AbrirGeracao)
' ------------------------------------------------------------------------------
' lista: Variant(1 To n, 1 To 5) do Integration Contract 02 (caminho, nome,
'        número, data e hora, revisão) ou Empty. A precificação atual (mesmo
'        nome e número, a mais recente) vem pré-selecionada.
Public Sub Carregar(ByVal lista As Variant, ByVal nomeAtual As String, ByVal numeroAtual As String)
    Dim ordenada As Variant
    Dim itens() As Variant
    Dim lin1 As Long, linN As Long, col1 As Long, colN As Long
    Dim i As Long, k As Long
    Dim n As Long

    lstPrecificacoes.Clear
    ordenada = PriceTable_OrdenarPorDataDesc(lista)

    If LimitesValidos(ordenada, lin1, linN, col1, colN) Then
        n = linN - lin1 + 1
        ReDim itens(0 To n - 1, 0 To 4)
        For i = lin1 To linN
            k = i - lin1
            itens(k, 0) = TextoCelula(ordenada(i, col1))                 ' caminho (oculto)
            itens(k, 1) = TextoCelula(ordenada(i, col1 + 1))             ' nome
            itens(k, 2) = TextoCelula(ordenada(i, col1 + 2))             ' número
            If colN - col1 >= 4 Then itens(k, 3) = TextoCelula(ordenada(i, col1 + 4))   ' revisão
            itens(k, 4) = DataHoraTexto(ordenada(i, col1 + 3))     ' salvo em
        Next i
        lstPrecificacoes.List = itens

        For k = 0 To n - 1
            If StrComp(CStr(itens(k, 1)), Trim$(nomeAtual), vbTextCompare) = 0 And _
               StrComp(CStr(itens(k, 2)), Trim$(numeroAtual), vbTextCompare) = 0 Then
                lstPrecificacoes.ListIndex = k
                Exit For
            End If
        Next k
    End If

    ' Lista vazia: o aviso ocupa o lugar da lista (RF-11)
    lstPrecificacoes.Visible = (lstPrecificacoes.ListCount > 0)
    lblVazio.Visible = Not lstPrecificacoes.Visible
    Call AtualizarBotaoGerar
End Sub

' Caminho completo do .csv escolhido; "" quando cancelado
Public Property Get ArquivoEscolhido() As String
    ArquivoEscolhido = m_ArquivoEscolhido
End Property

' RF-11: nunca vazia ("30 dias" quando o campo foi apagado)
Public Property Get CondicaoPagamento() As String
    CondicaoPagamento = m_CondicaoPagamento
End Property

' RF-11: data sem hora
Public Property Get DataPublicacao() As Date
    DataPublicacao = m_DataPublicacao
End Property

' ------------------------------------------------------------------------------
' Montagem da tela
' ------------------------------------------------------------------------------
Private Sub UserForm_Initialize()
    Dim lbl As MSForms.Label
    Dim largura As Single
    Dim y As Single
    Dim x As Single

    Me.Caption = "Gerar Tabela de Pre" & ChrW(231) & "os"
    largura = LARG_NOME + LARG_NUMERO + LARG_REVISAO + LARG_DATA + 22      ' + barra de rolagem
    Me.Width = largura + 2 * MARGEM + (Me.Width - Me.InsideWidth)
    Me.Height = 400

    y = MARGEM
    Set lbl = NovoRotulo("lblInstrucao", "Escolha a precifica" & ChrW(231) & ChrW(227) & "o salva:", MARGEM, y, largura)
    lbl.Font.Size = 10

    ' Cabeçalho das colunas (ListBox preenchido por .List não mostra ColumnHeads)
    y = y + ALTURA_ROTULO + 6
    x = MARGEM + 3
    Set lbl = NovoRotulo("lblColNome", "Nome da tabela", x, y, LARG_NOME): lbl.Font.Bold = True
    x = x + LARG_NOME
    Set lbl = NovoRotulo("lblColNumero", "N" & ChrW(250) & "mero", x, y, LARG_NUMERO): lbl.Font.Bold = True
    x = x + LARG_NUMERO
    Set lbl = NovoRotulo("lblColRevisao", "Revis" & ChrW(227) & "o", x, y, LARG_REVISAO): lbl.Font.Bold = True
    x = x + LARG_REVISAO
    Set lbl = NovoRotulo("lblColData", "Salvo em", x, y, LARG_DATA): lbl.Font.Bold = True

    Set lstPrecificacoes = Me.Controls.Add("Forms.ListBox.1", "lstPrecificacoes")
    With lstPrecificacoes
        .Left = MARGEM: .Top = y + ALTURA_ROTULO + 2: .Width = largura: .Height = 170
        .ColumnCount = 5
        .ColumnWidths = "0 pt;" & LARG_NOME & " pt;" & LARG_NUMERO & " pt;" & LARG_REVISAO & " pt;" & LARG_DATA & " pt"
        .BoundColumn = 1
        .Font.Name = "Aptos": .Font.Size = 10
    End With

    Set lblVazio = NovoRotulo("lblVazio", "Nenhuma precifica" & ChrW(231) & ChrW(227) & "o salva.", _
                              MARGEM + 8, lstPrecificacoes.Top + 8, largura - 16)
    With lblVazio
        .ForeColor = COR_AVISO
        .Font.Size = 10
        .Visible = False
    End With

    ' Condição de pagamento e data de publicação (RF-11)
    y = lstPrecificacoes.Top + lstPrecificacoes.Height + 12
    Set lbl = NovoRotulo("lblCondicao", "Condi" & ChrW(231) & ChrW(227) & "o de pagamento:", MARGEM, y + 3, 150)
    Set txtCondicaoPagamento = Me.Controls.Add("Forms.TextBox.1", "txtCondicaoPagamento")
    With txtCondicaoPagamento
        .Left = MARGEM + 156: .Top = y: .Width = 160: .Height = ALTURA_CAMPO
        .MaxLength = CONDICAO_MAX
        .MultiLine = False
        .Font.Name = "Aptos": .Font.Size = 10
    End With

    y = y + ALTURA_CAMPO + 8
    Set lbl = NovoRotulo("lblData", "Data de publica" & ChrW(231) & ChrW(227) & "o:", MARGEM, y + 3, 150)
    Set txtDataPublicacao = Me.Controls.Add("Forms.TextBox.1", "txtDataPublicacao")
    With txtDataPublicacao
        .Left = MARGEM + 156: .Top = y: .Width = 90: .Height = ALTURA_CAMPO
        .MaxLength = 10
        .Font.Name = "Aptos": .Font.Size = 10
    End With
    Set lblDataInvalida = NovoRotulo("lblDataInvalida", "Data inv" & ChrW(225) & "lida (dd/mm/aaaa)", _
                                     txtDataPublicacao.Left + txtDataPublicacao.Width + 8, y + 3, 150)
    With lblDataInvalida
        .ForeColor = COR_AVISO
        .Visible = False
    End With

    Set btnCancelar = Me.Controls.Add("Forms.CommandButton.1", "btnCancelar")
    With btnCancelar
        .Caption = "Cancelar"
        .Width = 80: .Height = 26
        .Left = Me.InsideWidth - MARGEM - .Width
        .Top = y + ALTURA_CAMPO + 14
        .Cancel = True
        .Font.Name = "Aptos": .Font.Size = 9
    End With

    Set btnGerar = Me.Controls.Add("Forms.CommandButton.1", "btnGerar")
    With btnGerar
        .Caption = "Gerar"
        .Width = 80: .Height = 26
        .Left = btnCancelar.Left - 8 - .Width
        .Top = btnCancelar.Top
        .Default = True
        .BackColor = COR_CERULEO
        .ForeColor = RGB(255, 255, 255)
        .Font.Name = "Aptos": .Font.Size = 9: .Font.Bold = True
    End With

    lstPrecificacoes.TabIndex = 0
    txtCondicaoPagamento.TabIndex = 1
    txtDataPublicacao.TabIndex = 2
    btnGerar.TabIndex = 3
    btnCancelar.TabIndex = 4

    ' Valores iniciais a cada abertura (RF-11)
    txtCondicaoPagamento.Text = CONDICAO_PADRAO
    txtDataPublicacao.Text = DataTexto(Date)

    Me.Height = Me.Height - Me.InsideHeight + btnGerar.Top + btnGerar.Height + MARGEM
    Call AtualizarBotaoGerar
End Sub

Private Function NovoRotulo(ByVal nomeControle As String, ByVal texto As String, ByVal esquerda As Single, _
                            ByVal topo As Single, ByVal largura As Single) As MSForms.Label
    Dim lbl As MSForms.Label
    Set lbl = Me.Controls.Add("Forms.Label.1", nomeControle)
    With lbl
        .Caption = texto
        .Left = esquerda: .Top = topo: .Width = largura: .Height = ALTURA_ROTULO
        .Font.Name = "Aptos": .Font.Size = 9
    End With
    Set NovoRotulo = lbl
End Function

' ------------------------------------------------------------------------------
' Reações
' ------------------------------------------------------------------------------
Private Sub lstPrecificacoes_Click()
    Call AtualizarBotaoGerar
End Sub

Private Sub lstPrecificacoes_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Call AtualizarBotaoGerar
    If btnGerar.Enabled Then Call Gerar
End Sub

Private Sub txtDataPublicacao_Change()
    Call AtualizarBotaoGerar
End Sub

' Só dígitos e barra; teclas de controle (Backspace, Ctrl+V...) passam
Private Sub txtDataPublicacao_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    Select Case KeyAscii
        Case 0 To 31, 47 To 57
        Case Else: KeyAscii = 0
    End Select
End Sub

' Gerar: um item selecionado e uma data válida (RF-11)
Private Sub AtualizarBotaoGerar()
    Dim d As Date
    Dim dataOk As Boolean

    dataOk = TentarDataDMA(txtDataPublicacao.Text, d)
    lblDataInvalida.Visible = Not dataOk
    btnGerar.Enabled = dataOk And lstPrecificacoes.ListIndex >= 0
End Sub

' ------------------------------------------------------------------------------
' Confirmação / cancelamento (o formulário só se esconde; quem chamou lê a
' escolha e descarrega)
' ------------------------------------------------------------------------------
Private Sub btnGerar_Click()
    Call AtualizarBotaoGerar
    If btnGerar.Enabled Then Call Gerar
End Sub

Private Sub Gerar()
    Dim d As Date
    Dim condicao As String

    If lstPrecificacoes.ListIndex < 0 Then Exit Sub
    If Not TentarDataDMA(txtDataPublicacao.Text, d) Then Exit Sub

    ' Sem quebras de linha; vazio volta a "30 dias" (RF-11)
    condicao = Replace(Replace(txtCondicaoPagamento.Text, vbCr, " "), vbLf, " ")
    condicao = Trim$(condicao)
    If Len(condicao) = 0 Then condicao = CONDICAO_PADRAO

    m_ArquivoEscolhido = CStr(lstPrecificacoes.List(lstPrecificacoes.ListIndex, 0))
    m_CondicaoPagamento = Left$(condicao, CONDICAO_MAX)
    m_DataPublicacao = d
    Me.Hide
End Sub

Private Sub btnCancelar_Click()
    m_ArquivoEscolhido = vbNullString
    Me.Hide
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        m_ArquivoEscolhido = vbNullString
        Me.Hide
    End If
End Sub

' ------------------------------------------------------------------------------
' Auxiliares
' ------------------------------------------------------------------------------
' Matriz 2D com ao menos 4 colunas (Integration Contract 02)
Private Function LimitesValidos(ByVal m As Variant, ByRef lin1 As Long, ByRef linN As Long, _
                                ByRef col1 As Long, ByRef colN As Long) As Boolean
    If Not IsArray(m) Then Exit Function
    On Error GoTo Invalida
    lin1 = LBound(m, 1): linN = UBound(m, 1)
    col1 = LBound(m, 2): colN = UBound(m, 2)
    On Error GoTo 0
    LimitesValidos = (linN >= lin1 And colN - col1 >= 3)
    Exit Function
Invalida:
    LimitesValidos = False
End Function

Private Function TextoCelula(ByVal v As Variant) As String
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    TextoCelula = Trim$(CStr(v))
End Function

' dd/mm/aaaa hh:mm:ss, com barras e dois-pontos literais (independe da localidade)
Private Function DataHoraTexto(ByVal v As Variant) As String
    If VarType(v) = vbDate Then
        DataHoraTexto = Format$(v, "dd\/mm\/yyyy hh\:nn\:ss")
    Else
        DataHoraTexto = TextoCelula(v)
    End If
End Function

Private Function DataTexto(ByVal d As Date) As String
    DataTexto = Format$(d, "dd\/mm\/yyyy")
End Function

' ==============================================================================
' Função Privada: TentarDataDMA
' Finalidade: Ler "dd/mm/aaaa" (dia e mês com 1 ou 2 dígitos, ano com 4) por
'             DateSerial, recusando datas que não existem (31/02, 29/02 fora de
'             ano bissexto). Substitui Util_TentarData (spec-015, mod_DataUtils)
'             enquanto ela não existir; não depende da localidade do Windows,
'             ao contrário de IsDate/CDate.
' ==============================================================================
Private Function TentarDataDMA(ByVal textoData As String, ByRef outData As Date) As Boolean
    Dim partes() As String
    Dim dia As Long, mes As Long, ano As Long
    Dim d As Date

    partes = Split(Trim$(textoData), "/")
    If UBound(partes) <> 2 Then Exit Function
    If Len(partes(0)) < 1 Or Len(partes(0)) > 2 Then Exit Function
    If Len(partes(1)) < 1 Or Len(partes(1)) > 2 Then Exit Function
    If Len(partes(2)) <> 4 Then Exit Function
    If (partes(0) & partes(1) & partes(2)) Like "*[!0-9]*" Then Exit Function

    dia = CLng(partes(0)): mes = CLng(partes(1)): ano = CLng(partes(2))
    If ano < 1900 Or mes < 1 Or mes > 12 Or dia < 1 Or dia > 31 Then Exit Function

    d = DateSerial(ano, mes, dia)
    If Day(d) <> dia Or Month(d) <> mes Or Year(d) <> ano Then Exit Function

    outData = d
    TentarDataDMA = True
End Function
