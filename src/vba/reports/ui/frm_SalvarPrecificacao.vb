' ==============================================================================
' UserForm: frmSalvarPrecificacao                          [spec-010, Module 3]
' Camada: UI (apenas apresentação)
' Finalidade: Receber a identificação atual da precificação (nome, número,
'             tipo de frete e, em Exportações, a cotação do dólar), permitir a
'             edição e devolver a escolha (RF-02, RF-20).
'   - NÃO lê nem grava nomes definidos, formas, planilhas ou disco: quem chama
'     (mod_PriceTable_UiAdapter) entrega os valores por Carregar e lê o
'     resultado por Confirmado / NomeTabela / NumeroTabela / TipoFrete /
'     CotacaoDolar.
'   - Usa só as funções puras de mod_PriceTable_ParamService e
'     mod_PriceTable_Regioes.
'   - Segue o padrão visual do frmPacoteCustos: controles criados em tempo de
'     execução (sem arquivo .frx), fonte Aptos e botão principal cerúleo.
' Instalação: no Editor VBA, Inserir > UserForm; na janela Propriedades, mude
'   (Name) para frmSalvarPrecificacao; cole este código no módulo do formulário.
' ==============================================================================
Option Explicit

Private Const COR_CERULEO As Long = 7488020          ' RGB(20, 66, 114)
Private Const COR_AVISO As Long = 24767              ' RGB(191, 96, 0)
Private Const MARGEM As Single = 12
Private Const ALTURA_CAMPO As Single = 20
Private Const ALTURA_ROTULO As Single = 14

Private WithEvents txtNome As MSForms.TextBox
Private WithEvents txtNumero As MSForms.TextBox
Private WithEvents cmbTipoFrete As MSForms.ComboBox
Private WithEvents txtCotacaoDolar As MSForms.TextBox
Private WithEvents btnSalvar As MSForms.CommandButton
Private WithEvents btnCancelar As MSForms.CommandButton

Private lblCotacao As MSForms.Label
Private lblEstadoUf As MSForms.Label
Private lblRevisao As MSForms.Label
Private lblAvisos As MSForms.Label

Private m_Derivacao As Object                        ' Input Contract 01B (pode ser Nothing)
Private m_EstadoDestino As String                    ' AreaCartoes!E9
Private m_TopoDinamico As Single                     ' início da área que muda de altura
Private m_TemAvisos As Boolean
Private m_Ajustando As Boolean                       ' evita reentrada no txtNumero_Change

Private m_Confirmado As Boolean
Private m_NomeTabela As String
Private m_NumeroTabela As String
Private m_TipoFrete As String
Private m_CotacaoDolar As Double

' ------------------------------------------------------------------------------
' Interface pública (usada por PriceTable_SolicitarIdentificacao)
' ------------------------------------------------------------------------------
' Valores iniciais já escolhidos por quem chama (pipeline 3.1, passo 2).
' freteSugerido fora de "CIF"/"FOB" deixa a lista sem seleção (RF-02).
' cotacaoSugerida <= 0 deixa o campo vazio (RF-20).
Public Sub Carregar(ByVal nomeSugerido As String, ByVal numeroSugerido As String, ByVal freteSugerido As String, _
                    ByVal derivacao As Object, ByVal estadoDestino As String, _
                    Optional ByVal cotacaoSugerida As Double = 0)
    Dim i As Long
    Dim revisao As String

    Set m_Derivacao = derivacao
    m_EstadoDestino = estadoDestino

    txtNome.Text = Left$(Trim$(nomeSugerido), NOME_MAX)
    txtNumero.Text = SoDigitos(Trim$(numeroSugerido))

    cmbTipoFrete.ListIndex = -1
    For i = 0 To cmbTipoFrete.ListCount - 1
        If StrComp(CStr(cmbTipoFrete.List(i)), Trim$(freteSugerido), vbBinaryCompare) = 0 Then
            cmbTipoFrete.ListIndex = i
            Exit For
        End If
    Next i

    If cotacaoSugerida > 0 Then
        txtCotacaoDolar.Text = PriceTable_FormatarCotacao(cotacaoSugerida)
    Else
        txtCotacaoDolar.Text = vbNullString
    End If

    revisao = CampoDerivacao("revisao")
    If Len(revisao) = 0 Then revisao = "n" & ChrW(227) & "o identificada"
    lblRevisao.Caption = "Revis" & ChrW(227) & "o: " & revisao

    Call AtualizarTudo
End Sub

Public Property Get Confirmado() As Boolean
    Confirmado = m_Confirmado
End Property

Public Property Get NomeTabela() As String
    NomeTabela = m_NomeTabela
End Property

Public Property Get NumeroTabela() As String
    NumeroTabela = m_NumeroTabela
End Property

' "CIF" ou "FOB"
Public Property Get TipoFrete() As String
    TipoFrete = m_TipoFrete
End Property

' 0 fora de Exportações (RF-20)
Public Property Get CotacaoDolar() As Double
    CotacaoDolar = m_CotacaoDolar
End Property

' ------------------------------------------------------------------------------
' Montagem da tela
' ------------------------------------------------------------------------------
Private Sub UserForm_Initialize()
    Dim lbl As MSForms.Label
    Dim largura As Single
    Dim meia As Single
    Dim y As Single
    Dim item As Variant

    Me.Caption = "Salvar Precifica" & ChrW(231) & ChrW(227) & "o"
    Me.Width = 340
    Me.Height = 330
    largura = Me.InsideWidth - 2 * MARGEM
    meia = (largura - 12) / 2

    ' Nome da tabela
    y = MARGEM
    Set lbl = NovoRotulo("lblNome", "Nome da tabela:", MARGEM, y, largura)
    Set txtNome = Me.Controls.Add("Forms.TextBox.1", "txtNome")
    With txtNome
        .Left = MARGEM: .Top = y + ALTURA_ROTULO + 2: .Width = largura: .Height = ALTURA_CAMPO
        .MaxLength = NOME_MAX
        .Font.Name = "Aptos": .Font.Size = 10
    End With

    ' Número e tipo de frete, lado a lado
    y = txtNome.Top + ALTURA_CAMPO + 10
    Set lbl = NovoRotulo("lblNumero", "N" & ChrW(250) & "mero da tabela:", MARGEM, y, meia)
    Set lbl = NovoRotulo("lblTipoFrete", "Tipo de frete:", MARGEM + meia + 12, y, meia)

    Set txtNumero = Me.Controls.Add("Forms.TextBox.1", "txtNumero")
    With txtNumero
        .Left = MARGEM: .Top = y + ALTURA_ROTULO + 2: .Width = meia: .Height = ALTURA_CAMPO
        .MaxLength = NUMERO_MAX
        .Font.Name = "Aptos": .Font.Size = 10
    End With

    Set cmbTipoFrete = Me.Controls.Add("Forms.ComboBox.1", "cmbTipoFrete")
    With cmbTipoFrete
        .Left = MARGEM + meia + 12: .Top = txtNumero.Top: .Width = meia: .Height = ALTURA_CAMPO
        .Style = fmStyleDropDownList
        .Font.Name = "Aptos": .Font.Size = 10
        For Each item In PriceTable_TiposFrete()
            .AddItem CStr(item)
        Next item
        .ListIndex = -1
    End With

    ' Área dinâmica: cotação (só Exportações), Estado / UF, revisão e avisos
    m_TopoDinamico = txtNumero.Top + ALTURA_CAMPO + 10

    Set lblCotacao = NovoRotulo("lblCotacao", "Cota" & ChrW(231) & ChrW(227) & "o do d" & ChrW(243) & _
                                "lar (R$ por US$ 1,00):", MARGEM, m_TopoDinamico + 3, largura - meia - 12)
    Set txtCotacaoDolar = Me.Controls.Add("Forms.TextBox.1", "txtCotacaoDolar")
    With txtCotacaoDolar
        .Left = MARGEM + meia + 12: .Top = m_TopoDinamico: .Width = meia: .Height = ALTURA_CAMPO
        .MaxLength = 15
        .Font.Name = "Aptos": .Font.Size = 10
    End With

    Set lblEstadoUf = NovoRotulo("lblEstadoUf", vbNullString, MARGEM, m_TopoDinamico, largura)
    Set lblRevisao = NovoRotulo("lblRevisao", "Revis" & ChrW(227) & "o: n" & ChrW(227) & "o identificada", _
                                MARGEM, m_TopoDinamico, largura)

    Set lblAvisos = NovoRotulo("lblAvisos", vbNullString, MARGEM, m_TopoDinamico, largura)
    With lblAvisos
        .ForeColor = COR_AVISO
        .WordWrap = True
        .Visible = False
    End With

    Set btnCancelar = Me.Controls.Add("Forms.CommandButton.1", "btnCancelar")
    With btnCancelar
        .Caption = "Cancelar"
        .Width = 80: .Height = 26
        .Left = Me.InsideWidth - MARGEM - .Width
        .Cancel = True
        .Font.Name = "Aptos": .Font.Size = 9
    End With

    Set btnSalvar = Me.Controls.Add("Forms.CommandButton.1", "btnSalvar")
    With btnSalvar
        .Caption = "Salvar"
        .Width = 80: .Height = 26
        .Left = btnCancelar.Left - 8 - .Width
        .Default = True
        .BackColor = COR_CERULEO
        .ForeColor = RGB(255, 255, 255)
        .Font.Name = "Aptos": .Font.Size = 9: .Font.Bold = True
    End With

    ' Ordem de tabulação: nome, número, frete, cotação, Salvar, Cancelar
    txtNome.TabIndex = 0
    txtNumero.TabIndex = 1
    cmbTipoFrete.TabIndex = 2
    txtCotacaoDolar.TabIndex = 3
    btnSalvar.TabIndex = 4
    btnCancelar.TabIndex = 5

    Call AtualizarTudo
End Sub

Private Sub UserForm_Activate()
    On Error Resume Next
    txtNome.SetFocus
    txtNome.SelStart = 0
    txtNome.SelLength = Len(txtNome.Text)
    On Error GoTo 0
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
' Reações à digitação
' ------------------------------------------------------------------------------
Private Sub txtNome_Change()
    Call AtualizarBotaoSalvar
End Sub

Private Sub txtNumero_Change()
    Dim limpo As String

    If m_Ajustando Then Exit Sub
    ' Colagem com letras ou espaços: mantém só os dígitos
    limpo = SoDigitos(txtNumero.Text)
    If limpo <> txtNumero.Text Then
        m_Ajustando = True
        txtNumero.Text = limpo
        m_Ajustando = False
    End If
    Call AtualizarTudo
End Sub

' Só dígitos (RF-02); teclas de controle (Backspace, Ctrl+V...) passam
Private Sub txtNumero_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    If KeyAscii >= 32 And (KeyAscii < 48 Or KeyAscii > 57) Then KeyAscii = 0
End Sub

Private Sub cmbTipoFrete_Change()
    Call AtualizarBotaoSalvar
End Sub

Private Sub txtCotacaoDolar_Change()
    Call AtualizarBotaoSalvar
End Sub

' Número, vírgula e ponto (RF-20); teclas de controle passam
Private Sub txtCotacaoDolar_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    Select Case KeyAscii
        Case 0 To 31, 48 To 57, 44, 46
        Case Else: KeyAscii = 0
    End Select
End Sub

Private Sub AtualizarTudo()
    Call AtualizarEstadoUf
    Call AtualizarAvisos
    Call AjustarLayout
    Call AtualizarBotaoSalvar
End Sub

' "Estado / UF: Paraná (PR)" pela faixa do número digitado (RF-16)
Private Sub AtualizarEstadoUf()
    Dim uf As String
    Dim estado As String

    If PriceTable_RegiaoDoNumero(txtNumero.Text, uf, estado) Then
        lblEstadoUf.Caption = "Estado / UF: " & estado & " (" & uf & ")"
    ElseIf Len(txtNumero.Text) = 0 Then
        lblEstadoUf.Caption = "Estado / UF: informe o n" & ChrW(250) & "mero da tabela"
    Else
        lblEstadoUf.Caption = "Estado / UF: n" & ChrW(250) & "mero fora das faixas conhecidas"
    End If
End Sub

' PriceTable_ValidarIdentificacao -> lblAvisos (RF-16); avisos não bloqueiam
Private Sub AtualizarAvisos()
    Dim avisos As Collection
    Dim item As Variant
    Dim texto As String

    Set avisos = PriceTable_ValidarIdentificacao(txtNumero.Text, m_Derivacao, m_EstadoDestino)
    For Each item In avisos
        If Len(texto) > 0 Then texto = texto & vbLf
        texto = texto & ChrW(8226) & " " & CStr(item)
    Next item

    m_TemAvisos = (avisos.Count > 0)
    With lblAvisos
        .Caption = texto
        .Visible = m_TemAvisos
        If m_TemAvisos Then
            ' AutoSize com quebra de texto: mantém a largura e ajusta a altura
            .AutoSize = False
            .Width = Me.InsideWidth - 2 * MARGEM
            .AutoSize = True
            .Width = Me.InsideWidth - 2 * MARGEM
        End If
    End With
End Sub

' Reposiciona a área dinâmica e a altura do formulário
Private Sub AjustarLayout()
    Dim y As Single
    Dim exportacao As Boolean

    exportacao = PriceTable_EhExportacao(txtNumero.Text)
    lblCotacao.Visible = exportacao
    txtCotacaoDolar.Visible = exportacao
    txtCotacaoDolar.Enabled = exportacao

    y = m_TopoDinamico
    If exportacao Then
        lblCotacao.Top = y + 3
        txtCotacaoDolar.Top = y
        y = y + ALTURA_CAMPO + 10
    End If

    lblEstadoUf.Top = y
    y = y + ALTURA_ROTULO + 4
    lblRevisao.Top = y
    y = y + ALTURA_ROTULO + 8

    If m_TemAvisos Then
        lblAvisos.Top = y
        y = y + lblAvisos.Height + 8
    End If

    btnCancelar.Top = y + 4
    btnSalvar.Top = btnCancelar.Top
    Me.Height = Me.Height - Me.InsideHeight + btnSalvar.Top + btnSalvar.Height + MARGEM
End Sub

' Salvar: nome válido, número numa faixa, frete escolhido e, em Exportações,
' cotação válida (RF-02, RF-20)
Private Sub AtualizarBotaoSalvar()
    Dim valor As Double
    Dim ok As Boolean

    ok = PriceTable_IdentificacaoValida(txtNome.Text, txtNumero.Text, FreteSelecionado())
    If ok And PriceTable_EhExportacao(txtNumero.Text) Then
        ok = PriceTable_CotacaoValida(txtCotacaoDolar.Text, valor)
    End If
    btnSalvar.Enabled = ok
End Sub

Private Function FreteSelecionado() As String
    If cmbTipoFrete.ListIndex >= 0 Then FreteSelecionado = CStr(cmbTipoFrete.List(cmbTipoFrete.ListIndex))
End Function

' ------------------------------------------------------------------------------
' Confirmação / cancelamento (o formulário só se esconde; quem chamou lê a
' escolha e descarrega)
' ------------------------------------------------------------------------------
Private Sub btnSalvar_Click()
    Dim valor As Double

    Call AtualizarBotaoSalvar
    If Not btnSalvar.Enabled Then Exit Sub

    If m_TemAvisos Then
        If MsgBox("H" & ChrW(225) & " avisos na identifica" & ChrW(231) & ChrW(227) & "o. Salvar mesmo assim?", _
                  vbQuestion + vbYesNo + vbDefaultButton2) <> vbYes Then Exit Sub
    End If

    m_NomeTabela = Trim$(txtNome.Text)
    m_NumeroTabela = Trim$(txtNumero.Text)
    m_TipoFrete = FreteSelecionado()
    m_CotacaoDolar = 0
    If PriceTable_EhExportacao(m_NumeroTabela) Then
        If PriceTable_CotacaoValida(txtCotacaoDolar.Text, valor) Then m_CotacaoDolar = valor
    End If

    m_Confirmado = True
    Me.Hide
End Sub

Private Sub btnCancelar_Click()
    m_Confirmado = False
    Me.Hide
End Sub

' Fechar pelo X equivale a Cancelar (RF-02)
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        m_Confirmado = False
        Me.Hide
    End If
End Sub

' ------------------------------------------------------------------------------
' Auxiliares
' ------------------------------------------------------------------------------
Private Function CampoDerivacao(ByVal chave As String) As String
    If m_Derivacao Is Nothing Then Exit Function
    On Error Resume Next
    If m_Derivacao.Exists(chave) Then CampoDerivacao = Trim$(CStr(m_Derivacao(chave)))
    On Error GoTo 0
End Function

Private Function SoDigitos(ByVal texto As String) As String
    Dim i As Long
    Dim c As String
    For i = 1 To Len(texto)
        c = Mid$(texto, i, 1)
        If c >= "0" And c <= "9" Then SoDigitos = SoDigitos & c
    Next i
End Function
