Attribute VB_Name = "mod_PriceTable_UiAdapter"
' ==============================================================================
' Módulo: mod_PriceTable_UiAdapter
' Camada: Excel Adapter (Tabela de Preços) - NÃO vai para a DLL  [spec-010, Module 2]
' Finalidade: Ligar a planilha, os nomes definidos e os formulários às regras
'             puras da identificação da precificação:
'   - Pricing_SalvarPrecificacao      : macro do botão Salvar Precificação
'   - PriceTable_EditarIdentificacao  : macro do clique na caixa da coluna A
'   - PriceTable_AbrirGeracao         : botão "Gerar Tabela de Preços" do painel
'   - PriceTable_SolicitarIdentificacao : frmSalvarPrecificacao + gravação +
'                                       caixa + salvamento da spec-011 (3.1)
'   - PriceTable_SincronizarCaixaIdentificacao : caixa em A1:A8 (RF-05 a RF-07)
'   - PriceTable_EstadoIdentificacao  : identificada / herdada / ausente (RF-03)
'   - PriceTable_TentarRecuperarIdentificacao : último .csv (spec-011, RF-13)
'   - PriceTable_AoAbrirDemonstrativo : Workbook_Open (recuperação, herança e
'                                       nova revisão silenciosa; RF-13/14/17)
'   - PriceTable_AoFecharDemonstrativo : Workbook_BeforeClose (cancela o
'                                       temporizador da barra de status)
'   - PriceTable_DefinirIdentificacao : gravação sem formulário (Engine, RF-18)
'   - PriceTable_Obter*               : leitura dos nomes definidos cfg_*
'   - PriceTable_AntesDeSalvar        : Workbook_BeforeSave, bloqueio do
'                                       "Salvar como" (RF-19)
'   - PriceTable_NovaRevisao          : botão Nova revisão (RF-19), com as
'                                       regras de nome da spec-012 (Module 1)
' Integrações: a spec-011 (salvar, listar, recuperar) é chamada diretamente,
'   porque os módulos dela vão no mesmo projeto e um erro levantado dentro de
'   uma macro chamada por Application.Run não volta para quem chamou. A
'   spec-008 ainda é chamada por Application.Run, qualificada pelo nome deste
'   arquivo, para o projeto compilar antes dela existir (Critério 7).
' Dependências: mod_PriceTable_ParamService, mod_PriceTable_Regioes,
'   mod_PriceTable_PersistAdapter (spec-011, Integration Contracts 01, 02 e 04),
'   mod_PricingSchema (ABA_PARAMETROS, CELULA_UF), clsListState (localiza a
'   aba da CfPcfic), formulários frmSalvarPrecificacao e
'   frmSelecionarPrecificacao (abertos por nome, late binding).
'   mod_Engine_NomenclaturaService (spec-012, Module 1: nomes das revisões),
'   mod_DataUtils (Util_Texto, Util_ArquivoExiste).
' Faixa de erros: 1200-1249 (spec-010).
' Encoding: strings funcionais em ASCII; acentos via ChrW (encoding-rules).
' ==============================================================================

Option Explicit

' ---- Macros e formas (Module 2) ---------------------------------------------
Public Const MACRO_SALVAR_PRECIFICACAO As String = "Pricing_SalvarPrecificacao"
Public Const MACRO_EDITAR_IDENTIFICACAO As String = "PriceTable_EditarIdentificacao"
Public Const MACRO_GERAR_TABELA As String = "PriceTable_AbrirGeracao"
Public Const MACRO_NOVA_REVISAO As String = "PriceTable_NovaRevisao"
Public Const FORMA_IDENTIFICACAO As String = "caixaIdentificacaoPrecificacao"
Public Const FORMA_SALVAR_PRECIFICACAO As String = "botaoSalvarPrecificacao"
Public Const FORMA_NOVA_REVISAO As String = "botaoNovaRevisao"

' ---- Nomes definidos (Input Contract 01) -------------------------------------
Public Const NOME_CFG_NOME As String = "cfg_NomeTabelaPrecos"
Public Const NOME_CFG_NUMERO As String = "cfg_NumeroTabelaPrecos"
Public Const NOME_CFG_FRETE As String = "cfg_TipoFreteTabela"
Public Const NOME_CFG_ORIGEM As String = "cfg_OrigemIdentificacao"
Public Const NOME_CFG_COTACAO As String = "cfg_CotacaoDolarTabela"

' ---- Estado da identificação (RF-03) -----------------------------------------
Public Const ID_AUSENTE As Long = 0
Public Const ID_IDENTIFICADA As Long = 1
Public Const ID_HERDADA As Long = 2

' ---- Nova revisão (RF-19): retorno de PriceTable_PlanejarNovaRevisao ----------
Public Const NR_OK As Long = 0
Public Const NR_FORA_DO_PADRAO As Long = 1
Public Const NR_JA_EXISTE As Long = 2

' ---- Erros (faixa 1200-1249) -------------------------------------------------
Public Const ERR_ESTRUTURA_PROTEGIDA As Long = vbObjectError + 1201
Public Const ERR_ABA_PRECIFICACAO As Long = vbObjectError + 1202

' ---- Integração com a spec-008 (Application.Run) --------------------------------
Private Const RUN_GERAR As String = "PriceTable_GerarTabela"
Private Const SPEC_PDF As String = "spec-008"
Private Const ERR_RUN_FALHOU As Long = 1004                ' Application.Run: macro inexistente

' ---- Nova revisão (RF-19) --------------------------------------------------------
Private Const FORMATO_XLSM As Long = 52                    ' xlOpenXMLWorkbookMacroEnabled
Private Const FILTRO_XLSM As String = "*.xlsm"

' ---- Formulários (abertos por nome) --------------------------------------------
Private Const FORM_SALVAR As String = "frmSalvarPrecificacao"
Private Const FORM_SELECIONAR As String = "frmSelecionarPrecificacao"

' ---- Formatação da caixa (RF-06) -----------------------------------------------
Private Const COR_CERULEO As Long = 7488020                ' RGB(20, 66, 114)
Private Const COR_TEXTO_CAIXA As Long = 16777215           ' RGB(255, 255, 255)
Private Const FONTE_CAIXA As String = "Aptos"
Private Const TAMANHO_FONTE_CAIXA As Single = 14
Private Const AREA_CAIXA As String = "A1:A8"

' ---- Estado de módulo ----------------------------------------------------------
Private mPermitirSalvarComo As Boolean          ' RF-19: libera o SaveAs da Nova revisão
Private m_ModoTeste As Boolean                  ' testes: sem MsgBox
Private m_UltimaMensagem As String              ' testes: última mensagem
Private m_IntegracaoOk As Boolean               ' resultado da última integração
Private m_TextoStatus As String                 ' mensagem do RF-13 na barra de status
Private m_HoraLimpezaStatus As Date             ' hora do Application.OnTime pendente (0 = nenhum)

' ==============================================================================
' MACROS DOS BOTÕES
' ==============================================================================

' Botão Salvar Precificação (RF-01) e clique na caixa (RF-08): mesmo fluxo.
Public Sub Pricing_SalvarPrecificacao()
    Call PriceTable_SolicitarIdentificacao
End Sub

Public Sub PriceTable_EditarIdentificacao()
    Call PriceTable_SolicitarIdentificacao
End Sub

' ==============================================================================
' Procedimento: PriceTable_AbrirGeracao (pipeline 3.3)
' Finalidade: Botão "Gerar Tabela de Preços" do painel Opções. Garante a
'             identificação (RF-10, RF-14), lista as precificações salvas
'             (spec-011) e entrega a escolhida ao gerador (spec-008).
' ==============================================================================
Public Sub PriceTable_AbrirGeracao()
    Dim estado As Long
    Dim derivacao As Object
    Dim nomeRec As String, numeroRec As String, freteRec As String
    Dim cotacaoRec As Double
    Dim lista As Variant
    Dim frm As Object
    Dim arquivo As String
    Dim condicao As String
    Dim dataPublicacao As Date

    estado = PriceTable_EstadoIdentificacao()

    Select Case estado
        Case ID_AUSENTE
            ' RF-13: a recuperação só roda sem nome e sem número gravados
            If Len(PriceTable_ObterNomeTabela()) = 0 And Len(PriceTable_ObterNumeroTabela()) = 0 Then
                Call PriceTable_TentarRecuperarIdentificacao(nomeRec, numeroRec, freteRec, cotacaoRec)
            End If
            Mostrar "Antes de gerar a tabela de pre" & ChrW(231) & "os, salve a precifica" & ChrW(231) & ChrW(227) & _
                    "o informando o nome e o n" & ChrW(250) & "mero da tabela.", vbInformation
            If Not PriceTable_SolicitarIdentificacao(nomeRec, numeroRec, freteRec, cotacaoRec) Then Exit Sub

        Case ID_HERDADA
            Set derivacao = DerivacaoAtual()
            Mostrar "Este demonstrativo veio de outra pasta de tabela. Confirme o nome e o n" & ChrW(250) & _
                    "mero da tabela antes de gerar.", vbExclamation
            If Not PriceTable_SolicitarIdentificacao(CStr(derivacao("nome")), CStr(derivacao("numero"))) Then Exit Sub
    End Select

    ' Lista das precificações salvas (spec-011, Integration Contract 02)
    If Not ListarPrecificacoesSalvas(lista) Then Exit Sub

    Set frm = AbrirFormulario(FORM_SELECIONAR)
    If frm Is Nothing Then Exit Sub

    frm.Carregar lista, PriceTable_ObterNomeTabela(), PriceTable_ObterNumeroTabela()
    frm.Show vbModal
    arquivo = frm.ArquivoEscolhido
    If Len(arquivo) > 0 Then
        condicao = frm.CondicaoPagamento
        dataPublicacao = frm.DataPublicacao
    End If
    Unload frm
    Set frm = Nothing

    If Len(arquivo) = 0 Then Exit Sub

    ' Geração (spec-008, Integration Contract 03): a spec-008 mostra as próprias
    ' mensagens; aqui só a macro inexistente é tratada.
    Call ExecutarIntegracao(RUN_GERAR, SPEC_PDF, arquivo, condicao, dataPublicacao)
End Sub

' ==============================================================================
' Função: PriceTable_SolicitarIdentificacao (pipeline 3.1)
' Finalidade: Abrir o frmSalvarPrecificacao, gravar a identificação confirmada
'             (RF-03), sincronizar a caixa (RF-05/RF-07) e acionar o salvamento
'             da spec-011 (RF-04).
' Parâmetros (opcionais): valores sugeridos pela recuperação (RF-13) ou pela
'   derivação na herança (RF-14). Cada campo vazio cai na identificação
'   gravada e, depois, na derivação do arquivo e da pasta (RF-15). O frete não
'   tem derivação: sem sugestão nem valor gravado, começa sem seleção.
'   cotacaoSugerida (acréscimo ao Module 2): cotação recuperada (RF-13/RF-20).
' Retorno: False se o usuário cancelou ou se a gravação falhou; True quando a
'          identificação foi gravada, mesmo que o salvamento da spec-011 falhe
'          (RF-04).
' ==============================================================================
Public Function PriceTable_SolicitarIdentificacao(Optional ByVal nomeSugerido As String = vbNullString, _
                                                  Optional ByVal numeroSugerido As String = vbNullString, _
                                                  Optional ByVal freteSugerido As String = vbNullString, _
                                                  Optional ByVal cotacaoSugerida As Double = 0) As Boolean
    Dim derivacao As Object
    Dim nome As String, numero As String, frete As String
    Dim cotacao As Double
    Dim frm As Object
    Dim estadoExcel As Variant
    Dim errNum As Long, errDesc As String
    Dim caminhoCsv As String

    ' 1. Identificação atual, derivação e estado de destino
    Set derivacao = DerivacaoAtual()

    ' 2. Valores iniciais, campo a campo: sugerido > gravado > derivado
    nome = PrimeiroNaoVazio(nomeSugerido, PriceTable_ObterNomeTabela(), CStr(derivacao("nome")))
    numero = PrimeiroNaoVazio(numeroSugerido, PriceTable_ObterNumeroTabela(), CStr(derivacao("numero")))
    frete = PrimeiroNaoVazio(FreteNormalizado(freteSugerido), PriceTable_ObterTipoFrete(), vbNullString)
    cotacao = cotacaoSugerida
    If cotacao <= 0 Then cotacao = PriceTable_ObterCotacaoDolar()

    Set frm = AbrirFormulario(FORM_SALVAR)
    If frm Is Nothing Then Exit Function

    frm.Carregar nome, numero, frete, derivacao, EstadoDestino(), cotacao
    frm.Show vbModal

    ' 3. Cancelado: nada muda
    If Not frm.Confirmado Then
        Unload frm
        Exit Function
    End If
    nome = frm.NomeTabela
    numero = frm.NumeroTabela
    frete = frm.TipoFrete
    cotacao = frm.CotacaoDolar
    Unload frm
    Set frm = Nothing

    ' 4 a 7. Grava os nomes definidos e a caixa, com a tela congelada
    estadoExcel = CapturarEstadoExcel()
    On Error GoTo FalhaGravacao
    Application.ScreenUpdating = False
    Call GravarIdentificacao(nome, numero, frete, cotacao, True)
    Call PriceTable_SincronizarCaixaIdentificacao(nome, numero, frete, False)
    Call RestaurarEstadoExcel(estadoExcel)
    On Error GoTo 0

    ' 8. Salvamento do instantâneo (spec-011, Integration Contract 01)
    If SalvarInstantaneo(nome, numero, frete, cotacao, caminhoCsv) Then
        Mostrar "Precifica" & ChrW(231) & ChrW(227) & "o salva: " & NomeDoArquivo(caminhoCsv), vbInformation
    End If

    ' 9. A identificação vale mesmo sem o .csv
    PriceTable_SolicitarIdentificacao = True
    Exit Function

FalhaGravacao:
    errNum = Err.Number
    errDesc = Err.Description
    Call RestaurarEstadoExcel(estadoExcel)
    Mostrar "N" & ChrW(227) & "o foi poss" & ChrW(237) & "vel salvar a identifica" & ChrW(231) & ChrW(227) & _
            "o da precifica" & ChrW(231) & ChrW(227) & "o." & vbCrLf & vbCrLf & _
            "Erro " & ErroLegivel(errNum) & ": " & errDesc, vbCritical
End Function

' ==============================================================================
' Função: PriceTable_DefinirIdentificacao (RF-18, Integration Contract 05)
' Finalidade: Gravar a identificação sem formulário (usada pelo Engine ao criar
'             o demonstrativo, spec-012). Não chama a spec-011 nem salva o
'             arquivo. Erros de gravação sobem para quem chamou.
' Retorno: False (sem gravar nada) para identificação inválida ou cotação
'          negativa; True quando gravou. Cotação 0 = não informada: a gravada
'          continua como está.
' ==============================================================================
Public Function PriceTable_DefinirIdentificacao(ByVal nome As String, ByVal numero As String, ByVal tipoFrete As String, _
                                                Optional ByVal cotacaoDolar As Double = 0) As Boolean
    Dim estadoExcel As Variant
    Dim errNum As Long, errDesc As String, errSrc As String

    If Not PriceTable_IdentificacaoValida(nome, numero, tipoFrete) Then Exit Function
    If cotacaoDolar < 0 Then Exit Function

    nome = Trim$(nome)
    numero = Trim$(numero)

    estadoExcel = CapturarEstadoExcel()
    On Error GoTo Falha
    Application.ScreenUpdating = False
    Call GravarIdentificacao(nome, numero, tipoFrete, cotacaoDolar, (cotacaoDolar > 0))
    Call PriceTable_SincronizarCaixaIdentificacao(nome, numero, tipoFrete, False)
    Call RestaurarEstadoExcel(estadoExcel)

    PriceTable_DefinirIdentificacao = True
    Exit Function

Falha:
    errNum = Err.Number: errDesc = Err.Description: errSrc = Err.Source
    Call RestaurarEstadoExcel(estadoExcel)
    Err.Raise errNum, errSrc, errDesc
End Function

' ==============================================================================
' Procedimento: PriceTable_SincronizarCaixaIdentificacao (pipeline 3.2)
' Finalidade: Criar ou atualizar a caixa caixaIdentificacaoPrecificacao sobre
'             A1:A8 da aba da CfPcfic, com o texto do RF-05 e a formatação do
'             RF-06. A forma existente é reaproveitada (nunca duplica) e a
'             formatação é reaplicada para desfazer mudanças manuais.
'             A aba protegida é desprotegida durante a operação e protegida de
'             novo no fim, inclusive em erro.
' Erro: ERR_ABA_PRECIFICACAO se a tabela CfPcfic não for encontrada.
' ==============================================================================
Public Sub PriceTable_SincronizarCaixaIdentificacao(ByVal nome As String, ByVal numero As String, ByVal tipoFrete As String, _
                                                    Optional ByVal herdada As Boolean = False)
    Dim ws As Worksheet
    Dim shp As Shape
    Dim area As Range
    Dim l As Double, t As Double, w As Double, h As Double
    Dim uf As String, estado As String
    Dim revisao As String
    Dim cotacao As Double
    Dim protecao As Variant
    Dim colunaOculta As Boolean
    Dim errNum As Long, errDesc As String, errSrc As String

    Set ws = AbaPrecificacao()
    If ws Is Nothing Then
        Err.Raise ERR_ABA_PRECIFICACAO, "PriceTable_SincronizarCaixaIdentificacao", _
                  "Tabela " & TABELA_PRECIFICACAO & " n" & ChrW(227) & "o encontrada neste arquivo."
    End If

    ' Texto: UF pela faixa, revisão do arquivo atual, cotação só em Exportações
    Call PriceTable_RegiaoDoNumero(numero, uf, estado)
    revisao = CStr(DerivacaoAtual()("revisao"))
    If PriceTable_EhExportacao(numero) Then cotacao = PriceTable_ObterCotacaoDolar()

    protecao = PriceTable_DesprotegerAba(ws)
    On Error GoTo Falha

    ' Geometria de A1:A8. Com a coluna A oculta, ela é reexibida durante a
    ' operação: a forma fica ancorada na largura real da coluna e, com
    ' xlMoveAndSize, some quando a coluna volta a ser ocultada (Critério 4).
    colunaOculta = ws.Columns(1).Hidden
    If colunaOculta Then ws.Columns(1).Hidden = False
    Set area = ws.Range(AREA_CAIXA)
    l = area.Cells(1, 1).Left
    t = area.Cells(1, 1).Top
    w = area.Cells(1, 1).Width
    h = area.Height

    Set shp = LocalizarForma(ws, FORMA_IDENTIFICACAO)
    If shp Is Nothing Then
        ' Tamanho mínimo de 1 pt (linhas ocultas); a geometria exata vem abaixo
        Set shp = ws.Shapes.AddTextbox(msoTextOrientationHorizontal, l, t, MaiorQue1(w), MaiorQue1(h))
        shp.Name = FORMA_IDENTIFICACAO
    End If

    shp.TextFrame2.TextRange.Text = PriceTable_TextoIdentificacao(nome, numero, uf, tipoFrete, revisao, herdada, cotacao)
    Call AplicarFormatacaoCaixa(shp)
    shp.Left = l
    shp.Top = t
    shp.Width = w
    shp.Height = h
    shp.AlternativeText = "Identifica" & ChrW(231) & ChrW(227) & "o da precifica" & ChrW(231) & ChrW(227) & "o: " & _
                          Trim$(nome) & " n" & ChrW(186) & " " & Trim$(numero)

    If colunaOculta Then ws.Columns(1).Hidden = True
    Call PriceTable_RestaurarProtecaoAba(ws, protecao)
    Exit Sub

Falha:
    errNum = Err.Number: errDesc = Err.Description: errSrc = Err.Source
    On Error Resume Next
    If colunaOculta Then ws.Columns(1).Hidden = True
    Call PriceTable_RestaurarProtecaoAba(ws, protecao)
    On Error GoTo 0
    Err.Raise errNum, errSrc, errDesc
End Sub

' ==============================================================================
' Função: PriceTable_EstadoIdentificacao (RF-03)
' Retorno: ID_IDENTIFICADA (nome, número e frete gravados, origem na pasta
'          atual), ID_HERDADA (gravados, origem em outra pasta ou ausente) ou
'          ID_AUSENTE (nome, número ou frete vazios). Nunca gera erro.
' ==============================================================================
Public Function PriceTable_EstadoIdentificacao() As Long
    If Len(PriceTable_ObterNomeTabela()) = 0 Or Len(PriceTable_ObterNumeroTabela()) = 0 Or _
       Len(PriceTable_ObterTipoFrete()) = 0 Then
        PriceTable_EstadoIdentificacao = ID_AUSENTE
    ElseIf PriceTable_MesmaPasta(LerNomeDefinido(NOME_CFG_ORIGEM), ThisWorkbook.FullName, Application.PathSeparator) Then
        PriceTable_EstadoIdentificacao = ID_IDENTIFICADA
    Else
        PriceTable_EstadoIdentificacao = ID_HERDADA
    End If
End Function

Public Function PriceTable_PrecificacaoIdentificada() As Boolean
    PriceTable_PrecificacaoIdentificada = (PriceTable_EstadoIdentificacao() = ID_IDENTIFICADA)
End Function

' ==============================================================================
' Função: PriceTable_TentarRecuperarIdentificacao (RF-13, Integration Contract 04)
' Finalidade: Pedir à spec-011 a identificação do .csv mais recente deste
'             demonstrativo. Qualquer erro equivale a "nada recuperado", em
'             silêncio.
' Parâmetros: saídas nome, número, tipo de frete e (acréscimo ao Module 2,
'             RF-13/RF-20) cotação do dólar; 0 quando ausente.
' Retorno: True quando recuperou nome ou número.
' ==============================================================================
Public Function PriceTable_TentarRecuperarIdentificacao(ByRef outNome As String, ByRef outNumero As String, _
                                                        ByRef outTipoFrete As String, _
                                                        Optional ByRef outCotacao As Double) As Boolean
    Dim r As Variant
    Dim base As Long

    outNome = vbNullString
    outNumero = vbNullString
    outTipoFrete = vbNullString
    outCotacao = 0

    On Error Resume Next
    r = PriceTable_RecuperarIdentificacao()
    If Err.Number <> 0 Then
        Err.Clear
        Exit Function
    End If
    If Not IsArray(r) Then Exit Function
    base = LBound(r)
    If UBound(r) - base < 1 Then Exit Function

    outNome = Trim$(Util_Texto(r(base)))
    outNumero = Trim$(Util_Texto(r(base + 1)))
    If UBound(r) - base >= 3 Then outTipoFrete = FreteNormalizado(Util_Texto(r(base + 3)))
    If UBound(r) - base >= 4 Then outCotacao = Util_ToDouble(r(base + 4))
    If outCotacao < 0 Then outCotacao = 0
    On Error GoTo 0

    PriceTable_TentarRecuperarIdentificacao = (Len(outNome) > 0 Or Len(outNumero) > 0)
End Function

' ==============================================================================
' Procedimento: PriceTable_AoAbrirDemonstrativo (pipeline 3.6, Step 6)
' Finalidade: Chamado por Workbook_Open. Nunca exibe formulário nem MsgBox e
'             nunca propaga erro: qualquer falha encerra a rotina em silêncio,
'             porque nada aqui pode impedir a abertura do arquivo.
'   Identificada : nova revisão na mesma pasta atualiza a origem em silêncio
'                  (RF-17) e a caixa é sincronizada com a revisão atual
'                  (sem a linha de confirmação).
'   Herdada      : a caixa ganha a linha "(confirme a identificação)" (RF-14).
'   Ausente      : sem nome e sem número gravados, recupera o .csv mais recente
'                  deste demonstrativo (spec-011, RF-13), grava, recria a caixa
'                  e avisa na barra de status por 5 segundos.
' Gravar os nomes e a caixa marca o arquivo como alterado (intencional: salvar
' ao fechar torna a recuperação permanente).
' ==============================================================================
Public Sub PriceTable_AoAbrirDemonstrativo()
    Dim estadoExcel As Variant
    Dim caminho As String
    Dim nome As String, numero As String, frete As String
    Dim cotacao As Double

    On Error GoTo Sai

    ' 1. Só arquivos locais salvos
    caminho = ThisWorkbook.Path
    If Len(caminho) = 0 Or LCase$(Left$(caminho, 4)) = "http" Then GoTo Sai

    estadoExcel = CapturarEstadoExcel()
    Application.ScreenUpdating = False

    ' 2. Estado da identificação
    Select Case PriceTable_EstadoIdentificacao()
        Case ID_IDENTIFICADA
            ' RF-17: origem em outro arquivo da mesma pasta (Salvar como -> REVn)
            If StrComp(LerNomeDefinido(NOME_CFG_ORIGEM), ThisWorkbook.FullName, vbTextCompare) <> 0 Then
                Call GravarNomeDefinido(NOME_CFG_ORIGEM, ThisWorkbook.FullName)
            End If
            Call PriceTable_SincronizarCaixaIdentificacao(PriceTable_ObterNomeTabela(), PriceTable_ObterNumeroTabela(), _
                                                          PriceTable_ObterTipoFrete(), False)

        Case ID_HERDADA
            ' RF-14: a origem só muda quando o usuário confirmar (guarda do RF-10)
            Call PriceTable_SincronizarCaixaIdentificacao(PriceTable_ObterNomeTabela(), PriceTable_ObterNumeroTabela(), _
                                                          PriceTable_ObterTipoFrete(), True)

        Case ID_AUSENTE
            ' RF-13: só sem nome e sem número gravados
            If Len(PriceTable_ObterNomeTabela()) = 0 And Len(PriceTable_ObterNumeroTabela()) = 0 Then
                If PriceTable_TentarRecuperarIdentificacao(nome, numero, frete, cotacao) Then
                    If PriceTable_IdentificacaoValida(nome, numero, frete) Then
                        Call GravarIdentificacao(nome, numero, frete, cotacao, True)
                        Call PriceTable_SincronizarCaixaIdentificacao(nome, numero, frete, False)
                        Call MostrarNaBarraDeStatus("Identifica" & ChrW(231) & ChrW(227) & "o recuperada da " & ChrW(250) & _
                                                    "ltima precifica" & ChrW(231) & ChrW(227) & "o salva: " & nome & _
                                                    " n" & ChrW(186) & " " & numero)
                    End If
                End If
            End If
    End Select

Sai:
    Err.Clear
    Call RestaurarEstadoExcel(estadoExcel)
End Sub

' Workbook_BeforeClose: um Application.OnTime pendente reabriria o arquivo
' depois de fechado; cancela o temporizador e limpa a mensagem, se ainda for a
' nossa. Nunca gera erro.
Public Sub PriceTable_AoFecharDemonstrativo()
    On Error Resume Next
    If m_HoraLimpezaStatus <> 0 Then
        Application.OnTime EarliestTime:=m_HoraLimpezaStatus, Procedure:=ProcedimentoLimpezaStatus(), Schedule:=False
        m_HoraLimpezaStatus = 0
    End If
    Call PriceTable_LimparBarraDeStatus
    On Error GoTo 0
End Sub

' Alvo do Application.OnTime (Public: o OnTime não enxerga procedimento
' Private). Só limpa se a barra ainda mostrar a mensagem do RF-13.
Public Sub PriceTable_LimparBarraDeStatus()
    On Error Resume Next
    If Len(m_TextoStatus) > 0 Then
        If CStr(Application.StatusBar) = m_TextoStatus Then Application.StatusBar = False
    End If
    m_TextoStatus = vbNullString
    m_HoraLimpezaStatus = 0
    On Error GoTo 0
End Sub

' ==============================================================================
' Procedimento: PriceTable_AntesDeSalvar (RF-19, Output Contract 03C)
' Finalidade: Chamado por Workbook_BeforeSave. Cancela o "Salvar como" do Excel
'             (SaveAsUI = True) com o aviso do RF-19, a não ser durante a Nova
'             revisão (mPermitirSalvarComo). O Ctrl+S comum (SaveAsUI = False)
'             continua livre. Arquivo somente leitura também cai no aviso.
' ==============================================================================
Public Sub PriceTable_AntesDeSalvar(ByVal SaveAsUI As Boolean, ByRef Cancel As Boolean)
    If Not SaveAsUI Then Exit Sub
    If mPermitirSalvarComo Then Exit Sub

    Cancel = True
    Mostrar "Para criar outra tabela, use o Nano Cores Engine. Para criar a pr" & ChrW(243) & "xima revis" & ChrW(227) & _
            "o desta tabela, use o bot" & ChrW(227) & "o Nova revis" & ChrW(227) & "o.", vbExclamation
End Sub

' ==============================================================================
' Procedimento: PriceTable_NovaRevisao (RF-19)
' Finalidade: Macro do botão Nova revisão. Cria a próxima revisão do
'             demonstrativo na mesma pasta:
'   1. confere o padrão "NÚMERO - UF - NOME - REVn" do arquivo atual (fora dele,
'      avisa e não cria nada);
'   2. salva o arquivo atual;
'   3. lista os .xlsm da pasta e calcula o nome novo com Engine_ProximaRevisao e
'      Engine_NomeArquivoDemonstrativo (spec-012, Module 1, Integration
'      Contract 06); nome já existente: avisa e não sobrescreve;
'   4. liga mPermitirSalvarComo, faz SaveAs na mesma pasta e desliga a flag no
'      FinallyBlock, inclusive em erro;
'   5. aplica no arquivo novo o RF-17 (origem e caixa com a nova revisão, como
'      PriceTable_AoAbrirDemonstrativo faria ao reabri-lo) e salva de novo, para
'      a revisão nova já ficar gravada identificada.
' Erros são mostrados com Err.Description e nunca propagam.
' ==============================================================================
Public Sub PriceTable_NovaRevisao()
    Dim estadoExcel As Variant
    Dim sep As String
    Dim pasta As String
    Dim nomes As Collection
    Dim novoNome As String
    Dim novoCaminho As String
    Dim resultado As Long
    Dim errNum As Long, errDesc As String

    sep = Application.PathSeparator
    pasta = ThisWorkbook.Path

    ' 1. Padrão do nome atual (arquivo nunca salvo também cai aqui)
    If Len(pasta) = 0 Then
        resultado = NR_FORA_DO_PADRAO
    Else
        resultado = PriceTable_PlanejarNovaRevisao(ThisWorkbook.Name, Nothing, novoNome)
    End If
    If resultado = NR_FORA_DO_PADRAO Then
        Mostrar "Este arquivo n" & ChrW(227) & "o segue o padr" & ChrW(227) & "o de nome das revis" & ChrW(245) & _
                "es. Crie a pr" & ChrW(243) & "xima revis" & ChrW(227) & "o pelo Nano Cores Engine.", vbExclamation
        Exit Sub
    End If

    estadoExcel = CapturarEstadoExcel()
    On Error GoTo Falha

    ' 2. Salva o arquivo atual (SaveAsUI = False: não passa pelo bloqueio)
    ThisWorkbook.Save

    ' 3. Nome da próxima revisão a partir dos .xlsm da pasta
    Set nomes = ArquivosXlsmDaPasta(pasta, sep)
    resultado = PriceTable_PlanejarNovaRevisao(ThisWorkbook.Name, nomes, novoNome)
    novoCaminho = pasta & sep & novoNome
    If resultado = NR_JA_EXISTE Or Util_ArquivoExiste(novoCaminho) Then
        Mostrar "J" & ChrW(225) & " existe um arquivo com o nome da pr" & ChrW(243) & "xima revis" & ChrW(227) & "o:" & _
                vbCrLf & novoNome & vbCrLf & vbCrLf & "Nada foi criado.", vbExclamation
        GoTo Finally
    End If

    ' 4. Salvar como, só com a flag ligada
    Application.ScreenUpdating = False
    mPermitirSalvarComo = True
    ThisWorkbook.SaveAs Filename:=novoCaminho, FileFormat:=FORMATO_XLSM
    mPermitirSalvarComo = False

    ' 5. RF-17 no arquivo novo (origem e caixa com a nova revisão) e grava
    Call PriceTable_AoAbrirDemonstrativo
    ThisWorkbook.Save

    Mostrar "Revis" & ChrW(227) & "o criada: " & ThisWorkbook.Name, vbInformation

Finally:
    mPermitirSalvarComo = False
    Call RestaurarEstadoExcel(estadoExcel)
    Exit Sub

Falha:
    errNum = Err.Number: errDesc = Err.Description
    mPermitirSalvarComo = False
    Call RestaurarEstadoExcel(estadoExcel)
    Mostrar "N" & ChrW(227) & "o foi poss" & ChrW(237) & "vel criar a nova revis" & ChrW(227) & "o." & vbCrLf & vbCrLf & _
            "Erro " & ErroLegivel(errNum) & ": " & errDesc, vbCritical
End Sub

' ==============================================================================
' Função: PriceTable_PlanejarNovaRevisao (acréscimo ao Module 2: parte sem
'         disco da Nova revisão, exposta para os testes do Critério 20)
' Finalidade: Calcular o nome da próxima revisão a partir do nome do arquivo
'             atual e dos nomes dos arquivos da pasta (RF-19), com as regras da
'             spec-012 (Module 1).
' Parâmetros: nomeArquivoAtual - só o nome do arquivo (ThisWorkbook.Name);
'             nomesNaPasta     - Collection de nomes de arquivo da pasta
'                                (Nothing equivale a vazia).
' Retorno: NR_OK (outNovoNome preenchido), NR_FORA_DO_PADRAO (arquivo atual fora
'          de "NÚMERO - UF - NOME - REVn") ou NR_JA_EXISTE (o nome calculado
'          já está na lista).
' ==============================================================================
Public Function PriceTable_PlanejarNovaRevisao(ByVal nomeArquivoAtual As String, ByVal nomesNaPasta As Collection, _
                                               ByRef outNovoNome As String) As Long
    Dim numero As String, uf As String, nome As String
    Dim revisao As Long
    Dim proxima As Long
    Dim item As Variant

    outNovoNome = vbNullString
    If Not Engine_DecomporNomeDemonstrativo(nomeArquivoAtual, numero, uf, nome, revisao) Then
        PriceTable_PlanejarNovaRevisao = NR_FORA_DO_PADRAO
        Exit Function
    End If

    ' O próprio arquivo atual entra na conta, mesmo que a lista não o traga
    proxima = Engine_ProximaRevisao(nomesNaPasta, numero)
    If proxima <= revisao Then proxima = revisao + 1
    outNovoNome = Engine_NomeArquivoDemonstrativo(numero, uf, nome, proxima)

    If Not nomesNaPasta Is Nothing Then
        For Each item In nomesNaPasta
            If Not IsObject(item) Then
                If StrComp(CStr(item), outNovoNome, vbTextCompare) = 0 Then
                    PriceTable_PlanejarNovaRevisao = NR_JA_EXISTE
                    Exit Function
                End If
            End If
        Next item
    End If

    PriceTable_PlanejarNovaRevisao = NR_OK
End Function

' ==============================================================================
' Leitura dos nomes definidos (Input Contract 01). Nunca geram erro.
' ==============================================================================
Public Function PriceTable_ObterNomeTabela() As String
    PriceTable_ObterNomeTabela = Trim$(LerNomeDefinido(NOME_CFG_NOME))
End Function

Public Function PriceTable_ObterNumeroTabela() As String
    PriceTable_ObterNumeroTabela = Trim$(LerNomeDefinido(NOME_CFG_NUMERO))
End Function

' "CIF" ou "FOB"; qualquer outro valor equivale a vazio.
Public Function PriceTable_ObterTipoFrete() As String
    PriceTable_ObterTipoFrete = FreteNormalizado(LerNomeDefinido(NOME_CFG_FRETE))
End Function

' Cotação gravada como número invariante ("5.15"); 0 quando ausente ou <= 0.
Public Function PriceTable_ObterCotacaoDolar() As Double
    Dim v As Double
    v = Val(Trim$(LerNomeDefinido(NOME_CFG_COTACAO)))
    If v > 0 Then PriceTable_ObterCotacaoDolar = v
End Function

' ==============================================================================
' Proteção da aba (usada também por mod_PricingSetup)
' PriceTable_DesprotegerAba devolve o estado da proteção para
' PriceTable_RestaurarProtecaoAba. A aba volta protegida com senha vazia, as
' mesmas permissões e UserInterfaceOnly ligado (as macros do arquivo continuam
' podendo escrever na aba depois da operação).
' ==============================================================================
Public Function PriceTable_DesprotegerAba(ByVal ws As Worksheet) As Variant
    Dim estado As Variant

    estado = Array(False)
    If ws Is Nothing Then
        PriceTable_DesprotegerAba = estado
        Exit Function
    End If

    If ws.ProtectContents Or ws.ProtectDrawingObjects Or ws.ProtectScenarios Then
        With ws.Protection
            estado = Array(True, ws.ProtectDrawingObjects, ws.ProtectContents, ws.ProtectScenarios, _
                           .AllowFormattingCells, .AllowFormattingColumns, .AllowFormattingRows, _
                           .AllowInsertingColumns, .AllowInsertingRows, .AllowInsertingHyperlinks, _
                           .AllowDeletingColumns, .AllowDeletingRows, .AllowSorting, .AllowFiltering, _
                           .AllowUsingPivotTables)
        End With
        ws.Unprotect Password:=vbNullString
    End If
    PriceTable_DesprotegerAba = estado
End Function

Public Sub PriceTable_RestaurarProtecaoAba(ByVal ws As Worksheet, ByVal estado As Variant)
    If ws Is Nothing Then Exit Sub
    If Not IsArray(estado) Then Exit Sub
    If Not CBool(estado(0)) Then Exit Sub

    ws.Protect Password:=vbNullString, DrawingObjects:=estado(1), Contents:=estado(2), Scenarios:=estado(3), _
               UserInterfaceOnly:=True, _
               AllowFormattingCells:=estado(4), AllowFormattingColumns:=estado(5), AllowFormattingRows:=estado(6), _
               AllowInsertingColumns:=estado(7), AllowInsertingRows:=estado(8), AllowInsertingHyperlinks:=estado(9), _
               AllowDeletingColumns:=estado(10), AllowDeletingRows:=estado(11), AllowSorting:=estado(12), _
               AllowFiltering:=estado(13), AllowUsingPivotTables:=estado(14)
End Sub

' ==============================================================================
' Ganchos de teste (uso exclusivo de tst_PriceTable_UiContractTests): com o
' modo de teste ligado, as mensagens não abrem MsgBox e ficam guardadas.
' ==============================================================================
Public Sub PriceTable_DefinirModoTeste(ByVal ativo As Boolean)
    m_ModoTeste = ativo
    m_UltimaMensagem = vbNullString
End Sub

Public Function PriceTable_UltimaMensagem() As String
    PriceTable_UltimaMensagem = m_UltimaMensagem
End Function

' Integration Contract 03 com a mensagem do Critério 7 (exposto para os testes
' do Critério 7; o fluxo normal usa ExecutarIntegracao).
Public Function PriceTable_ExecutarIntegracaoTeste(ByVal macro As String, ByVal specDona As String, _
                                                   ByRef outOk As Boolean) As Variant
    PriceTable_ExecutarIntegracaoTeste = ExecutarIntegracao(macro, specDona)
    outOk = m_IntegracaoOk
End Function

' ==============================================================================
' AUXILIARES PRIVADOS
' ==============================================================================

' Grava nome, número, frete e origem (RF-03). A cotação é gravada quando
' gravarCotacao = True: o valor em Exportações e "" fora delas (o campo é
' descartado, RF-20).
Private Sub GravarIdentificacao(ByVal nome As String, ByVal numero As String, ByVal tipoFrete As String, _
                                ByVal cotacao As Double, ByVal gravarCotacao As Boolean)
    If ThisWorkbook.ProtectStructure Then
        Err.Raise ERR_ESTRUTURA_PROTEGIDA, "GravarIdentificacao", _
                  "Desproteja a estrutura da pasta de trabalho para salvar a identifica" & ChrW(231) & ChrW(227) & "o."
    End If

    Call GravarNomeDefinido(NOME_CFG_NOME, Trim$(nome))
    Call GravarNomeDefinido(NOME_CFG_NUMERO, Trim$(numero))
    Call GravarNomeDefinido(NOME_CFG_FRETE, FreteNormalizado(tipoFrete))
    Call GravarNomeDefinido(NOME_CFG_ORIGEM, ThisWorkbook.FullName)

    If gravarCotacao Then
        If PriceTable_EhExportacao(numero) And cotacao > 0 Then
            Call GravarNomeDefinido(NOME_CFG_COTACAO, NumeroInvariante(cotacao))
        Else
            Call GravarNomeDefinido(NOME_CFG_COTACAO, vbNullString)
        End If
    End If
End Sub

' Output Contract 01: texto literal dentro do nome, oculto. Textos acima de
' 250 caracteres são gravados em partes unidas por & (limite de 255 caracteres
' por constante de texto numa fórmula).
Private Sub GravarNomeDefinido(ByVal nomeDefinido As String, ByVal valor As String)
    Dim formula As String
    Dim resto As String
    Dim parte As String

    resto = valor
    Do
        parte = Left$(resto, 250)
        resto = Mid$(resto, Len(parte) + 1)
        If Len(formula) > 0 Then formula = formula & "&"
        formula = formula & """" & Replace(parte, """", """""") & """"
    Loop While Len(resto) > 0

    ThisWorkbook.Names.Add Name:=nomeDefinido, RefersTo:="=" & formula, Visible:=False
End Sub

' Input Contract 01: lê o texto de um nome definido gravado por
' GravarNomeDefinido (ou por SalvarPacoteCustosAtivo, mesmo formato). Nome
' inexistente ou com fórmula que não seja texto literal devolve "".
Private Function LerNomeDefinido(ByVal nomeDefinido As String) As String
    Dim nm As Name
    Dim f As String

    On Error Resume Next
    Set nm = ThisWorkbook.Names(nomeDefinido)
    If nm Is Nothing Then Exit Function
    f = nm.RefersTo
    On Error GoTo 0

    LerNomeDefinido = TextoDaFormula(f)
End Function

' Interpreta ="abc" ou ="ab"&"c" (aspas internas duplicadas). Outro formato: "".
Private Function TextoDaFormula(ByVal f As String) As String
    Dim i As Long
    Dim n As Long
    Dim c As String
    Dim dentro As Boolean
    Dim saida As String

    If Left$(f, 1) <> "=" Then Exit Function
    n = Len(f)
    i = 2
    Do While i <= n
        c = Mid$(f, i, 1)
        If dentro Then
            If c = """" Then
                If i < n And Mid$(f, i + 1, 1) = """" Then
                    saida = saida & """"
                    i = i + 1
                Else
                    dentro = False
                End If
            Else
                saida = saida & c
            End If
        Else
            Select Case c
                Case """": dentro = True
                Case "&", " "
                Case Else: Exit Function        ' não é texto literal
            End Select
        End If
        i = i + 1
    Loop
    If dentro Then Exit Function
    TextoDaFormula = saida
End Function

' Formatação do RF-06 (o texto já precisa estar na forma).
Private Sub AplicarFormatacaoCaixa(ByVal shp As Shape)
    With shp
        .Placement = xlMoveAndSize
        .OnAction = MACRO_EDITAR_IDENTIFICACAO
        .Locked = msoTrue
        .Fill.Visible = msoTrue
        .Fill.Solid
        .Fill.ForeColor.RGB = COR_CERULEO
        .Line.Visible = msoFalse
        With .TextFrame2
            .WordWrap = msoTrue
            .AutoSize = msoAutoSizeNone
            .VerticalAnchor = msoAnchorMiddle
            .TextRange.ParagraphFormat.Alignment = msoAlignCenter
            With .TextRange.Font
                .Name = FONTE_CAIXA
                .Bold = msoTrue
                .Size = TAMANHO_FONTE_CAIXA
                .Fill.Visible = msoTrue
                .Fill.Solid
                .Fill.ForeColor.RGB = COR_TEXTO_CAIXA
            End With
        End With
    End With
End Sub

' Forma pelo nome; Nothing se não existir.
Private Function LocalizarForma(ByVal ws As Worksheet, ByVal nomeForma As String) As Shape
    On Error Resume Next
    Set LocalizarForma = ws.Shapes(nomeForma)
    On Error GoTo 0
End Function

' Aba que contém a CfPcfic (TabelaCustos), sem depender do codinome.
Private Function AbaPrecificacao() As Worksheet
    Dim estado As New clsListState
    If estado.Init() Then Set AbaPrecificacao = estado.Planilha
End Function

' Derivação do arquivo e das pastas atuais (Input Contract 01B).
Private Function DerivacaoAtual() As Object
    Set DerivacaoAtual = PriceTable_DerivarIdentificacao(ThisWorkbook.FullName, Application.PathSeparator)
End Function

' Estado de destino em AreaCartoes!E9 ("" se a aba ou a célula não existir).
Private Function EstadoDestino() As String
    Dim v As Variant
    On Error Resume Next
    v = ThisWorkbook.Worksheets(ABA_PARAMETROS).Range(CELULA_UF).Value2
    On Error GoTo 0
    EstadoDestino = Trim$(Util_Texto(v))
End Function

' Abre um formulário pelo nome (late binding); Nothing com aviso se faltar.
Private Function AbrirFormulario(ByVal nomeForm As String) As Object
    On Error Resume Next
    Set AbrirFormulario = VBA.UserForms.Add(nomeForm)
    On Error GoTo 0
    If AbrirFormulario Is Nothing Then
        Mostrar "Formul" & ChrW(225) & "rio """ & nomeForm & """ n" & ChrW(227) & "o encontrado no projeto VBA.", vbCritical
    End If
End Function

' ==============================================================================
' Funções Privadas: SalvarInstantaneo e ListarPrecificacoesSalvas
' Finalidade: Chamar a spec-011 (Integration Contracts 01 e 02). Erro mostra a
'             mensagem com Err.Description e devolve False; nunca propaga erro.
'             A identificação e a caixa já gravadas continuam valendo (RF-04).
' ==============================================================================
Private Function SalvarInstantaneo(ByVal nome As String, ByVal numero As String, ByVal frete As String, _
                                   ByVal cotacao As Double, ByRef outCaminho As String) As Boolean
    On Error GoTo Falha
    outCaminho = PriceTable_SalvarInstantaneo(nome, numero, frete, cotacao)
    SalvarInstantaneo = True
    Exit Function

Falha:
    MostrarErroDaEtapa "N" & ChrW(227) & "o foi poss" & ChrW(237) & "vel salvar a precifica" & ChrW(231) & ChrW(227) & "o.", _
                       Err.Number, Err.Description
End Function

Private Function ListarPrecificacoesSalvas(ByRef outLista As Variant) As Boolean
    On Error GoTo Falha
    outLista = PriceTable_ListarPrecificacoes()
    ListarPrecificacoesSalvas = True
    Exit Function

Falha:
    MostrarErroDaEtapa "N" & ChrW(227) & "o foi poss" & ChrW(237) & "vel listar as precifica" & ChrW(231) & ChrW(245) & "es salvas.", _
                       Err.Number, Err.Description
End Function

Private Sub MostrarErroDaEtapa(ByVal frase As String, ByVal errNum As Long, ByVal errDesc As String)
    Mostrar frase & vbCrLf & vbCrLf & "Erro " & ErroLegivel(errNum) & ": " & errDesc, vbCritical
End Sub

' ==============================================================================
' Função Privada: ExecutarIntegracao
' Finalidade: Chamar uma rotina da spec-008 neste arquivo. Macro inexistente
'             mostra a mensagem do Critério 7; outro erro mostra
'             Err.Description. Em ambos os casos devolve Empty e deixa
'             m_IntegracaoOk = False; nunca propaga erro.
' ==============================================================================
Private Function ExecutarIntegracao(ByVal macro As String, ByVal specDona As String, ParamArray args() As Variant) As Variant
    Dim argumentos As Variant
    Dim errNum As Long, errDesc As String

    m_IntegracaoOk = False
    argumentos = args

    On Error GoTo Falha
    ExecutarIntegracao = RodarNoArquivo(macro, argumentos)
    m_IntegracaoOk = True
    Exit Function

Falha:
    errNum = Err.Number
    errDesc = Err.Description
    If errNum = ERR_RUN_FALHOU And InStr(1, errDesc, macro, vbTextCompare) > 0 Then
        Mostrar MsgDependencia(specDona), vbExclamation
    Else
        Mostrar "Erro ao executar a etapa da " & specDona & ":" & vbCrLf & vbCrLf & _
                "Erro " & ErroLegivel(errNum) & ": " & errDesc, vbCritical
    End If
    ExecutarIntegracao = Empty
End Function

' Application.Run qualificado pelo nome deste arquivo, com 0 a 4 argumentos.
' Erros sobem para quem chamou.
Private Function RodarNoArquivo(ByVal macro As String, ByVal argumentos As Variant) As Variant
    Dim alvo As String
    Dim n As Long

    alvo = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!" & macro
    If IsArray(argumentos) Then n = UBound(argumentos) - LBound(argumentos) + 1

    Select Case n
        Case 0: RodarNoArquivo = Application.Run(alvo)
        Case 1: RodarNoArquivo = Application.Run(alvo, argumentos(LBound(argumentos)))
        Case 2: RodarNoArquivo = Application.Run(alvo, argumentos(LBound(argumentos)), argumentos(LBound(argumentos) + 1))
        Case 3: RodarNoArquivo = Application.Run(alvo, argumentos(LBound(argumentos)), argumentos(LBound(argumentos) + 1), _
                                                 argumentos(LBound(argumentos) + 2))
        Case 4: RodarNoArquivo = Application.Run(alvo, argumentos(LBound(argumentos)), argumentos(LBound(argumentos) + 1), _
                                                 argumentos(LBound(argumentos) + 2), argumentos(LBound(argumentos) + 3))
        Case Else
            Err.Raise 5, "RodarNoArquivo", "N" & ChrW(250) & "mero de argumentos n" & ChrW(227) & "o suportado: " & n
    End Select
End Function

' Pipeline 3.1, passos 4 e 7 (Critério 9): estado do Excel antes da gravação.
Private Function CapturarEstadoExcel() As Variant
    CapturarEstadoExcel = Array(Application.ScreenUpdating, Application.EnableEvents, _
                                Application.Calculation, Application.Cursor)
End Function

Private Sub RestaurarEstadoExcel(ByVal estado As Variant)
    If Not IsArray(estado) Then Exit Sub
    On Error Resume Next
    Application.ScreenUpdating = estado(0)
    Application.EnableEvents = estado(1)
    If Application.Calculation <> estado(2) Then Application.Calculation = estado(2)
    Application.Cursor = estado(3)
    On Error GoTo 0
End Sub

' Mensagem na barra de status, limpa depois de 5 segundos (RF-13).
Private Sub MostrarNaBarraDeStatus(ByVal texto As String)
    Application.StatusBar = texto
    m_TextoStatus = texto
    m_HoraLimpezaStatus = Now + TimeSerial(0, 0, 5)
    Application.OnTime m_HoraLimpezaStatus, ProcedimentoLimpezaStatus()
End Sub

Private Function ProcedimentoLimpezaStatus() As String
    ProcedimentoLimpezaStatus = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!PriceTable_LimparBarraDeStatus"
End Function

' Mensagem do Critério 7.
Private Function MsgDependencia(ByVal specDona As String) As String
    MsgDependencia = "Esta etapa depende da " & specDona & ", que ainda n" & ChrW(227) & "o est" & ChrW(225) & " instalada."
End Function

' MsgBox, ou só o registro da mensagem no modo de teste.
Private Sub Mostrar(ByVal texto As String, ByVal estilo As VbMsgBoxStyle)
    m_UltimaMensagem = texto
    If Not m_ModoTeste Then MsgBox texto, estilo
End Sub

' Número de erro sem o deslocamento vbObjectError.
Private Function ErroLegivel(ByVal numero As Long) As String
    If numero < 0 And numero >= vbObjectError Then
        ErroLegivel = CStr(numero - vbObjectError)
    Else
        ErroLegivel = CStr(numero)
    End If
End Function

Private Function PrimeiroNaoVazio(ByVal a As String, ByVal b As String, ByVal c As String) As String
    If Len(Trim$(a)) > 0 Then
        PrimeiroNaoVazio = Trim$(a)
    ElseIf Len(Trim$(b)) > 0 Then
        PrimeiroNaoVazio = Trim$(b)
    Else
        PrimeiroNaoVazio = Trim$(c)
    End If
End Function

' Exatamente "CIF" ou "FOB" (maiúsculas, Input Contract 01); outro valor vira "".
Private Function FreteNormalizado(ByVal valor As String) As String
    Dim s As String
    s = Trim$(valor)
    If s = FRETE_CIF Or s = FRETE_FOB Then FreteNormalizado = s
End Function

Private Function MaiorQue1(ByVal valor As Double) As Double
    If valor < 1 Then MaiorQue1 = 1 Else MaiorQue1 = valor
End Function

' Número com ponto decimal, independente da localidade ("5.15").
Private Function NumeroInvariante(ByVal valor As Double) As String
    NumeroInvariante = Trim$(Str$(valor))
End Function

' Nomes (sem o caminho) dos arquivos .xlsm da pasta, para a Nova revisão.
Private Function ArquivosXlsmDaPasta(ByVal pasta As String, ByVal sep As String) As Collection
    Dim nomes As New Collection
    Dim nomeArq As String

    nomeArq = Dir$(pasta & sep & FILTRO_XLSM)
    Do While Len(nomeArq) > 0
        nomes.Add nomeArq
        nomeArq = Dir$()
    Loop
    Set ArquivosXlsmDaPasta = nomes
End Function

' Só o nome do arquivo de um caminho completo.
Private Function NomeDoArquivo(ByVal caminho As String) As String
    Dim pos As Long
    pos = InStrRev(caminho, Application.PathSeparator)
    If pos > 0 Then
        NomeDoArquivo = Mid$(caminho, pos + 1)
    Else
        NomeDoArquivo = caminho
    End If
End Function
