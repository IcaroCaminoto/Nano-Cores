Attribute VB_Name = "mod_Pricing2027_Engine"
' ==============================================================================
' Módulo: mod_Pricing2027_Engine                                   [spec-015]
' Camada: Pricing Engine (adapter Excel do regime de 2027)
' Finalidade: Motor multidirecional do demonstrativo de 2027. Mesma dinâmica do
'             mod_Multidirectional_Engine (que NÃO existe neste projeto): leitura
'             única de .Value2, cálculo 100% em memória, injeção cirúrgica
'             (impostos sempre; derivadas nunca a âncora) e restauração do estado
'             do Excel. Mudam a carga tributária, as bases dos encargos, as
'             colunas de preço e a seleção das alíquotas (vigência, UF,
'             município, SKU). As contas ficam em clsProduto2027 e em
'             mod_Pricing2027_Calculo; a leitura da base, em
'             mod_Imposto2027Repository.
' Porta pública (Integration Contract 01): mesmos nomes do motor de 2026, para
'             o código compartilhado compilar e funcionar sem mudança.
' Ganchos de teste (uso exclusivo de tst_Pricing2027_*): Pricing2027_AmbienteTeste
'             redireciona base, UF, data, município, operações e custos e
'             suprime os MsgBox (a mensagem fica guardada). Sem o gancho, nada
'             disso é lido.
' Dependências: clsListState, mod_PricingSchema, mod_PricingSchema2027,
'   mod_Imposto2027Repository, mod_Pricing2027_Calculo, clsProduto2027,
'   mod_DataUtils, mod_Config, mod_PricingCatalogo e mod_PricingPacoteCustos
'   (herança).
' Encoding: strings funcionais em ASCII; acentos via ChrW (encoding-rules).
' ==============================================================================

Option Explicit

Private Const CACHE_SEGUNDOS As Long = 300
Private Const MAX_CODIGOS_MSG As Long = 20
Private Const FONTE As String = "mod_Pricing2027_Engine"

' ------------------------------------------------------------------------------
' Cache das alíquotas (RF-13): chave UF|IBGE|aaaammdd
' ------------------------------------------------------------------------------
Private m_CacheChave As String
Private m_CacheImpostos As Object
Private m_CacheHora As Date

' ------------------------------------------------------------------------------
' Ganchos de teste
' ------------------------------------------------------------------------------
Private m_Amb As Object
Private m_Teste As Boolean
Private m_UltimaMensagem As String
Private m_QtdAvisos As Long

' ------------------------------------------------------------------------------
' Índices de coluna resolvidos uma única vez por execução (Output Contract 01)
' ------------------------------------------------------------------------------
Private Type PricingColumns2027
    Codigo As Long
    Qtd As Long
    Custo As Long
    Frete As Long
    Acordo As Long
    Comissao As Long
    Outros As Long
    Operacao As Long
    ICMS As Long
    CBSIBS As Long
    IPI As Long
    ST As Long
    IPIF As Long
    STF As Long
    Margem As Long
    PFC As Long
    PFU As Long
    PNC As Long
    PNU As Long
End Type

' ==============================================================================
' Ganchos de teste
' ==============================================================================

' Chaves do dicionário (todas opcionais; chave ausente = comportamento normal):
'   base       : caminho da base de impostos, no lugar de Config_ResolveDatabaseFile
'   uf         : sigla, no lugar de AreaCartoes!E9
'   data       : valor de cfg_DataVigencia (Date, serial ou texto)
'   municipio  : valor de cfg_MunicipioIBGE
'   operacoes  : Dictionary operação -> fator, no lugar de CfOperações
'   custos     : Dictionary código -> Array(custo, qtd) usado na herança
' Ambiente = Nothing desliga tudo.
Public Sub Pricing2027_AmbienteTeste(ByVal ambiente As Object)
    Set m_Amb = ambiente
    m_Teste = Not (ambiente Is Nothing)
    m_UltimaMensagem = vbNullString
    m_QtdAvisos = 0
    Pricing_LimparCacheImpostos
End Sub

' Última mensagem que iria ao MsgBox (só com o gancho ligado).
Public Function Pricing2027_UltimaMensagem() As String
    Pricing2027_UltimaMensagem = m_UltimaMensagem
End Function

' Quantas mensagens iriam ao MsgBox desde que o gancho foi ligado.
Public Function Pricing2027_QtdAvisos() As Long
    Pricing2027_QtdAvisos = m_QtdAvisos
End Function

Private Function TemGancho(ByVal chave As String) As Boolean
    If Not m_Teste Then Exit Function
    TemGancho = m_Amb.Exists(chave)
End Function

Private Sub Aviso(ByVal texto As String, Optional ByVal estilo As Long = vbExclamation)
    If m_Teste Then
        m_UltimaMensagem = texto
        m_QtdAvisos = m_QtdAvisos + 1
    Else
        MsgBox texto, estilo
    End If
End Sub

' ==============================================================================
' Procedimento: MotorPrecificacaoMultidirecional (porta pública)
' Finalidade: Ponto de entrada do motor. Não altera o estado do Application
'             (isso é do Pricing_RecalcularTabela). Em erro de vigência, município
'             ou base (1401-1407, base ausente), avisa e sai SEM tocar a CfPcfic.
' Parâmetros: modoAlvo - modo de 2027 ou, por compatibilidade, de 2026 (o
'             MODO_PRECO_BASE_* vira MODO_PRECO_NF_*).
' ==============================================================================
Public Sub MotorPrecificacaoMultidirecional(ByVal modoAlvo As String)
    Dim lo As New clsListState
    Dim cols As PricingColumns2027
    Dim colunaFaltante As String
    Dim arr As Variant
    Dim siglaUF As String, codIbge As String
    Dim dataVig As Date
    Dim dict As Object
    Dim fatores As Object
    Dim semImpostos As New Collection
    Dim opsDesconhecidas As New Collection
    Dim caminhoBase As String
    Dim errNum As Long, errDesc As String
    Dim i As Long

    modoAlvo = Modo2027_Normalizar(modoAlvo)
    If Not ModoValido2027(modoAlvo) Then
        Aviso "Modo de c" & ChrW(225) & "lculo desconhecido: " & modoAlvo, vbCritical
        Exit Sub
    End If

    If Not lo.Init() Then
        Aviso "Tabela de precifica" & ChrW(231) & ChrW(227) & "o """ & TABELA_PRECIFICACAO & """ n" & ChrW(227) & "o encontrada.", vbCritical
        Exit Sub
    End If
    If Not lo.TemDados Then Exit Sub

    If Not MapearColunas(lo, cols, colunaFaltante) Then
        Aviso "Erro de Mapeamento: a coluna obrigat" & ChrW(243) & "ria """ & colunaFaltante & """ n" & ChrW(227) & "o est" & ChrW(225) & _
              " presente na tabela " & TABELA_PRECIFICACAO & ". Rode Setup_Preparar2027 neste arquivo.", vbCritical
        Exit Sub
    End If

    ' Custo e Qtd Padrão (PROCV de outras abas) atualizados mesmo com o cálculo manual
    If Not m_Teste Then lo.DataBodyPadrao.Calculate
    arr = lo.DataBodyPadrao.Value2
    If Not IsArray(arr) Then Exit Sub

    ' --------------------------------------------------------------------------
    ' Parâmetros e alíquotas: qualquer falha daqui sai sem escrever na tabela
    ' --------------------------------------------------------------------------
    siglaUF = Pricing_ObterSiglaUF()
    If Len(siglaUF) = 0 Then
        Aviso "Selecione um estado v" & ChrW(225) & "lido no campo REGI" & ChrW(195) & "O (" & ABA_PARAMETROS & "!" & CELULA_UF & _
              ") antes de precificar.", vbExclamation
        Exit Sub
    End If

    On Error GoTo FalhaParametros
    dataVig = Pricing_ObterDataVigencia()
    codIbge = Pricing_ObterMunicipioIBGE()
    Impostos2027_ValidarMunicipio siglaUF, codIbge
    Set dict = Pricing_ObterImpostos2027(siglaUF, codIbge, dataVig)
    On Error GoTo 0

    Set fatores = CarregarFatoresOperacao()

    ' --------------------------------------------------------------------------
    ' Cálculo linha a linha, 100% em memória
    ' --------------------------------------------------------------------------
    For i = 1 To UBound(arr, 1)
        Call CalcularLinha(arr, i, modoAlvo, cols, dict, fatores, semImpostos, opsDesconhecidas)
    Next i

    ' --------------------------------------------------------------------------
    ' Injeção cirúrgica: impostos sempre; derivadas do modo, nunca a âncora
    ' --------------------------------------------------------------------------
    Call lo.InjetarLoteCirurgico(arr, Col_ICMS(), Col_CBSIBS(), Col_IPI(), Col_ICMSST(), Col_IPIF(), Col_STF())

    Select Case modoAlvo
        Case MODO_MARGEM_BRUTA
            Call lo.InjetarLoteCirurgico(arr, Col_PrecoFinalCaixa(), Col_PrecoFinalUnitario(), Col_PrecoNFCaixa(), Col_PrecoNFUnitario())
        Case MODO_PRECO_FINAL_CAIXA
            Call lo.InjetarLoteCirurgico(arr, Col_PrecoFinalUnitario(), Col_MargemBruta(), Col_PrecoNFCaixa(), Col_PrecoNFUnitario())
        Case MODO_PRECO_FINAL_UNITARIO
            Call lo.InjetarLoteCirurgico(arr, Col_PrecoFinalCaixa(), Col_MargemBruta(), Col_PrecoNFCaixa(), Col_PrecoNFUnitario())
        Case MODO_PRECO_NF_CAIXA
            Call lo.InjetarLoteCirurgico(arr, Col_PrecoFinalCaixa(), Col_PrecoFinalUnitario(), Col_MargemBruta(), Col_PrecoNFUnitario())
        Case MODO_PRECO_NF_UNITARIO
            Call lo.InjetarLoteCirurgico(arr, Col_PrecoFinalCaixa(), Col_PrecoFinalUnitario(), Col_MargemBruta(), Col_PrecoNFCaixa())
    End Select

    ' --------------------------------------------------------------------------
    ' RF-11: uma única mensagem
    ' --------------------------------------------------------------------------
    If semImpostos.Count > 0 Or opsDesconhecidas.Count > 0 Then
        Aviso MensagemSemImpostos(siglaUF, semImpostos, opsDesconhecidas), vbExclamation
    End If
    Exit Sub

FalhaParametros:
    errNum = Err.Number: errDesc = Err.Description
    On Error GoTo 0
    If Rtc_CodigoDoErro(errNum) > 0 Then
        Aviso "Erro " & Rtc_CodigoDoErro(errNum) & ": " & errDesc, vbExclamation
    Else
        caminhoBase = CaminhoDaBase()
        Aviso "Erro ao consultar a base de impostos:" & vbCrLf & caminhoBase & vbCrLf & vbCrLf & errDesc, vbCritical
    End If
End Sub

' ==============================================================================
' Procedimento: Pricing_RecalcularTabela (porta pública)
' Finalidade: Recalcular toda a CfPcfic com proteção do estado do Application.
' Parâmetros: modoAlvo (opcional) - âncora; vazio = âncora atual (negrito).
' ==============================================================================
Public Sub Pricing_RecalcularTabela(Optional ByVal modoAlvo As String = vbNullString)
    Dim lo As New clsListState
    Dim prevEvents As Boolean, prevScreen As Boolean
    Dim prevCalc As XlCalculation
    Dim prevCursor As Long

    If Not lo.Init() Then Exit Sub
    If Not lo.TemDados Then Exit Sub

    If Len(modoAlvo) = 0 Then
        modoAlvo = Pricing_DetectarModoAtual(lo)
    Else
        modoAlvo = Modo2027_Normalizar(modoAlvo)
    End If

    prevEvents = Application.EnableEvents
    prevScreen = Application.ScreenUpdating
    prevCalc = Application.Calculation
    prevCursor = Application.Cursor

    On Error GoTo SaidaErro
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    Call MotorPrecificacaoMultidirecional(modoAlvo)
    Call Pricing_AplicarDestaqueAncora(lo, modoAlvo)

SaidaLimpa:
    Application.Calculation = prevCalc
    Application.ScreenUpdating = prevScreen
    Application.EnableEvents = prevEvents
    Application.Cursor = prevCursor
    Exit Sub

SaidaErro:
    Aviso "Falha no c" & ChrW(225) & "lculo da precifica" & ChrW(231) & ChrW(227) & "o: " & Err.Description, vbCritical
    Resume SaidaLimpa
End Sub

' ==============================================================================
' Procedimento: Pricing_LimparCacheImpostos (porta pública, RF-13)
' ==============================================================================
Public Sub Pricing_LimparCacheImpostos()
    m_CacheChave = vbNullString
    Set m_CacheImpostos = Nothing
End Sub

' ==============================================================================
' Procedimento: Pricing_AplicarDestaqueAncora (porta pública)
' Finalidade: Destacar (negrito azul cerúleo) a coluna-âncora ativa e
'             neutralizar as demais colunas-âncora possíveis (modos de 2027).
' ==============================================================================
Public Sub Pricing_AplicarDestaqueAncora(ByVal LoPrecificacao As clsListState, ByVal modoAtual As String)
    Dim modo As Variant
    Dim idx As Long
    Dim rng As Range

    If Not LoPrecificacao.TemDados Then Exit Sub
    modoAtual = Modo2027_Normalizar(modoAtual)

    For Each modo In TodosOsModos2027()
        idx = LoPrecificacao.IndiceColuna(ColunaAncoraDoModo2027(CStr(modo)))
        If idx > 0 Then
            Set rng = LoPrecificacao.DataBodyPadrao.Columns(idx)
            If modo = modoAtual Then
                rng.Font.Color = RGB(20, 66, 114)
                rng.Font.Bold = True
                rng.Font.Size = 12
            Else
                rng.Font.ColorIndex = xlAutomatic
                rng.Font.Bold = False
                rng.Font.Size = 10
            End If
        End If
    Next modo
End Sub

' ==============================================================================
' Função: Pricing_DetectarModoAtual (porta pública)
' Finalidade: Descobrir a âncora ativa pela formatação (negrito) da primeira
'             linha. Fallback: célula A1 legada ("Preço Final" = preço
'             unitário); padrão = Margem Bruta.
' ==============================================================================
Public Function Pricing_DetectarModoAtual(ByVal LoPrecificacao As clsListState) As String
    Dim modo As Variant
    Dim idx As Long
    Dim legado As String

    If LoPrecificacao.TemDados Then
        For Each modo In TodosOsModos2027()
            idx = LoPrecificacao.IndiceColuna(ColunaAncoraDoModo2027(CStr(modo)))
            If idx > 0 Then
                If LoPrecificacao.DataBodyPadrao.Cells(1, idx).Font.Bold = True Then
                    Pricing_DetectarModoAtual = CStr(modo)
                    Exit Function
                End If
            End If
        Next modo
    End If

    legado = Util_Texto(LoPrecificacao.Planilha.Range("A1").Value2)
    If StrComp(legado, "Pre" & ChrW(231) & "o Final", vbTextCompare) = 0 Then
        Pricing_DetectarModoAtual = MODO_PRECO_FINAL_UNITARIO
    Else
        Pricing_DetectarModoAtual = MODO_MARGEM_BRUTA
    End If
End Function

' ==============================================================================
' Função: Pricing_RegimeAtual (RF-15)
' Finalidade: A spec-011 lê esta função por Application.Run para o metadado #regime.
' ==============================================================================
Public Function Pricing_RegimeAtual() As String
    Pricing_RegimeAtual = REGIME_RTC
End Function

' ==============================================================================
' Parâmetros do demonstrativo (RF-02, RF-03)
' ==============================================================================

' Valor (.Value2) da primeira célula de um nome definido; Empty se o nome não existir.
Private Function ValorDoNome(ByVal nome As String) As Variant
    Dim rng As Range

    Set rng = Pricing_CelulaDoNome(nome)
    If Not rng Is Nothing Then ValorDoNome = rng.Cells(1, 1).Value2
End Function

' Célula de um nome definido (Nothing se o nome não existir ou não for uma célula).
Public Function Pricing_CelulaDoNome(ByVal nome As String) As Range
    Dim rng As Range

    On Error Resume Next
    Set rng = ThisWorkbook.Names(nome).RefersToRange
    On Error GoTo 0
    Set Pricing_CelulaDoNome = rng
End Function

' RF-02: data de vigência da tabela (nunca a data do computador).
Public Function Pricing_ObterDataVigencia() As Date
    Dim v As Variant

    If TemGancho("data") Then v = m_Amb("data") Else v = ValorDoNome(NOME_CFG_DATA_VIGENCIA)
    Pricing_ObterDataVigencia = Pricing_ValidarDataVigencia(v)
End Function

' 1404 se vazia ou inválida; 1401 se anterior a 01/01/2027.
Public Function Pricing_ValidarDataVigencia(ByVal valor As Variant) As Date
    Dim d As Date

    If Not Util_TentarData(valor, d) Then
        Err.Raise vbObjectError + ERR_RTC_DATA_VIGENCIA, FONTE, _
                  "Informe a data de vig" & ChrW(234) & "ncia da tabela (" & NOME_CFG_DATA_VIGENCIA & ") em dd/mm/aaaa. " & _
                  "Ela escolhe as al" & ChrW(237) & "quotas de CBS e IBS; a data do computador nunca " & ChrW(233) & " usada. " & _
                  "Se o nome " & NOME_CFG_DATA_VIGENCIA & " n" & ChrW(227) & "o existir, rode Setup_Preparar2027."
    End If
    Impostos2027_ValidarDataRtc d
    Pricing_ValidarDataVigencia = d
End Function

' RF-03: código IBGE do município (opcional); vazio = "".
Public Function Pricing_ObterMunicipioIBGE() As String
    Dim v As Variant

    If TemGancho("municipio") Then v = m_Amb("municipio") Else v = ValorDoNome(NOME_CFG_MUNICIPIO)
    Pricing_ObterMunicipioIBGE = Util_Texto(v)
End Function

' ==============================================================================
' Função: Pricing_ObterSiglaUF (porta pública)
' Finalidade: Ler o estado de AreaCartoes!E9 (nome, ex. "SÃO PAULO") e
'             convertê-lo em sigla ("SP") pela tabela dUF.
' ==============================================================================
Public Function Pricing_ObterSiglaUF() As String
    Dim wsParam As Worksheet
    Dim valor As String
    Dim lo As ListObject
    Dim arr As Variant
    Dim idxNome As Long, idxSigla As Long
    Dim i As Long

    If TemGancho("uf") Then
        valor = UCase$(Util_Texto(m_Amb("uf")))
        If Len(valor) = 2 And valor Like "[A-Z][A-Z]" Then Pricing_ObterSiglaUF = valor
        Exit Function
    End If

    On Error Resume Next
    Set wsParam = ThisWorkbook.Worksheets(ABA_PARAMETROS)
    On Error GoTo 0
    If wsParam Is Nothing Then Exit Function

    valor = UCase$(Util_Texto(wsParam.Range(CELULA_UF).Value2))
    If Len(valor) = 0 Then Exit Function

    If Len(valor) = 2 And valor Like "[A-Z][A-Z]" Then
        Pricing_ObterSiglaUF = valor
        Exit Function
    End If

    Set lo = LocalizarTabela(TABELA_UF)
    If lo Is Nothing Then Exit Function
    If lo.DataBodyRange Is Nothing Then Exit Function

    idxNome = IndiceListColumn(lo, ColUF_Nome())
    idxSigla = IndiceListColumn(lo, ColUF_Sigla())
    If idxNome = 0 Or idxSigla = 0 Then Exit Function

    arr = lo.DataBodyRange.Value2
    For i = 1 To UBound(arr, 1)
        If StrComp(Util_Texto(arr(i, idxNome)), valor, vbTextCompare) = 0 Then
            valor = UCase$(Util_Texto(arr(i, idxSigla)))
            If Len(valor) = 2 And valor Like "[A-Z][A-Z]" Then Pricing_ObterSiglaUF = valor
            Exit Function
        End If
    Next i
End Function

' ==============================================================================
' Função: Pricing_ObterImpostos2027
' Finalidade: Dictionary SKU -> clsAliquotas2027DTO da UF, do município e da
'             vigência, com cache de 300 s (RF-13). Levanta 1401-1406 e erros
'             da base; quem chama decide como avisar.
' ==============================================================================
Public Function Pricing_ObterImpostos2027(ByVal siglaUF As String, ByVal codIbge As String, ByVal dataVigencia As Date) As Object
    Dim chave As String
    Dim dict As Object

    siglaUF = UCase$(Trim$(siglaUF))
    codIbge = Trim$(codIbge)
    chave = siglaUF & "|" & IIf(Len(codIbge) = 0, "*", codIbge) & "|" & TextoAAAAMMDD(dataVigencia)

    If Not m_CacheImpostos Is Nothing Then
        If m_CacheChave = chave And DateDiff("s", m_CacheHora, Now) < CACHE_SEGUNDOS Then
            Set Pricing_ObterImpostos2027 = m_CacheImpostos
            Exit Function
        End If
    End If

    Call Pricing_LimparCacheImpostos
    Set dict = Impostos2027_Carregar(CaminhoDaBase(), siglaUF, codIbge, dataVigencia)

    Set m_CacheImpostos = dict
    m_CacheChave = chave
    m_CacheHora = Now
    Set Pricing_ObterImpostos2027 = dict
End Function

Private Function CaminhoDaBase() As String
    If TemGancho("base") Then
        CaminhoDaBase = CStr(m_Amb("base"))
    Else
        CaminhoDaBase = Config_ResolveDatabaseFile(DB_FILE_IMPOSTOS)
    End If
End Function

Private Function TextoAAAAMMDD(ByVal d As Date) As String
    TextoAAAAMMDD = CStr(Year(d)) & Right$("0" & CStr(Month(d)), 2) & Right$("0" & CStr(Day(d)), 2)
End Function

' ==============================================================================
' Função: Pricing_ObterImpostosDaUF (porta pública; marcador de presença)
' Finalidade: Só para o catálogo (Catalogo_CodigosSemImpostos) avisar quais
'             códigos não têm impostos. Devolve SKU -> clsAliquotasDTO só com
'             Chave preenchida; as alíquotas de 2027 nunca passam por esse DTO.
'             Em erro de vigência, município ou base devolve Nothing.
' ==============================================================================
Public Function Pricing_ObterImpostosDaUF(ByVal siglaUF As String) As Object
    Dim real As Object
    Dim marcadores As Object
    Dim chave As Variant
    Dim m As clsAliquotasDTO

    On Error GoTo Falha
    Set real = Pricing_ObterImpostos2027(siglaUF, Pricing_ObterMunicipioIBGE(), Pricing_ObterDataVigencia())
    On Error GoTo 0

    Set marcadores = CreateObject("Scripting.Dictionary")
    marcadores.CompareMode = vbTextCompare
    For Each chave In real.Keys
        Set m = New clsAliquotasDTO
        m.Chave = CStr(chave)
        marcadores.Add CStr(chave), m
    Next chave
    Set Pricing_ObterImpostosDaUF = marcadores
    Exit Function

Falha:
    Set Pricing_ObterImpostosDaUF = Nothing
End Function

' ==============================================================================
' Função Privada: CalcularLinha
' Finalidade: Impostos, IPIF/STF e preços de uma linha (RF-09, RF-10, RF-11).
'   - SKU sem cadastro na base       -> impostos vazios e derivadas limpas
'   - Operação vazia                 -> idem (sem aviso: o usuário ainda digita)
'   - Operação não cadastrada        -> idem, com aviso
'   - Custo <= 0 ou sem código       -> linha ignorada (mantém o que estiver)
' ==============================================================================
Private Sub CalcularLinha(ByRef arr As Variant, ByVal i As Long, ByVal modo As String, ByRef cols As PricingColumns2027, _
                          ByVal dict As Object, ByVal fatores As Object, ByVal semImpostos As Collection, _
                          ByVal opsDesconhecidas As Collection)
    Dim sku As String, op As String
    Dim dto As clsAliquotas2027DTO
    Dim prod As clsProduto2027
    Dim temImpostos As Boolean
    Dim custo As Double, qtd As Double, encargos As Double, pfc As Double
    Dim colAncora As Long
    Dim vAncoraBruta As Variant
    Dim limpar As Boolean

    arr(i, cols.ICMS) = Empty
    arr(i, cols.CBSIBS) = Empty
    arr(i, cols.IPI) = Empty
    arr(i, cols.ST) = Empty
    arr(i, cols.IPIF) = Empty
    arr(i, cols.STF) = Empty

    sku = Util_ChaveSKU(arr(i, cols.Codigo))
    If Len(sku) = 0 Then Exit Sub

    If Not dict.Exists(sku) Then
        AdicionarUnico semImpostos, sku
    Else
        Set dto = dict(sku)
        Set prod = New clsProduto2027
        Call prod.Init(dto)
        arr(i, cols.IPIF) = prod.IPIFora
        arr(i, cols.STF) = prod.STFora

        op = Util_Texto(arr(i, cols.Operacao))
        If Len(op) > 0 Then
            If fatores.Exists(op) Then
                Call prod.AplicarOperacao(CDbl(fatores(op)))
                arr(i, cols.ICMS) = prod.ICMS
                arr(i, cols.CBSIBS) = prod.CBSIBS
                arr(i, cols.IPI) = prod.IPI
                arr(i, cols.ST) = prod.ST
                temImpostos = True
            Else
                AdicionarUnico opsDesconhecidas, op
            End If
        End If
    End If

    custo = Util_ToDouble(arr(i, cols.Custo))
    If custo <= 0# Then Exit Sub

    colAncora = ColunaDaAncora(modo, cols)
    vAncoraBruta = arr(i, colAncora)
    If IsError(vAncoraBruta) Then Exit Sub

    If Not temImpostos Then
        Call LimparDerivados(arr, i, cols, colAncora)
        Exit Sub
    End If

    If Len(Trim$(CStr(vAncoraBruta))) = 0 Then
        Call LimparDerivados(arr, i, cols, colAncora)
        Exit Sub
    End If
    If Not IsNumeric(vAncoraBruta) Then Exit Sub

    qtd = Util_ToDouble(arr(i, cols.Qtd))
    encargos = Calc2027_Encargos(Util_ToDouble(arr(i, cols.Frete)), Util_ToDouble(arr(i, cols.Comissao)), _
                                 Util_ToDouble(arr(i, cols.Acordo)), Util_ToDouble(arr(i, cols.Outros)), prod)

    If Not Calc2027_PFCDaAncora(modo, CDbl(vAncoraBruta), custo, qtd, encargos, prod.FatorPrecoNF, pfc, limpar) Then
        If limpar Then Call LimparDerivados(arr, i, cols, colAncora)
        Exit Sub
    End If

    arr(i, cols.PFC) = pfc
    arr(i, cols.PNC) = pfc * prod.FatorPrecoNF
    If modo <> MODO_MARGEM_BRUTA Then arr(i, cols.Margem) = Calc2027_Margem(custo, encargos, pfc)
    If qtd > 0# Then
        arr(i, cols.PFU) = pfc / qtd
        arr(i, cols.PNU) = pfc * prod.FatorPrecoNF / qtd
    Else
        arr(i, cols.PFU) = Empty
        arr(i, cols.PNU) = Empty
    End If
End Sub

Private Sub LimparDerivados(ByRef arr As Variant, ByVal i As Long, ByRef cols As PricingColumns2027, ByVal colAncora As Long)
    If colAncora <> cols.Margem Then arr(i, cols.Margem) = Empty
    If colAncora <> cols.PFC Then arr(i, cols.PFC) = Empty
    If colAncora <> cols.PFU Then arr(i, cols.PFU) = Empty
    If colAncora <> cols.PNC Then arr(i, cols.PNC) = Empty
    If colAncora <> cols.PNU Then arr(i, cols.PNU) = Empty
End Sub

Private Function ColunaDaAncora(ByVal modo As String, ByRef cols As PricingColumns2027) As Long
    Select Case modo
        Case MODO_MARGEM_BRUTA:         ColunaDaAncora = cols.Margem
        Case MODO_PRECO_FINAL_CAIXA:    ColunaDaAncora = cols.PFC
        Case MODO_PRECO_FINAL_UNITARIO: ColunaDaAncora = cols.PFU
        Case MODO_PRECO_NF_CAIXA:       ColunaDaAncora = cols.PNC
        Case MODO_PRECO_NF_UNITARIO:    ColunaDaAncora = cols.PNU
    End Select
End Function

Private Sub AdicionarUnico(ByVal itens As Collection, ByVal texto As String)
    Dim item As Variant

    For Each item In itens
        If StrComp(CStr(item), texto, vbTextCompare) = 0 Then Exit Sub
    Next item
    itens.Add texto
End Sub

Private Function MensagemSemImpostos(ByVal siglaUF As String, ByVal semImpostos As Collection, _
                                     ByVal opsDesconhecidas As Collection) As String
    Dim msg As String

    If semImpostos.Count > 0 Then
        msg = semImpostos.Count & " c" & ChrW(243) & "digo(s) sem impostos na base de 2027 para a UF " & siglaUF & _
              " (pre" & ChrW(231) & "os n" & ChrW(227) & "o calculados): " & Util_JuntarLista(semImpostos, MAX_CODIGOS_MSG) & "."
    End If
    If opsDesconhecidas.Count > 0 Then
        If Len(msg) > 0 Then msg = msg & vbCrLf & vbCrLf
        msg = msg & opsDesconhecidas.Count & " opera" & ChrW(231) & ChrW(227) & "o(" & ChrW(245) & "es) n" & ChrW(227) & "o cadastrada(s) em " & _
              Tabela_Operacoes() & " (pre" & ChrW(231) & "os n" & ChrW(227) & "o calculados): " & Util_JuntarLista(opsDesconhecidas, MAX_CODIGOS_MSG) & "."
    End If
    MensagemSemImpostos = msg
End Function

' ==============================================================================
' Mapeamento de colunas (todas obrigatórias: o motor lê ou escreve cada uma)
' ==============================================================================
Private Function MapearColunas(ByVal lo As clsListState, ByRef cols As PricingColumns2027, ByRef outFaltante As String) As Boolean
    If Not ResolverColuna(lo, Col_Codigo(), cols.Codigo, outFaltante) Then Exit Function
    If Not ResolverColuna(lo, Col_QtdPadrao(), cols.Qtd, outFaltante) Then Exit Function
    If Not ResolverColuna(lo, Col_Custo(), cols.Custo, outFaltante) Then Exit Function
    If Not ResolverColuna(lo, Col_Frete(), cols.Frete, outFaltante) Then Exit Function
    If Not ResolverColuna(lo, Col_Acordo(), cols.Acordo, outFaltante) Then Exit Function
    If Not ResolverColuna(lo, Col_Comissao(), cols.Comissao, outFaltante) Then Exit Function
    If Not ResolverColuna(lo, Col_Outros(), cols.Outros, outFaltante) Then Exit Function
    If Not ResolverColuna(lo, Col_Operacao(), cols.Operacao, outFaltante) Then Exit Function
    If Not ResolverColuna(lo, Col_ICMS(), cols.ICMS, outFaltante) Then Exit Function
    If Not ResolverColuna(lo, Col_CBSIBS(), cols.CBSIBS, outFaltante) Then Exit Function
    If Not ResolverColuna(lo, Col_IPI(), cols.IPI, outFaltante) Then Exit Function
    If Not ResolverColuna(lo, Col_ICMSST(), cols.ST, outFaltante) Then Exit Function
    If Not ResolverColuna(lo, Col_IPIF(), cols.IPIF, outFaltante) Then Exit Function
    If Not ResolverColuna(lo, Col_STF(), cols.STF, outFaltante) Then Exit Function
    If Not ResolverColuna(lo, Col_MargemBruta(), cols.Margem, outFaltante) Then Exit Function
    If Not ResolverColuna(lo, Col_PrecoFinalCaixa(), cols.PFC, outFaltante) Then Exit Function
    If Not ResolverColuna(lo, Col_PrecoFinalUnitario(), cols.PFU, outFaltante) Then Exit Function
    If Not ResolverColuna(lo, Col_PrecoNFCaixa(), cols.PNC, outFaltante) Then Exit Function
    If Not ResolverColuna(lo, Col_PrecoNFUnitario(), cols.PNU, outFaltante) Then Exit Function
    MapearColunas = True
End Function

Private Function ResolverColuna(ByVal lo As clsListState, ByVal nome As String, _
                                ByRef outIndice As Long, ByRef outFaltante As String) As Boolean
    outIndice = lo.IndiceColuna(nome)
    If outIndice = 0 Then outFaltante = nome
    ResolverColuna = (outIndice > 0)
End Function

' ==============================================================================
' CfOperações: Operação -> Fator (RF-09)
' ==============================================================================
Private Function CarregarFatoresOperacao() As Object
    Dim dict As Object
    Dim lo As ListObject
    Dim arr As Variant
    Dim idxOp As Long, idxFator As Long
    Dim chave As String
    Dim k As Variant
    Dim i As Long

    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare
    Set CarregarFatoresOperacao = dict

    If TemGancho("operacoes") Then
        For Each k In m_Amb("operacoes").Keys
            dict(CStr(k)) = CDbl(m_Amb("operacoes")(k))
        Next k
        Exit Function
    End If

    Set lo = LocalizarTabela(Tabela_Operacoes())
    If lo Is Nothing Then Exit Function
    If lo.DataBodyRange Is Nothing Then Exit Function

    idxOp = IndiceListColumn(lo, Col_Operacao())
    idxFator = IndiceListColumn(lo, ColOp_Fator())
    If idxOp = 0 Or idxFator = 0 Then Exit Function

    arr = lo.DataBodyRange.Value2
    For i = 1 To UBound(arr, 1)
        chave = Util_Texto(arr(i, idxOp))
        If Len(chave) > 0 And Not dict.Exists(chave) Then dict.Add chave, Util_ToDouble(arr(i, idxFator))
    Next i
End Function

Private Function LocalizarTabela(ByVal nomeTabela As String) As ListObject
    Dim ws As Worksheet

    On Error Resume Next
    For Each ws In ThisWorkbook.Worksheets
        Set LocalizarTabela = ws.ListObjects(nomeTabela)
        If Not LocalizarTabela Is Nothing Then Exit For
    Next ws
    On Error GoTo 0
End Function

Private Function IndiceListColumn(ByVal lo As ListObject, ByVal nomeColuna As String) As Long
    On Error Resume Next
    IndiceListColumn = lo.ListColumns(nomeColuna).Index
    On Error GoTo 0
End Function

' ==============================================================================
' Função: Pricing_ImportarLinhasHerdadas (RF-17, Integration Contract 02)
' Finalidade: Receber, do Engine (spec-012), o cabeçalho e o .Value2 da CfPcfic de
'             origem (de 2026) e substituir a CfPcfic deste arquivo. Copia, por
'             NOME de coluna, Código, Operação, Frete, Comissão, Acordo, Outros e
'             Margem Bruta (%); cadastro e custos vêm das rotinas atuais; a
'             tabela é recalculada com âncora Margem Bruta (D15). O arquivo de
'             origem nunca é alterado.
' Retorno: resposta no formato do RF-02 da spec-013: Status OK com
'          PayloadResponse.linhas, ou ERRO 1407 (cabeçalho sem Código ou Margem
'          Bruta (%), dados que não são uma matriz 2-D, origem sem linhas, ou
'          tabela de destino ausente). Em ERRO por cabeçalho ou dados, a
'          CfPcfic de destino fica intacta.
' ==============================================================================
Public Function Pricing_ImportarLinhasHerdadas(ByVal cabecalhos As Variant, ByVal dados As Variant) As String
    Dim nomes As Variant
    Dim posOrigem(0 To 6) As Long
    Dim lo As New clsListState
    Dim linhasOk() As Long
    Dim nOk As Long
    Dim arr As Variant
    Dim primeira As Long
    Dim ini As Long, fim As Long, baseCab As Long, baseDados As Long
    Dim k As Long, r As Long, j As Long
    Dim v As Variant
    Dim prevEvents As Boolean, prevScreen As Boolean
    Dim prevCalc As XlCalculation
    Dim errNum As Long, errDesc As String
    Dim ok As Boolean

    nomes = Array(Col_Codigo(), Col_Operacao(), Col_Frete(), Col_Comissao(), Col_Acordo(), Col_Outros(), Col_MargemBruta())

    ' ---- Validação (nada é alterado se falhar) ------------------------------
    cabecalhos = CabecalhoComoVetor(cabecalhos)
    If Not IsArray(cabecalhos) Then
        Pricing_ImportarLinhasHerdadas = RespostaErro(ERR_RTC_HERANCA_INVALIDA, "O cabe" & ChrW(231) & "alho herdado n" & ChrW(227) & "o " & ChrW(233) & " um vetor.")
        Exit Function
    End If
    If Not EhMatriz2D(dados) Then
        Pricing_ImportarLinhasHerdadas = RespostaErro(ERR_RTC_HERANCA_INVALIDA, "Os dados herdados n" & ChrW(227) & "o s" & ChrW(227) & "o uma matriz de duas dimens" & ChrW(245) & "es.")
        Exit Function
    End If

    baseCab = LBound(cabecalhos)
    baseDados = LBound(dados, 2)
    For k = 0 To 6
        For j = LBound(cabecalhos) To UBound(cabecalhos)
            If StrComp(Util_Texto(cabecalhos(j)), CStr(nomes(k)), vbTextCompare) = 0 Then
                If baseDados + (j - baseCab) <= UBound(dados, 2) Then posOrigem(k) = baseDados + (j - baseCab)
                Exit For
            End If
        Next j
    Next k
    If posOrigem(0) = 0 Or posOrigem(6) = 0 Then
        Pricing_ImportarLinhasHerdadas = RespostaErro(ERR_RTC_HERANCA_INVALIDA, _
            "O cabe" & ChrW(231) & "alho herdado precisa ter as colunas """ & Col_Codigo() & """ e """ & Col_MargemBruta() & """.")
        Exit Function
    End If

    ReDim linhasOk(1 To UBound(dados, 1) - LBound(dados, 1) + 1)
    For r = LBound(dados, 1) To UBound(dados, 1)
        If Len(Util_ChaveSKU(dados(r, posOrigem(0)))) > 0 Then
            nOk = nOk + 1
            linhasOk(nOk) = r
        End If
    Next r
    If nOk = 0 Then
        Pricing_ImportarLinhasHerdadas = RespostaErro(ERR_RTC_HERANCA_INVALIDA, "A tabela herdada n" & ChrW(227) & "o tem nenhuma linha com " & Col_Codigo() & ".")
        Exit Function
    End If

    If Not lo.Init() Then
        Pricing_ImportarLinhasHerdadas = RespostaErro(ERR_RTC_HERANCA_INVALIDA, "Tabela de precifica" & ChrW(231) & ChrW(227) & "o """ & TABELA_PRECIFICACAO & """ n" & ChrW(227) & "o encontrada.")
        Exit Function
    End If
    For k = 0 To 6
        If lo.IndiceColuna(CStr(nomes(k))) = 0 Then
            Pricing_ImportarLinhasHerdadas = RespostaErro(ERR_RTC_HERANCA_INVALIDA, "A tabela " & TABELA_PRECIFICACAO & " deste arquivo n" & ChrW(227) & "o tem a coluna """ & CStr(nomes(k)) & """.")
            Exit Function
        End If
    Next k

    ' ---- Substituição da tabela ---------------------------------------------
    prevEvents = Application.EnableEvents
    prevScreen = Application.ScreenUpdating
    prevCalc = Application.Calculation
    On Error GoTo FalhaImport
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    Call EsvaziarTabela(lo.Tabela)
    primeira = lo.AdicionarLinhas(nOk)
    arr = lo.DataBodyPadrao.Value2
    For k = 1 To nOk
        r = linhasOk(k)
        For j = 0 To 6
            If posOrigem(j) > 0 Then
                v = dados(r, posOrigem(j))
                If IsError(v) Then v = Empty
                If VarType(v) = vbString Then
                    If Len(Trim$(v)) = 0 Then v = Empty
                End If
                arr(primeira + k - 1, lo.IndiceColuna(CStr(nomes(j)))) = v
            End If
        Next j
    Next k
    Call lo.InjetarColunas(arr, nomes)

    Application.Calculation = prevCalc
    Application.ScreenUpdating = prevScreen
    Application.EnableEvents = prevEvents
    On Error GoTo 0

    ' ---- Cadastro, custos e recálculo com a margem herdada ------------------
    If TemGancho("custos") Then
        Call PreencherCadastroDeTeste(lo)
        ok = True
    Else
        ok = Pricing_PreencherCadastro()
        If ok Then ok = Pricing_PreencherCustos()
    End If
    If Not ok Then
        Pricing_ImportarLinhasHerdadas = RespostaErro(ERR_RTC_HERANCA_INVALIDA, _
            "As linhas foram importadas, mas o cadastro ou os custos n" & ChrW(227) & "o puderam ser preenchidos; os pre" & ChrW(231) & "os n" & ChrW(227) & "o foram calculados.")
        Exit Function
    End If

    Call Pricing_RecalcularTabela(MODO_MARGEM_BRUTA)
    Pricing_ImportarLinhasHerdadas = RespostaOk(nOk)
    Exit Function

FalhaImport:
    errNum = Err.Number: errDesc = Err.Description
    On Error Resume Next
    Application.Calculation = prevCalc
    Application.ScreenUpdating = prevScreen
    Application.EnableEvents = prevEvents
    On Error GoTo 0
    Pricing_ImportarLinhasHerdadas = RespostaErro(ERR_RTC_HERANCA_INVALIDA, "Falha ao importar as linhas herdadas (" & errNum & "): " & errDesc)
End Function

' Apaga todas as linhas e limpa só as colunas que não são fórmula da linha que sobra.
Private Sub EsvaziarTabela(ByVal lo As ListObject)
    Dim lc As ListColumn
    Dim c As Range
    Dim n As Long

    If lo.DataBodyRange Is Nothing Then Exit Sub
    n = lo.ListRows.Count
    If n > 1 Then lo.DataBodyRange.Offset(1, 0).Resize(n - 1).Delete
    For Each lc In lo.ListColumns
        Set c = lc.DataBodyRange.Cells(1, 1)
        If Not c.HasFormula Then c.ClearContents
    Next lc
End Sub

' Teste: grava Custo e Qtd Padrão pelo dicionário "custos" (código -> Array(custo, qtd)).
Private Sub PreencherCadastroDeTeste(ByVal lo As clsListState)
    Dim arr As Variant
    Dim idxCod As Long, idxCusto As Long, idxQtd As Long
    Dim chave As String
    Dim i As Long

    idxCod = lo.IndiceColuna(Col_Codigo())
    idxCusto = lo.IndiceColuna(Col_Custo())
    idxQtd = lo.IndiceColuna(Col_QtdPadrao())
    arr = lo.DataBodyPadrao.Value2
    For i = 1 To UBound(arr, 1)
        chave = Util_ChaveSKU(arr(i, idxCod))
        If Len(chave) > 0 Then
            If m_Amb("custos").Exists(chave) Then
                arr(i, idxCusto) = m_Amb("custos")(chave)(0)
                arr(i, idxQtd) = m_Amb("custos")(chave)(1)
            End If
        End If
    Next i
    Call lo.InjetarColunas(arr, Array(Col_Custo(), Col_QtdPadrao()))
End Sub

' Vetor 1-D de nomes. Aceita também uma matriz de uma linha (.Value2 de um
' cabeçalho de tabela). Devolve Empty se não for nenhum dos dois.
Private Function CabecalhoComoVetor(ByVal v As Variant) As Variant
    Dim n As Long
    Dim ini As Long, fim As Long
    Dim saida() As Variant
    Dim j As Long
    Dim dois As Boolean

    If Not IsArray(v) Then Exit Function
    On Error Resume Next
    n = UBound(v, 2)
    dois = (Err.Number = 0)
    Err.Clear
    On Error GoTo 0

    If Not dois Then
        CabecalhoComoVetor = v
        Exit Function
    End If
    If LBound(v, 1) <> UBound(v, 1) Then Exit Function      ' mais de uma linha
    ReDim saida(0 To UBound(v, 2) - LBound(v, 2))
    For j = LBound(v, 2) To UBound(v, 2)
        saida(j - LBound(v, 2)) = v(LBound(v, 1), j)
    Next j
    CabecalhoComoVetor = saida
End Function

Private Function EhMatriz2D(ByVal v As Variant) As Boolean
    Dim n As Long

    If Not IsArray(v) Then Exit Function
    On Error Resume Next
    n = UBound(v, 2)
    EhMatriz2D = (Err.Number = 0)
    Err.Clear
    On Error GoTo 0
End Function

' ------------------------------------------------------------------------------
' Respostas no formato do RF-02 da spec-013 (montadas aqui para este módulo não
' depender do JsonConverter; os campos e o formato são os mesmos).
' ------------------------------------------------------------------------------
Private Function RespostaOk(ByVal linhas As Long) As String
    RespostaOk = "{""Status"":""OK"",""Success"":true,""ErrorCode"":0,""ErrorMessage"":"""",""Etapa"":"""",""CorrelationId"":""" & _
                 NovaGuid() & """,""DuracaoMs"":0,""PayloadResponse"":{""linhas"":" & CStr(linhas) & "}}"
End Function

Private Function RespostaErro(ByVal codigo As Long, ByVal mensagem As String) As String
    RespostaErro = "{""Status"":""ERRO"",""Success"":false,""ErrorCode"":" & CStr(codigo) & ",""ErrorMessage"":""" & _
                   EscaparJson(mensagem) & """,""Etapa"":""Pricing_ImportarLinhasHerdadas"",""CorrelationId"":""" & NovaGuid() & _
                   """,""DuracaoMs"":0,""PayloadResponse"":{}}"
End Function

Private Function EscaparJson(ByVal s As String) As String
    Dim i As Long
    Dim c As String
    Dim r As String
    Dim n As Long

    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        n = AscW(c)
        Select Case n
            Case 34: r = r & "\"""
            Case 92: r = r & "\\"
            Case 8: r = r & "\b"
            Case 9: r = r & "\t"
            Case 10: r = r & "\n"
            Case 12: r = r & "\f"
            Case 13: r = r & "\r"
            Case Is < 32: r = r & "\u" & Right$("0000" & Hex$(n), 4)
            Case Is > 126: r = r & "\u" & Right$("0000" & Hex$(IIf(n < 0, n + 65536, n)), 4)
            Case Else: r = r & c
        End Select
    Next i
    EscaparJson = r
End Function

' GUID v4 pseudoaleatório (o RF-02 só exige o formato; o Engine confere o dele)
Private Function NovaGuid() As String
    Dim s As String
    Dim i As Long

    Randomize
    For i = 1 To 32
        s = s & Mid$("0123456789ABCDEF", Int(Rnd() * 16) + 1, 1)
    Next i
    Mid$(s, 13, 1) = "4"
    Mid$(s, 17, 1) = Mid$("89AB", Int(Rnd() * 4) + 1, 1)
    NovaGuid = Left$(s, 8) & "-" & Mid$(s, 9, 4) & "-" & Mid$(s, 13, 4) & "-" & Mid$(s, 17, 4) & "-" & Mid$(s, 21, 12)
End Function
