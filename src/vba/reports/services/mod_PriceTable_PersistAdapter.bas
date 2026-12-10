Attribute VB_Name = "mod_PriceTable_PersistAdapter"
' ==============================================================================
' Módulo: mod_PriceTable_PersistAdapter
' Camada: Excel Adapter (Tabela de Preços) - NÃO vai para a DLL  [spec-011, Module 5]
' Nome: a spec o chama de mod_PriceTable_PersistenceAdapter (33 caracteres); o
'       VBA aceita no máximo 31, por isso PersistAdapter.
' Finalidade: Contratos públicos consumidos pelas specs 010 e 008, ligando a
'             planilha (CfPcfic, nomes definidos, AreaCartoes) ao serviço puro
'             do .csv (mod_PriceTable_CsvService) e ao catálogo central
'             (mod_PriceTable_CatalogRepo):
'   - PriceTable_SalvarInstantaneo       : grava o .csv e registra no catálogo (RF-01 a RF-07)
'   - PriceTable_ListarPrecificacoes     : matriz (n, 5) para o seletor da spec-010 (RF-09, RF-10)
'   - PriceTable_RecuperarIdentificacao  : identificação do .csv mais recente deste
'                                          demonstrativo, só na pasta local (RF-12)
'   - PriceTable_SincronizarCatalogo     : registra os .csv que faltam no catálogo (RF-08)
'   - Setup_SincronizarCatalogoPrecificacoes / Setup_CriarBaseTabelasPrecos :
'                                          macros de implantação (as únicas com MsgBox, além do RF-07)
' Proibições (spec): não formata CSV, não escreve SQL e não abre formulários.
' Estado do Excel: SalvarInstantaneo e ListarPrecificacoes desligam ScreenUpdating,
'             EnableEvents e Calculation e os devolvem em todas as saídas, inclusive
'             erro (Critério 11). RecuperarIdentificacao e SincronizarCatalogo não
'             mexem no estado e nunca disparam erro.
' Erros (vbObjectError + n): 1101 sem produtos, 1102 coluna não encontrada,
'   1103 demonstrativo fora de pasta local/de rede, 1105 identificação inválida,
'   1106 Exportações sem cotação. 1104 e 1111 a 1114 vêm do mod_PriceTable_CsvService.
' Integração: a spec-010 chama estes contratos diretamente (mesmo projeto),
'   porque um erro levantado dentro de uma macro chamada por Application.Run
'   não volta para quem chamou. As funções de 2027 (Pricing_RegimeAtual, Col_CBS etc.,
'   spec-015) também são chamadas por Application.Run, em tratamento de erro
'   isolado: no demonstrativo de 2026 elas não existem e equivalem a "vazio".
' Ganchos de teste (uso exclusivo de tst_PriceTable_AdapterTests; mesmo padrão do
'   mod_PriceTable_UiAdapter): PriceTable_PersistenciaAmbienteTeste redireciona
'   pasta, nome do demonstrativo, base do catálogo, regime, vigência, município e
'   as colunas de 2027, e liga o modo de teste (sem MsgBox; a mensagem fica
'   guardada). Sem o gancho, nada disso é lido.
' Dependências: mod_PriceTable_CsvService, mod_PriceTable_CatalogRepo,
'   mod_PriceTable_Regioes, mod_PriceTable_ParamService, mod_AdoExcel,
'   mod_Config, mod_DataUtils, mod_PricingSchema, mod_PricingPacoteCustos e
'   clsListState (localiza a CfPcfic).
' Conformidade: encoding-rules (strings funcionais 100% ASCII, acentos via ChrW).
' ==============================================================================

Option Explicit

' ---- Erros (spec-011, Input Contract 01) -----------------------------------------
Private Const ERR_SEM_PRODUTOS As Long = vbObjectError + 1101
Private Const ERR_COLUNA As Long = vbObjectError + 1102
Private Const ERR_PASTA_INVALIDA As Long = vbObjectError + 1103
Private Const ERR_IDENTIFICACAO As Long = vbObjectError + 1105
Private Const ERR_COTACAO As Long = vbObjectError + 1106

Private Const FONTE As String = "mod_PriceTable_PersistAdapter"

' ---- Regime e nomes definidos (spec-015) -------------------------------------------
Private Const REGIME_2027 As String = "RTC_2027"
Private Const MACRO_REGIME As String = "Pricing_RegimeAtual"
Private Const NOME_VIGENCIA As String = "cfg_DataVigencia"
Private Const NOME_MUNICIPIO As String = "cfg_MunicipioIBGE"

' ---- Catálogo (RF-07) -----------------------------------------------------------------
Private Const TENTATIVAS_CATALOGO As Long = 3

' ---- Posições do Integration Contract 03 (as mesmas do mod_PriceTable_CsvService) --------
Private Const POS_CODIGO As Long = 1
Private Const POS_DESCRICAO As Long = 2
Private Const POS_GRUPO As Long = 3
Private Const POS_QTD As Long = 4
Private Const POS_PESO As Long = 5
Private Const POS_BARRAS As Long = 6
Private Const POS_IPI As Long = 7
Private Const POS_ICMS_ST As Long = 8
Private Const POS_PRECO_1 As Long = 9
Private Const POS_PRECO_2 As Long = 10
Private Const POS_FINAL_CAIXA As Long = 11
Private Const POS_FINAL_UNIT As Long = 12
Private Const POS_CBS As Long = 13
Private Const POS_IBS As Long = 14
Private Const QTD_POSICOES As Long = 14

' ---- Estado de módulo (ganchos de teste) ------------------------------------------------
Private m_Ambiente As Object               ' Dictionary de redirecionamentos; Nothing fora dos testes
Private m_TabelaTeste As Object            ' ListObject sintético no lugar da CfPcfic
Private m_UltimaMensagem As String         ' testes: última mensagem que iria ao MsgBox
Private m_Tentativas As Long               ' tentativas da última gravação no catálogo

' ==============================================================================
' CONTRATOS PÚBLICOS
' ==============================================================================

' ==============================================================================
' Função: PriceTable_SalvarInstantaneo (RF-01, Integration Contract 01, pipeline 3.1)
' Finalidade: Gravar o instantâneo da CfPcfic na pasta .csv do demonstrativo e
'             registrá-lo no catálogo central.
' Parâmetros:
'   - nome, numero: identificação da tabela (vazios após Trim$ geram 1105)
'   - tipoFrete   : "CIF" ou "FOB" após Trim$ (outro valor gera 1105)
'   - cotacaoDolar: obrigatória (> 0) só nos números de Exportações (1106); nos
'                   demais é ignorada e #cotacao_dolar fica vazio
' Retorno: caminho completo do .csv gravado (o identificador da precificação).
' Erros: 1101 a 1106 e 1111 a 1114 por Err.Raise, depois de restaurar o estado do
'        Excel. Falha só do catálogo não é erro: o .csv fica salvo, o caminho é
'        devolvido e o usuário recebe o aviso do RF-07 (3 tentativas, 1 s entre elas).
' ==============================================================================
Public Function PriceTable_SalvarInstantaneo(ByVal nome As String, ByVal numero As String, ByVal tipoFrete As String, _
                                             Optional ByVal cotacaoDolar As Double = 0) As String
    Dim estado As Variant
    Dim errNum As Long, errDesc As String, errSrc As String
    Dim linhas As Variant
    Dim qtd As Long
    Dim meta As Object
    Dim momento As Date
    Dim texto As String
    Dim pastaDoCsv As String
    Dim arquivo As String
    Dim caminho As String
    Dim avisar As Boolean

    estado = CapturarEstadoExcel()
    On Error GoTo Falha
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    Application.Cursor = xlWait

    ' 1. Validações (1103, 1105, 1106)
    ExigirPastaLocal
    nome = Trim$(nome)
    numero = Trim$(numero)
    tipoFrete = Trim$(tipoFrete)
    If Len(nome) = 0 Or Len(numero) = 0 Then Err.Raise ERR_IDENTIFICACAO, FONTE, MsgIdentificacao()
    If tipoFrete <> FRETE_CIF And tipoFrete <> FRETE_FOB Then Err.Raise ERR_IDENTIFICACAO, FONTE, MsgIdentificacao()
    If PriceTable_EhExportacao(numero) Then
        If cotacaoDolar <= 0 Then Err.Raise ERR_COTACAO, FONTE, MsgCotacao()
    End If

    ' 2. Sincronização silenciosa (nunca interrompe)
    Call PriceTable_SincronizarCatalogo

    ' 3 e 4. Ingestão (leitura única de .Value2) e projeção
    qtd = LerPrecificacaoEmTela(linhas)

    ' 5. Metadados, com Now capturado uma única vez
    momento = Now
    Set meta = MontarMetadados(nome, numero, tipoFrete, cotacaoDolar, momento, linhas, qtd)

    ' 6 a 8. Serialização, nome livre, pasta e gravação única
    texto = PriceTable_SerializarCsv(meta, linhas, qtd)
    pastaDoCsv = PastaCsv()
    PriceTable_GarantirPasta pastaDoCsv
    arquivo = PriceTable_ResolverNomeLivre(pastaDoCsv, Sep(), PriceTable_MontarNomeArquivo(nome, numero, momento))
    caminho = pastaDoCsv & Sep() & arquivo
    PriceTable_GravarTextoUtf8 caminho, texto

    ' 9. Catálogo: falha não é erro
    If Not RegistrarNoCatalogo(meta, caminho) Then avisar = True

    PriceTable_SalvarInstantaneo = caminho
    On Error GoTo 0

    ' 10. Estado do Excel de volta; o aviso só depois, com a tela normal
    RestaurarEstadoExcel estado
    If avisar Then Mostrar MsgCatalogoPendente(), vbExclamation
    Exit Function

Falha:
    errNum = Err.Number: errDesc = Err.Description: errSrc = Err.Source
    RestaurarEstadoExcel estado
    Err.Raise errNum, errSrc, errDesc
End Function

' ==============================================================================
' Função: PriceTable_ListarPrecificacoes (RF-09, RF-10, Integration Contract 02, pipeline 3.2)
' Finalidade: Precificações salvas da tabela atual (pasta .csv da pasta da tabela,
'             com os salvamentos de todas as revisões), para o seletor da spec-010.
'             Junta o catálogo (só os registros cujo arquivo ainda existe) com os
'             .csv da pasta que seguem o padrão do nome e não estão nele. Com o
'             catálogo indisponível, usa só a varredura da pasta, sem aviso.
' Retorno: Variant(1 To n, 1 To 5) em ordem decrescente de data e hora:
'          (1) caminho completo, (2) nome da tabela, (3) número, (4) data e hora
'          (Date), (5) revisão do demonstrativo que salvou (#revisao ou ""). Sem
'          nenhuma precificação (ou sem pasta .csv), Empty.
' Erros: 1103 se o demonstrativo não estiver numa pasta local ou de rede.
'        Indisponibilidade do catálogo nunca é erro.
' ==============================================================================
Public Function PriceTable_ListarPrecificacoes() As Variant
    Dim estado As Variant
    Dim errNum As Long, errDesc As String, errSrc As String
    Dim pastaDoCsv As String
    Dim catalogo As Object
    Dim itens As Collection
    Dim arquivos As Collection
    Dim chave As Variant
    Dim item As Variant
    Dim reg As Variant

    estado = CapturarEstadoExcel()
    On Error GoTo Falha
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    ' 1. Pasta .csv; sem ela, não há o que listar
    ExigirPastaLocal
    pastaDoCsv = PastaCsv()
    If PastaExiste(pastaDoCsv) Then

        ' 2. Sincronização silenciosa
        Call PriceTable_SincronizarCatalogo

        ' 3 e 4. Catálogo da pasta, só com os arquivos que ainda existem
        Set catalogo = CatalogoDaPasta(pastaDoCsv)
        Set itens = New Collection
        For Each chave In catalogo.Keys
            If ArquivoExiste(CStr(chave)) Then
                reg = catalogo(chave)
                itens.Add Array(CStr(chave), reg(0), reg(1), reg(2), reg(3))
            End If
        Next chave

        ' 5. Varredura: válidos que não estão no catálogo (revisão lida do .csv)
        Set arquivos = PriceTable_ListarArquivosValidos(pastaDoCsv, Sep())
        For Each item In arquivos
            If Not catalogo.Exists(CStr(item(0))) Then
                itens.Add Array(item(0), item(1), item(2), item(3), RevisaoDoArquivo(CStr(item(0))))
            End If
        Next item

        ' 6. Matriz (n, 5) em ordem decrescente
        PriceTable_ListarPrecificacoes = PriceTable_MontarListaOrdenada(itens)
    End If
    On Error GoTo 0

    RestaurarEstadoExcel estado
    Exit Function

Falha:
    errNum = Err.Number: errDesc = Err.Description: errSrc = Err.Source
    RestaurarEstadoExcel estado
    Err.Raise errNum, errSrc, errDesc
End Function

' ==============================================================================
' Função: PriceTable_RecuperarIdentificacao (RF-12, Integration Contract 04)
' Finalidade: Identificação do .csv válido mais recente deste demonstrativo
'             (#demonstrativo = nome deste arquivo, sem diferenciar maiúsculas),
'             procurado só na pasta .csv local, sem catálogo central. Não grava
'             nada e nunca dispara erro.
' Retorno: Array(nome, numero, caminhoCsv, tipoFrete, cotacaoDolar), ou Empty se
'          não houver nenhum (ou em qualquer falha).
' ==============================================================================
Public Function PriceTable_RecuperarIdentificacao() As Variant
    On Error GoTo Falha
    If PastaInvalida(PastaDemonstrativo()) Then Exit Function
    PriceTable_RecuperarIdentificacao = PriceTable_BuscarUltimaDoDemonstrativo(PastaCsv(), Sep(), NomeDemonstrativo())
    Exit Function

Falha:
    PriceTable_RecuperarIdentificacao = Empty
    Err.Clear
End Function

' ==============================================================================
' Função: PriceTable_SincronizarCatalogo (RF-08, pipeline 3.3)
' Finalidade: Registrar no catálogo central os .csv válidos da pasta .csv deste
'             demonstrativo que ainda não estão lá. Roda em silêncio no início de
'             cada salvamento e de cada listagem; falha dela nunca as interrompe.
' Retorno: quantidade de registros incluídos; 0 em qualquer falha (base ausente,
'          bloqueada, demonstrativo fora de pasta local). Nunca dispara erro.
' ==============================================================================
Public Function PriceTable_SincronizarCatalogo() As Long
    Dim erro As String

    PriceTable_SincronizarCatalogo = SincronizarCom(erro)
End Function

' ==============================================================================
' Procedimento: Setup_SincronizarCatalogoPrecificacoes (RF-08)
' Finalidade: Macro de implantação: a mesma sincronização, mostrando quantos
'             registros foram incluídos ou o motivo da falha.
' ==============================================================================
Public Sub Setup_SincronizarCatalogoPrecificacoes()
    Dim n As Long
    Dim erro As String

    n = SincronizarCom(erro)
    If Len(erro) > 0 Then
        Mostrar "N" & ChrW(227) & "o foi poss" & ChrW(237) & "vel sincronizar o cat" & ChrW(225) & "logo de precifica" & _
                ChrW(231) & ChrW(245) & "es:" & vbCrLf & vbCrLf & erro, vbExclamation
    Else
        Mostrar CStr(n) & " registro(s) inclu" & ChrW(237) & "do(s) no cat" & ChrW(225) & "logo de precifica" & _
                ChrW(231) & ChrW(245) & "es.", vbInformation
    End If
End Sub

' ==============================================================================
' Procedimento: Setup_CriarBaseTabelasPrecos (Output Contract 02, Provisionamento)
' Finalidade: Macro de implantação, rodada uma única vez: criar a base
'             Cerulean_DB_TabelasPrecos.xlsx (aba Precificacoes_Salvas, 21 colunas
'             de texto) no caminho de Config_ResolveDatabaseFile. Base que já
'             existe não é alterada. As rotinas de salvamento nunca criam a base.
'             Pede confirmação, mostrando o caminho, antes de criar no servidor.
' ==============================================================================
Public Sub Setup_CriarBaseTabelasPrecos()
    Dim base As String
    Dim resposta As VbMsgBoxResult
    Dim errDesc As String

    On Error GoTo Falha
    base = CaminhoBase()
    If ArquivoExiste(base) Then
        Mostrar "A base do cat" & ChrW(225) & "logo j" & ChrW(225) & " existe e n" & ChrW(227) & "o foi alterada:" & vbCrLf & base, vbInformation
        Exit Sub
    End If

    If m_Ambiente Is Nothing Then
        resposta = MsgBox("Criar a base do cat" & ChrW(225) & "logo de precifica" & ChrW(231) & ChrW(245) & "es em:" & vbCrLf & vbCrLf & _
                          base & vbCrLf & vbCrLf & "Isto s" & ChrW(243) & " precisa ser feito uma vez.", vbYesNo + vbQuestion)
        If resposta <> vbYes Then Exit Sub
    End If

    Catalogo_CriarBase base
    Mostrar "Base do cat" & ChrW(225) & "logo criada:" & vbCrLf & base, vbInformation
    Exit Sub

Falha:
    errDesc = Err.Description
    Err.Clear
    Mostrar "N" & ChrW(227) & "o foi poss" & ChrW(237) & "vel criar a base do cat" & ChrW(225) & "logo:" & vbCrLf & vbCrLf & errDesc, vbCritical
End Sub

' ==============================================================================
' Ganchos de teste (uso exclusivo de tst_PriceTable_AdapterTests)
' ==============================================================================

' Liga o modo de teste e redireciona o que o adapter lê do Excel. Chaves do
' dicionário (todas opcionais; chave ausente = comportamento normal):
'   pasta        : no lugar de ThisWorkbook.Path
'   demonstrativo: no lugar de ThisWorkbook.Name
'   base         : no lugar de Config_ResolveDatabaseFile(DB_FILE_TABELAS_PRECOS)
'   regime       : no lugar de Application.Run "Pricing_RegimeAtual"
'   vigencia     : no lugar de cfg_DataVigencia (Date, serial ou texto)
'   municipio    : no lugar de cfg_MunicipioIBGE
'   colunas2027  : Array(CBS, IBS, Preço Sem CBS/IBS Caixa, Preço Sem CBS/IBS Unitário)
' tabela: ListObject sintético no lugar da CfPcfic. Ambiente = Nothing desliga
' tudo e volta ao normal.
Public Sub PriceTable_PersistenciaAmbienteTeste(ByVal ambiente As Object, Optional ByVal tabela As Object)
    Set m_Ambiente = ambiente
    If m_Ambiente Is Nothing Then Set tabela = Nothing
    Set m_TabelaTeste = tabela
    m_UltimaMensagem = vbNullString
    m_Tentativas = 0
End Sub

' Última mensagem que iria ao MsgBox (RF-07 e macros Setup_*).
Public Function PriceTable_PersistenciaMensagem() As String
    PriceTable_PersistenciaMensagem = m_UltimaMensagem
End Function

' Tentativas feitas na última gravação no catálogo (0 a 3).
Public Function PriceTable_PersistenciaTentativas() As Long
    PriceTable_PersistenciaTentativas = m_Tentativas
End Function

' ==============================================================================
' LEITURA DA PRECIFICAÇÃO EM TELA (Input Contract 01)
' ==============================================================================

' ==============================================================================
' Função Privada: LerPrecificacaoEmTela
' Finalidade: Leitura única de CfPcfic.DataBodyRange.Value2 e projeção, nas
'             posições do Integration Contract 03, das linhas com Código
'             preenchido. Colunas localizadas pelo nome (Col_*), no layout do
'             regime (RF-04B). Preços com Round(x, 2); vazio ou não numérico
'             vira Empty, nunca 0. Linhas sem Código são ignoradas.
' Retorno: quantidade de linhas em outLinhas (Variant(1 To n ou mais, 1 To 14)).
' Erros: 1101 (sem a tabela, sem linhas ou sem linha com código) e 1102 (coluna
'        obrigatória não encontrada, informando a coluna).
'        Código de Barras é opcional (como em mod_PricingSchema): ausente, o
'        campo sai vazio.
' ==============================================================================
Private Function LerPrecificacaoEmTela(ByRef outLinhas As Variant) As Long
    Dim lo As Object
    Dim layout As Long
    Dim cols2027 As Variant
    Dim idx(1 To QTD_POSICOES) As Long
    Dim nomeCol As String
    Dim pos As Long
    Dim valores As Variant
    Dim saida() As Variant
    Dim nLin As Long
    Dim r As Long
    Dim n As Long
    Dim codigo As String
    Dim unica(1 To 1, 1 To 1) As Variant

    Set lo = TabelaDePrecificacao()
    If lo Is Nothing Then Err.Raise ERR_SEM_PRODUTOS, FONTE, MsgSemProdutos()
    If lo.DataBodyRange Is Nothing Then Err.Raise ERR_SEM_PRODUTOS, FONTE, MsgSemProdutos()

    layout = LayoutDoRegime(RegimeAtualSeguro())
    If layout = 2 Then cols2027 = Colunas2027()

    For pos = 1 To QTD_POSICOES
        nomeCol = NomeDaColunaTela(pos, layout, cols2027)
        If Len(nomeCol) > 0 Then
            idx(pos) = IndiceDaColuna(lo, nomeCol)
            If idx(pos) = 0 And pos <> POS_BARRAS Then Err.Raise ERR_COLUNA, FONTE, MsgColuna(nomeCol)
        End If
    Next pos

    valores = lo.DataBodyRange.Value2
    If Not IsArray(valores) Then
        unica(1, 1) = valores
        valores = unica
    End If
    nLin = UBound(valores, 1) - LBound(valores, 1) + 1

    ReDim saida(1 To nLin, 1 To QTD_POSICOES)
    For r = 1 To nLin
        codigo = Trim$(TextoDaCelula(Celula(valores, r, idx(POS_CODIGO))))
        If Len(codigo) > 0 Then
            n = n + 1
            saida(n, POS_CODIGO) = codigo
            saida(n, POS_DESCRICAO) = Trim$(TextoDaCelula(Celula(valores, r, idx(POS_DESCRICAO))))
            saida(n, POS_GRUPO) = Trim$(TextoDaCelula(Celula(valores, r, idx(POS_GRUPO))))
            saida(n, POS_QTD) = NumeroOuVazio(Celula(valores, r, idx(POS_QTD)))
            saida(n, POS_PESO) = NumeroOuVazio(Celula(valores, r, idx(POS_PESO)))
            If idx(POS_BARRAS) > 0 Then saida(n, POS_BARRAS) = Trim$(TextoDaCelula(Celula(valores, r, idx(POS_BARRAS))))
            saida(n, POS_ICMS_ST) = NumeroOuVazio(Celula(valores, r, idx(POS_ICMS_ST)))
            saida(n, POS_PRECO_1) = PrecoOuVazio(Celula(valores, r, idx(POS_PRECO_1)))
            saida(n, POS_PRECO_2) = PrecoOuVazio(Celula(valores, r, idx(POS_PRECO_2)))
            saida(n, POS_FINAL_CAIXA) = PrecoOuVazio(Celula(valores, r, idx(POS_FINAL_CAIXA)))
            saida(n, POS_FINAL_UNIT) = PrecoOuVazio(Celula(valores, r, idx(POS_FINAL_UNIT)))
            If layout = 2 Then
                saida(n, POS_CBS) = NumeroOuVazio(Celula(valores, r, idx(POS_CBS)))
                saida(n, POS_IBS) = NumeroOuVazio(Celula(valores, r, idx(POS_IBS)))
            Else
                saida(n, POS_IPI) = NumeroOuVazio(Celula(valores, r, idx(POS_IPI)))
            End If
        End If
    Next r

    If n = 0 Then Err.Raise ERR_SEM_PRODUTOS, FONTE, MsgSemProdutos()
    outLinhas = saida
    LerPrecificacaoEmTela = n
End Function

' CfPcfic (localizada pelo nome em qualquer aba, sem depender do codinome) ou a
' tabela sintética do teste; Nothing se não existir.
Private Function TabelaDePrecificacao() As Object
    Dim estado As clsListState

    If Not m_TabelaTeste Is Nothing Then
        Set TabelaDePrecificacao = m_TabelaTeste
        Exit Function
    End If
    Set estado = New clsListState
    If estado.Init() Then Set TabelaDePrecificacao = estado.Tabela
End Function

' Nome da coluna da CfPcfic que alimenta a posição do Integration Contract 03 no
' layout dado; "" para a posição que o layout não tem. As colunas de 2027 vêm de
' cols2027 = Array(CBS, IBS, Preço Sem CBS/IBS Caixa, Preço Sem CBS/IBS Unitário).
Private Function NomeDaColunaTela(ByVal pos As Long, ByVal layout As Long, ByVal cols2027 As Variant) As String
    Select Case pos
        Case POS_CODIGO:        NomeDaColunaTela = Col_Codigo()
        Case POS_DESCRICAO:     NomeDaColunaTela = Col_Descricao()
        Case POS_GRUPO:         NomeDaColunaTela = Col_Grupo()
        Case POS_QTD:           NomeDaColunaTela = Col_QtdPadrao()
        Case POS_PESO:          NomeDaColunaTela = Col_PesoKg()
        Case POS_BARRAS:        NomeDaColunaTela = Col_CodigoBarras()
        Case POS_ICMS_ST:       NomeDaColunaTela = Col_ICMSST()
        Case POS_FINAL_CAIXA:   NomeDaColunaTela = Col_PrecoFinalCaixa()
        Case POS_FINAL_UNIT:    NomeDaColunaTela = Col_PrecoFinalUnitario()
        Case POS_IPI
            If layout = 1 Then NomeDaColunaTela = Col_IPI()
        Case POS_PRECO_1
            If layout = 2 Then NomeDaColunaTela = CStr(cols2027(2)) Else NomeDaColunaTela = Col_PrecoBaseCaixa()
        Case POS_PRECO_2
            If layout = 2 Then NomeDaColunaTela = CStr(cols2027(3)) Else NomeDaColunaTela = Col_PrecoBaseUnitario()
        Case POS_CBS
            If layout = 2 Then NomeDaColunaTela = CStr(cols2027(0))
        Case POS_IBS
            If layout = 2 Then NomeDaColunaTela = CStr(cols2027(1))
    End Select
End Function

' Nomes das 4 colunas de 2027 (Col_CBS, Col_IBS, Col_PrecoSemIBSCBSCaixa e
' Col_PrecoSemIBSCBSUnitario, spec-015), chamadas por Application.Run. 1102 se
' alguma função não existir: o arquivo não é um demonstrativo de 2027 completo.
Private Function Colunas2027() As Variant
    Dim nomes(0 To 3) As String
    Dim funcoes As Variant
    Dim i As Long

    If TemOverride("colunas2027") Then
        Colunas2027 = m_Ambiente("colunas2027")
        Exit Function
    End If

    funcoes = Array("Col_CBS", "Col_IBS", "Col_PrecoSemIBSCBSCaixa", "Col_PrecoSemIBSCBSUnitario")
    For i = 0 To 3
        nomes(i) = NomeDeSchemaPorRun(CStr(funcoes(i)))
        If Len(nomes(i)) = 0 Then Err.Raise ERR_COLUNA, FONTE, MsgColuna2027(CStr(funcoes(i)))
    Next i
    Colunas2027 = nomes
End Function

' Resultado de uma função de schema chamada por Application.Run; "" se ela não existir.
Private Function NomeDeSchemaPorRun(ByVal funcao As String) As String
    Dim v As Variant

    On Error Resume Next
    v = Application.Run(Qualificado(funcao))
    If Err.Number <> 0 Then
        Err.Clear
        Exit Function
    End If
    On Error GoTo 0
    NomeDeSchemaPorRun = Trim$(PriceTable_TextoInvariante(v))
End Function

' Posição (1 a n) da coluna na tabela; 0 se não existir. Sem diferenciar maiúsculas.
Private Function IndiceDaColuna(ByVal lo As Object, ByVal nomeColuna As String) As Long
    Dim i As Long
    Dim alvo As String

    alvo = Trim$(nomeColuna)
    For i = 1 To lo.ListColumns.Count
        If StrComp(Trim$(CStr(lo.ListColumns(i).Name)), alvo, vbTextCompare) = 0 Then
            IndiceDaColuna = i
            Exit Function
        End If
    Next i
End Function

' Valor da matriz de .Value2; Empty para a coluna ausente (índice 0).
Private Function Celula(ByRef valores As Variant, ByVal linha As Long, ByVal coluna As Long) As Variant
    If coluna < 1 Then Exit Function
    Celula = valores(LBound(valores, 1) + linha - 1, LBound(valores, 2) + coluna - 1)
End Function

' Texto sem depender da região (número invariante, erro de célula vira "").
Private Function TextoDaCelula(ByVal v As Variant) As String
    TextoDaCelula = PriceTable_TextoInvariante(v)
End Function

' Número de verdade (Double, Long...) ou Empty. Texto, erro de célula e vazio viram
' Empty: nunca 0.
Private Function NumeroOuVazio(ByVal v As Variant) As Variant
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Or IsArray(v) Or IsObject(v) Then Exit Function
    Select Case VarType(v)
        Case vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDecimal, vbByte
            NumeroOuVazio = CDbl(v)
    End Select
End Function

' Preço com Round(x, 2), ou Empty.
Private Function PrecoOuVazio(ByVal v As Variant) As Variant
    Dim n As Variant

    n = NumeroOuVazio(v)
    If Not IsEmpty(n) Then PrecoOuVazio = Round(CDbl(n), 2)
End Function

' ==============================================================================
' METADADOS (pipeline 3.1, passo 5)
' ==============================================================================

' ==============================================================================
' Função Privada: MontarMetadados
' Finalidade: Dictionary (vbTextCompare) com os metadados do instantâneo, sem o
'             "#". #registros e #checksum_preco_final_caixa saem da mesma função
'             do serializador (PriceTable_ChecksumPrecoFinalCaixa), para o
'             catálogo gravar o que está no arquivo. #salvo_em usa o mesmo
'             momento do nome do arquivo.
' ==============================================================================
Private Function MontarMetadados(ByVal nome As String, ByVal numero As String, ByVal tipoFrete As String, _
                                 ByVal cotacaoDolar As Double, ByVal momento As Date, _
                                 ByRef linhas As Variant, ByVal qtd As Long) As Object
    Dim meta As Object
    Dim regime As String
    Dim uf As String
    Dim estadoUf As String
    Dim deriv As Object

    Set meta = CreateObject("Scripting.Dictionary")
    meta.CompareMode = vbTextCompare

    regime = RegimeAtualSeguro()
    If LayoutDoRegime(regime) = 2 Then meta("versao") = CSV_VERSAO_2027 Else meta("versao") = CSV_VERSAO
    meta("nome_tabela") = nome
    meta("numero_tabela") = numero
    meta("tipo_frete") = tipoFrete
    meta("salvo_em") = PriceTable_TextoInvariante(momento)
    meta("usuario") = UsuarioAtual()
    If PriceTable_RegiaoDoNumero(numero, uf, estadoUf) Then
        meta("uf_tabela") = uf
        meta("estado_tabela") = estadoUf
    Else
        meta("uf_tabela") = vbNullString
        meta("estado_tabela") = vbNullString
    End If
    meta("demonstrativo") = NomeDemonstrativo()
    Set deriv = PriceTable_DerivarIdentificacao(CaminhoDoDemonstrativo(), Sep())
    meta("revisao") = CStr(deriv("revisao"))
    meta("uf_destino") = UfDestino()
    meta("pacote_custos") = PacoteAtivo()
    If PriceTable_EhExportacao(numero) Then
        meta("cotacao_dolar") = PriceTable_TextoInvariante(cotacaoDolar)
    Else
        meta("cotacao_dolar") = vbNullString
    End If
    meta("regime") = regime
    meta("data_vigencia") = DataVigenciaSegura()
    meta("municipio_ibge") = MunicipioIbgeSeguro()
    meta("registros") = CStr(qtd)
    meta("checksum_preco_final_caixa") = PriceTable_TextoInvariante(PriceTable_ChecksumPrecoFinalCaixa(linhas, qtd))
    Set MontarMetadados = meta
End Function

' 2 para o regime RTC_2027 (layout da versão 2, RF-04B); 1 para vazio,
' LEGADO_PIS_COFINS ou qualquer outro valor.
Private Function LayoutDoRegime(ByVal regime As String) As Long
    If StrComp(Trim$(regime), REGIME_2027, vbTextCompare) = 0 Then LayoutDoRegime = 2 Else LayoutDoRegime = 1
End Function

' ==============================================================================
' Função Privada: RegimeAtualSeguro
' Finalidade: Application.Run "Pricing_RegimeAtual" (spec-015, RF-15) em
'             tratamento de erro isolado. No demonstrativo de 2026, que não tem a
'             macro, devolve "".
' ==============================================================================
Private Function RegimeAtualSeguro() As String
    If TemOverride("regime") Then
        RegimeAtualSeguro = Trim$(CStr(m_Ambiente("regime")))
        Exit Function
    End If
    RegimeAtualSeguro = NomeDeSchemaPorRun(MACRO_REGIME)
End Function

' ==============================================================================
' Função Privada: DataVigenciaSegura
' Finalidade: cfg_DataVigencia no formato yyyy-mm-dd, sem depender da região;
'             "" se o nome não existir, estiver vazio ou não for uma data.
' ==============================================================================
Private Function DataVigenciaSegura() As String
    Dim v As Variant
    Dim d As Date
    Dim s As String

    If TemOverride("vigencia") Then v = m_Ambiente("vigencia") Else v = ValorDoNome(NOME_VIGENCIA)

    If IsEmpty(v) Or IsNull(v) Or IsError(v) Or IsArray(v) Or IsObject(v) Then Exit Function
    Select Case VarType(v)
        Case vbDate
            d = CDate(v)
        Case vbInteger, vbLong, vbSingle, vbDouble, vbCurrency
            If CDbl(v) < 1 Then Exit Function              ' serial do Excel
            d = CDate(CDbl(v))
        Case vbString
            s = Trim$(CStr(v))
            If Len(s) = 0 Then Exit Function
            If Len(s) >= 10 Then
                If Not PriceTable_LerMomentoInvariante(Left$(s, 10) & " 00:00:00", d) Then d = 0
            End If
            If CDbl(d) = 0 Then
                If Not IsDate(s) Then Exit Function
                d = CDate(s)
            End If
        Case Else
            Exit Function
    End Select
    DataVigenciaSegura = Left$(PriceTable_TextoInvariante(d), 10)
End Function

' cfg_MunicipioIBGE (7 dígitos) como texto; "" se vazio ou inexistente.
Private Function MunicipioIbgeSeguro() As String
    Dim v As Variant

    If TemOverride("municipio") Then v = m_Ambiente("municipio") Else v = ValorDoNome(NOME_MUNICIPIO)
    If IsEmpty(v) Or IsNull(v) Or IsError(v) Or IsArray(v) Or IsObject(v) Then Exit Function
    MunicipioIbgeSeguro = Trim$(PriceTable_TextoInvariante(v))
End Function

' Valor (.Value2) do que o nome definido aponta, ou Empty se o nome não existir.
' Nome de célula é lido pela célula; nome de constante, pela avaliação.
Private Function ValorDoNome(ByVal nome As String) As Variant
    Dim nm As Name
    Dim v As Variant

    On Error Resume Next
    Set nm = ThisWorkbook.Names(nome)
    If nm Is Nothing Then
        Err.Clear
        Exit Function
    End If
    v = nm.RefersToRange.Value2
    If Err.Number <> 0 Then
        Err.Clear
        v = Application.Evaluate(nm.RefersTo)
        If Err.Number <> 0 Then
            Err.Clear
            v = Empty
        End If
    End If
    If IsObject(v) Then v = Empty
    If IsArray(v) Then v = Empty
    On Error GoTo 0
    ValorDoNome = v
End Function

' Usuário do Windows ou, se vazio, o nome do usuário do Excel.
Private Function UsuarioAtual() As String
    Dim u As String

    u = Trim$(Environ$("USERNAME"))
    If Len(u) = 0 Then u = Trim$(Application.UserName)
    UsuarioAtual = u
End Function

' Estado de destino (AreaCartoes!E9); "" se a aba ou a célula não existir.
Private Function UfDestino() As String
    Dim v As Variant

    On Error Resume Next
    v = ThisWorkbook.Worksheets(ABA_PARAMETROS).Range(CELULA_UF).Value2
    On Error GoTo 0
    UfDestino = Trim$(Util_Texto(v))
End Function

Private Function PacoteAtivo() As String
    On Error Resume Next
    PacoteAtivo = Trim$(ObterPacoteCustosAtivo())
    On Error GoTo 0
End Function

' ==============================================================================
' CATÁLOGO
' ==============================================================================

' ==============================================================================
' Função Privada: RegistrarNoCatalogo
' Finalidade: Gravar o registro no catálogo central, até 3 tentativas com 1
'             segundo entre elas (RF-07). A conexão é fechada em cada tentativa.
' Retorno: True se gravou (ou se o registro já existia); False depois da 3ª falha
'          (base ausente, bloqueada ou inacessível). O .csv já está salvo e fica
'          pendente para a sincronização (RF-08).
' ==============================================================================
Private Function RegistrarNoCatalogo(ByVal meta As Object, ByVal caminhoCsv As String) As Boolean
    Dim tentativa As Long

    m_Tentativas = 0
    For tentativa = 1 To TENTATIVAS_CATALOGO
        m_Tentativas = tentativa
        If TentarInserir(meta, caminhoCsv) Then
            RegistrarNoCatalogo = True
            Exit Function
        End If
        If tentativa < TENTATIVAS_CATALOGO Then Application.Wait Now + TimeSerial(0, 0, 1)
    Next tentativa
End Function

' Uma tentativa: abre a conexão de escrita, inclui (se ainda não existir) e fecha.
' A base nunca é criada aqui: arquivo ausente conta como falha.
Private Function TentarInserir(ByVal meta As Object, ByVal caminhoCsv As String) As Boolean
    Dim conn As Object
    Dim base As String

    On Error GoTo Falha
    base = CaminhoBase()
    If Not ArquivoExiste(base) Then Err.Raise ERR_ADO_ARQUIVO_AUSENTE, FONTE, MsgBaseAusente(base)
    Set conn = Ado_AbrirConexaoExcelEscrita(base)
    Catalogo_Inserir conn, meta, PastaDemonstrativo(), PastaCsv(), caminhoCsv
    Ado_FecharConexao conn
    TentarInserir = True
    Exit Function

Falha:
    Ado_FecharConexao conn
    TentarInserir = False
    Err.Clear
End Function

' Sincronização com o motivo da falha. Nunca dispara erro: devolve 0 e preenche
' outErro (vazio quando deu certo).
Private Function SincronizarCom(ByRef outErro As String) As Long
    Dim pasta As String

    outErro = vbNullString
    On Error GoTo Falha
    pasta = PastaDemonstrativo()
    If PastaInvalida(pasta) Then
        outErro = MsgPastaInvalida()
        Exit Function
    End If
    SincronizarCom = Catalogo_RegistrarPendentes(CaminhoBase(), pasta, PastaCsv(), Sep())
    Exit Function

Falha:
    outErro = Err.Description
    SincronizarCom = 0
    Err.Clear
End Function

' Registros do catálogo para a pasta; Dictionary vazio se a base estiver
' indisponível ou der qualquer erro (RF-10: a listagem segue pela varredura).
Private Function CatalogoDaPasta(ByVal pastaDoCsv As String) As Object
    Dim d As Object

    On Error Resume Next
    Set d = Catalogo_ConsultarPorPasta(CaminhoBase(), pastaDoCsv)
    If Err.Number <> 0 Then Set d = Nothing
    Err.Clear
    On Error GoTo 0

    If d Is Nothing Then
        Set d = CreateObject("Scripting.Dictionary")
        d.CompareMode = vbTextCompare
    End If
    Set CatalogoDaPasta = d
End Function

' Revisão (#revisao) do bloco de metadados; "" se o arquivo não puder ser lido.
Private Function RevisaoDoArquivo(ByVal caminho As String) As String
    Dim meta As Object

    On Error Resume Next
    Set meta = PriceTable_LerMetadados(caminho)
    If Err.Number = 0 Then RevisaoDoArquivo = Trim$(CStr(meta("revisao")))
    Err.Clear
    On Error GoTo 0
End Function

' ==============================================================================
' AMBIENTE (pasta, demonstrativo, base) e GANCHOS
' ==============================================================================

Private Function TemOverride(ByVal chave As String) As Boolean
    If m_Ambiente Is Nothing Then Exit Function
    TemOverride = m_Ambiente.Exists(chave)
End Function

Private Function Sep() As String
    Sep = Application.PathSeparator
End Function

' ThisWorkbook.Path (pasta da tabela, onde fica a .csv).
Private Function PastaDemonstrativo() As String
    If TemOverride("pasta") Then
        PastaDemonstrativo = CStr(m_Ambiente("pasta"))
    Else
        PastaDemonstrativo = ThisWorkbook.Path
    End If
End Function

' ThisWorkbook.Name.
Private Function NomeDemonstrativo() As String
    If TemOverride("demonstrativo") Then
        NomeDemonstrativo = CStr(m_Ambiente("demonstrativo"))
    Else
        NomeDemonstrativo = ThisWorkbook.Name
    End If
End Function

' ThisWorkbook.FullName (a revisão sai do nome do arquivo).
Private Function CaminhoDoDemonstrativo() As String
    If TemOverride("pasta") Or TemOverride("demonstrativo") Then
        CaminhoDoDemonstrativo = PastaDemonstrativo() & Sep() & NomeDemonstrativo()
    Else
        CaminhoDoDemonstrativo = ThisWorkbook.FullName
    End If
End Function

' ThisWorkbook.Path & PathSeparator & ".csv" (RF-02), sem separador duplo quando
' o demonstrativo está na raiz da unidade.
Private Function PastaCsv() As String
    Dim p As String

    p = PastaDemonstrativo()
    If Len(p) > 0 Then
        If Right$(p, 1) = Sep() Then p = Left$(p, Len(p) - 1)
    End If
    PastaCsv = p & Sep() & CSV_PASTA
End Function

' Config_ResolveDatabaseFile(DB_FILE_TABELAS_PRECOS) (Input Contract 03).
Private Function CaminhoBase() As String
    If TemOverride("base") Then
        CaminhoBase = CStr(m_Ambiente("base"))
    Else
        CaminhoBase = Config_ResolveDatabaseFile(DB_FILE_TABELAS_PRECOS)
    End If
End Function

' Demonstrativo nunca salvo ou em endereço http (SharePoint, OneDrive web).
Private Function PastaInvalida(ByVal pasta As String) As Boolean
    PastaInvalida = (Len(pasta) = 0 Or LCase$(Left$(pasta, 4)) = "http")
End Function

Private Sub ExigirPastaLocal()
    If PastaInvalida(PastaDemonstrativo()) Then Err.Raise ERR_PASTA_INVALIDA, FONTE, MsgPastaInvalida()
End Sub

' Pasta existe (GetAttr não mexe no estado de uma varredura com Dir).
Private Function PastaExiste(ByVal caminho As String) As Boolean
    Dim atrib As Long

    On Error Resume Next
    atrib = GetAttr(caminho)
    If Err.Number = 0 Then PastaExiste = ((atrib And vbDirectory) <> 0)
    Err.Clear
End Function

' Arquivo (não pasta) existe.
Private Function ArquivoExiste(ByVal caminho As String) As Boolean
    Dim atrib As Long

    If Len(caminho) = 0 Then Exit Function
    On Error Resume Next
    atrib = GetAttr(caminho)
    If Err.Number = 0 Then ArquivoExiste = ((atrib And vbDirectory) = 0)
    Err.Clear
End Function

' Application.Run qualificado pelo nome deste arquivo: nunca roda a macro de
' outro demonstrativo aberto ao mesmo tempo.
Private Function Qualificado(ByVal macro As String) As String
    Qualificado = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!" & macro
End Function

' ------------------------------------------------------------------------------
' Estado do Excel e mensagens
' ------------------------------------------------------------------------------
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

' MsgBox, ou só o registro da mensagem no modo de teste.
Private Sub Mostrar(ByVal texto As String, ByVal estilo As VbMsgBoxStyle)
    m_UltimaMensagem = texto
    If m_Ambiente Is Nothing Then MsgBox texto, estilo
End Sub

Private Function MsgSemProdutos() As String
    MsgSemProdutos = "N" & ChrW(227) & "o h" & ChrW(225) & " produtos precificados para salvar."
End Function

Private Function MsgColuna(ByVal nomeColuna As String) As String
    MsgColuna = "Coluna obrigat" & ChrW(243) & "ria n" & ChrW(227) & "o encontrada na tabela de precifica" & ChrW(231) & ChrW(227) & _
                "o (CfPcfic): " & nomeColuna & "."
End Function

Private Function MsgColuna2027(ByVal funcao As String) As String
    MsgColuna2027 = "Coluna obrigat" & ChrW(243) & "ria n" & ChrW(227) & "o encontrada: a fun" & ChrW(231) & ChrW(227) & "o " & funcao & _
                    " do demonstrativo de 2027 n" & ChrW(227) & "o existe neste arquivo."
End Function

Private Function MsgPastaInvalida() As String
    MsgPastaInvalida = "Salve o demonstrativo em uma pasta local ou de rede antes de salvar a precifica" & ChrW(231) & ChrW(227) & "o."
End Function

Private Function MsgIdentificacao() As String
    MsgIdentificacao = "Informe o nome e o n" & ChrW(250) & "mero da tabela e o tipo de frete (CIF ou FOB) para salvar a precifica" & _
                       ChrW(231) & ChrW(227) & "o."
End Function

Private Function MsgCotacao() As String
    MsgCotacao = "Informe a cota" & ChrW(231) & ChrW(227) & "o do d" & ChrW(243) & "lar para salvar uma tabela de exporta" & ChrW(231) & ChrW(227) & "o."
End Function

Private Function MsgBaseAusente(ByVal base As String) As String
    MsgBaseAusente = "Cat" & ChrW(225) & "logo de precifica" & ChrW(231) & ChrW(245) & "es n" & ChrW(227) & "o encontrado: " & base
End Function

' Aviso do RF-07.
Private Function MsgCatalogoPendente() As String
    MsgCatalogoPendente = "A precifica" & ChrW(231) & ChrW(227) & "o foi salva, mas n" & ChrW(227) & "o foi registrada no cat" & ChrW(225) & _
                          "logo central. Ela ser" & ChrW(225) & " registrada na pr" & ChrW(243) & "xima sincroniza" & ChrW(231) & ChrW(227) & "o."
End Function
