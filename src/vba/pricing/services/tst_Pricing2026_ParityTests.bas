Attribute VB_Name = "tst_Pricing2026_ParityTests"
' ==============================================================================
' Módulo de Testes: tst_Pricing2026_ParityTests        [spec-015, Step 1]
' Finalidade: Critério 14 da spec-015 (paridade do arquivo de 2026). Roda o
'             motor de 2026 (MotorPrecificacaoMultidirecional, sem nenhuma
'             alteração) sobre entradas fixas e:
'               - se tests\fixtures\paridade_2026.csv NÃO existe, grava o
'                 congelamento (Step 1; o arquivo é versionado uma única vez,
'                 e só é gravado se todas as conferências passarem);
'               - se existe, compara cada valor com o congelado (diferença
'                 menor que 1E-12; relativa para valores acima de 1) e nunca
'                 reescreve o arquivo. Para congelar de novo, apague-o.
'   Entradas fixas (nada vem da base de produção nem das tabelas do arquivo):
'     - bases sintéticas mock_Cerulean_DB_Impostos_2026.xlsx (com calc_*) e
'       mock_Cerulean_DB_Impostos_2026_sem_calc.xlsx (sem calc_*), geradas por
'       tests/fixtures/gen_mock_impostos_2026.py. O motor as encontra porque o
'       teste copia a base da vez para o 1º caminho que Config_ResolveDatabaseFile
'       procura (<pasta do arquivo>\src\sheets\Cerulean_DB\database\), com um
'       arquivo-marca ao lado. A cópia, a marca e as pastas criadas são apagadas
'       no fim; se lá já houver uma base que não é do teste, o teste não roda.
'     - CfPcfic, CfOperações e CfExcecoesImpostos sintéticas, numa aba
'       tmp_par2026_1. As tabelas verdadeiras ficam renomeadas (tstpar_<nome>)
'       durante o teste e voltam ao nome original no fim.
'     - UF escrita em AreaCartoes!E9 (sigla), restaurada no fim.
'   Cenários, nesta ordem (50 SKUs x 8 operações = 400 linhas por execução):
'     A = base com calc_*, MG, os 5 modos;
'     C = base com calc_*, "sp" (minúsculas), margem;
'     B = base sem calc_* + CfExcecoesImpostos local, MG, margem (tem de dar
'         exatamente o mesmo que o A: confere as duas fontes de exceção).
'   As exceções da tabela local (FlagsDoSku) repetem as do gerador da base.
' Dependências: mod_Multidirectional_Engine, mod_ImpostoRepository, mod_Config,
'   mod_PricingSchema, clsListState e tst_RunAll (TstLog, TstFalhar,
'   TstCaminhoFixture). Exige o Excel do Windows (provedor ACE).
' Execução: Janela Imediata (Ctrl+G) > RunPricing2026ParityTests
' Encoding: strings funcionais em ASCII; acentos via ChrW (encoding-rules).
' ==============================================================================

Option Explicit

Private Const ARQ_PARIDADE As String = "paridade_2026.csv"
Private Const ARQ_BASE_CALC As String = "mock_Cerulean_DB_Impostos_2026.xlsx"
Private Const ARQ_BASE_SEM_CALC As String = "mock_Cerulean_DB_Impostos_2026_sem_calc.xlsx"
Private Const ARQ_MARCA As String = "paridade_2026.marca"
Private Const PREFIXO_ABA As String = "tmp_par2026_"
Private Const PREFIXO_TABELA As String = "tstpar_"
Private Const CABECALHO_VERSAO As String = "#paridade_2026;v1"
Private Const N_SKUS As Long = 50
Private Const N_OPS As Long = 8
Private Const N_CAMPOS As Long = 24
Private Const SKUS_NA_BASE As Long = 47          ' 26001 a 26047 estão nas duas abas
Private Const TOLERANCIA As Double = 0.000000000001
Private Const TOL_CONFERENCIA As Double = 0.000000001
Private Const MAX_DIFERENCAS As Long = 20

' Colunas da CfPcfic sintética (ordem fixa)
Private Const C_COD As Long = 1
Private Const C_QTD As Long = 2
Private Const C_CUSTO As Long = 3
Private Const C_FRETE As Long = 4
Private Const C_ACORDO As Long = 5
Private Const C_COMISSAO As Long = 6
Private Const C_OUTROS As Long = 7
Private Const C_OPERACAO As Long = 8
Private Const C_ICMS As Long = 9
Private Const C_MARGEM As Long = 15
Private Const C_PFC As Long = 16
Private Const C_PFU As Long = 17
Private Const C_PBC As Long = 18
Private Const C_PBU As Long = 19
Private Const N_COLS As Long = 19

' Campos de cada linha do congelamento (base 0); os de saída vêm das colunas 9 a 19
Private Const F_CENARIO As Long = 0
Private Const F_UF As Long = 1
Private Const F_MODO As Long = 2
Private Const F_COD As Long = 3
Private Const F_QTD As Long = 4
Private Const F_OPERACAO As Long = 10
Private Const F_FATOR As Long = 11
Private Const F_ANCORA As Long = 12
Private Const F_ICMS As Long = 13
Private Const F_PC As Long = 14
Private Const F_IPI As Long = 15
Private Const F_ST As Long = 16
Private Const F_IPIF As Long = 17
Private Const F_STF As Long = 18
Private Const F_MARGEM As Long = 19
Private Const F_PFC As Long = 20
Private Const F_PFU As Long = 21
Private Const F_PBC As Long = 22
Private Const F_PBU As Long = 23

Private m_Total As Long
Private m_Passou As Long
Private m_Falhou As Long

Private m_Sep As String
Private m_Recs() As Variant          ' linhas calculadas (cada uma: Array de N_CAMPOS)
Private m_NRecs As Long
Private m_Indice As Object           ' "cenario|modo|k|j" -> posição em m_Recs

Private m_PastasCriadas As Collection
Private m_ArqBase As String          ' onde a base sintética é posta para o motor
Private m_ArqMarca As String
Private m_OrigemPosta As String      ' base sintética que está no lugar agora
Private m_Renomeadas As Collection   ' nomes originais das tabelas renomeadas
Private m_CelulaUF As Range
Private m_UFFormula As Variant
Private m_UFSalva As Boolean

Private m_SU As Boolean
Private m_EV As Boolean
Private m_Calc As Long
Private m_AbaAtiva As Object

' ------------------------------------------------------------------------------
' Auxiliares de asserção
' ------------------------------------------------------------------------------
Private Sub Zerar()
    m_Total = 0: m_Passou = 0: m_Falhou = 0
End Sub

Private Sub Verificar(ByVal condicao As Boolean, ByVal nomeTeste As String)
    m_Total = m_Total + 1
    If condicao Then
        m_Passou = m_Passou + 1
        TstLog " [PASS] " & nomeTeste
    Else
        m_Falhou = m_Falhou + 1
        TstLog "![FAIL] " & nomeTeste
    End If
End Sub

' Número (não vazio) a até TOL_CONFERENCIA do esperado.
Private Sub VerificarNum(ByVal obtido As Variant, ByVal esperado As Double, ByVal nomeTeste As String)
    Dim ok As Boolean

    If EhNumero(obtido) Then ok = (Abs(CDbl(obtido) - esperado) <= TOL_CONFERENCIA)
    m_Total = m_Total + 1
    If ok Then
        m_Passou = m_Passou + 1
        TstLog " [PASS] " & nomeTeste
    Else
        m_Falhou = m_Falhou + 1
        TstLog "![FAIL] " & nomeTeste & " | Esperado ~[" & Campo(esperado) & "] obtido: [" & Campo(obtido) & "]"
    End If
End Sub

Private Sub VerificarVazio(ByVal obtido As Variant, ByVal nomeTeste As String)
    m_Total = m_Total + 1
    If IsEmpty(obtido) Then
        m_Passou = m_Passou + 1
        TstLog " [PASS] " & nomeTeste
    Else
        m_Falhou = m_Falhou + 1
        TstLog "![FAIL] " & nomeTeste & " | Esperado vazio, obtido: [" & Campo(obtido) & "]"
    End If
End Sub

Private Sub Resumo(ByVal titulo As String)
    TstLog "=========================================================="
    TstLog titulo & ": " & m_Total & " asser" & ChrW(231) & ChrW(245) & "es | Aprovadas: " & m_Passou & " | Falhas: " & m_Falhou
    TstLog "=========================================================="
    If m_Falhou > 0 Then
        TstFalhar vbObjectError + 999, "tst_Pricing2026_ParityTests", _
                  "Uma ou mais assercoes da paridade do motor de 2026 (SPEC-015, Criterio 14) falharam."
    End If
End Sub

Private Sub Pular(ByVal descricao As String, ByVal motivo As String)
    TstLog " [SKIP] " & descricao & ": " & motivo
End Sub

' ==============================================================================
' Ponto de entrada
' ==============================================================================
Public Sub RunPricing2026ParityTests()
    Dim errNum As Long, errDesc As String
    Dim baseCalc As String, baseSemCalc As String
    Dim caminhoCsv As String
    Dim lo As ListObject
    Dim t0 As Double

    Zerar
    m_Sep = Application.PathSeparator
    m_NRecs = 0
    ReDim m_Recs(1 To N_SKUS * N_OPS * 7)
    Set m_Indice = CreateObject("Scripting.Dictionary")
    Set m_PastasCriadas = New Collection
    Set m_Renomeadas = New Collection
    m_ArqBase = vbNullString
    m_ArqMarca = vbNullString
    m_OrigemPosta = vbNullString
    m_UFSalva = False
    Set m_CelulaUF = Nothing
    TstLog "--- PARIDADE DO MOTOR DE 2026 (SPEC-015 / Crit" & ChrW(233) & "rio 14) ---"

    On Error GoTo Falha
    CapturarEstado
    LimparRestos

    baseCalc = TstCaminhoFixture(ARQ_BASE_CALC)
    baseSemCalc = TstCaminhoFixture(ARQ_BASE_SEM_CALC)
    If Len(baseCalc) = 0 Or Len(baseSemCalc) = 0 Then
        Pular "Crit" & ChrW(233) & "rio 14", "bases sint" & ChrW(233) & "ticas n" & ChrW(227) & "o encontradas " & _
              "(rode tests/fixtures/gen_mock_impostos_2026.py)"
        GoTo Fim
    End If
    If Len(ThisWorkbook.Path) = 0 Then
        Pular "Crit" & ChrW(233) & "rio 14", "o arquivo nunca foi salvo (sem pasta para a base sint" & ChrW(233) & "tica)"
        GoTo Fim
    End If
    If ThisWorkbook.ProtectStructure Then
        Pular "Crit" & ChrW(233) & "rio 14", "estrutura do arquivo protegida (n" & ChrW(227) & "o d" & ChrW(225) & " para criar a aba de teste)"
        GoTo Fim
    End If
    caminhoCsv = PastaDoArquivo(baseCalc) & m_Sep & ARQ_PARIDADE

    If Not PrepararBase() Then GoTo Fim
    If Not GuardarCelulaUF() Then GoTo Fim
    Set lo = PrepararTabelas()
    If lo Is Nothing Then GoTo Fim

    t0 = Timer
    If Not RodarCenario("A", "MG", baseCalc, True, lo, TodosOsModos()) Then GoTo Fim
    If Not RodarCenario("C", "sp", baseCalc, True, lo, Array(MODO_MARGEM_BRUTA)) Then GoTo Fim
    If Not RodarCenario("B", "MG", baseSemCalc, False, lo, Array(MODO_MARGEM_BRUTA)) Then GoTo Fim
    TstLog " [INFO] " & m_NRecs & " linhas calculadas pelo motor de 2026 em " & Format$(Timer - t0, "0.000") & " s"

    ConferirAmbiente
    ConferirCenarioB

    If ExisteArquivo(caminhoCsv) Then
        TstLog "--- Compara" & ChrW(231) & ChrW(227) & "o com o congelamento: " & caminhoCsv & " ---"
        CompararComCongelado caminhoCsv, False
    ElseIf m_Falhou = 0 Then
        Congelar caminhoCsv
    Else
        Verificar False, "Congelamento N" & ChrW(195) & "O gravado, porque h" & ChrW(225) & " falhas acima (" & caminhoCsv & ")"
    End If

Fim:
    On Error Resume Next
    RestaurarTudo
    On Error GoTo 0
    Resumo "EXECU" & ChrW(199) & ChrW(195) & "O CONCLU" & ChrW(205) & "DA (SPEC-015 / paridade do motor de 2026)"
    Exit Sub

Falha:
    errNum = Err.Number: errDesc = Err.Description
    Verificar False, "Erro inesperado no teste (" & errNum & "): " & errDesc
    Resume Fim
End Sub

' ==============================================================================
' Cenários: escreve as entradas, roda o motor e guarda o resultado
' ==============================================================================
Private Function RodarCenario(ByVal cenario As String, ByVal uf As String, ByVal origemBase As String, _
                              ByVal temCalcEsperado As Boolean, ByVal lo As ListObject, ByVal modos As Variant) As Boolean
    Dim rotulo As String
    Dim resolvido As String
    Dim dict As Object
    Dim temCalc As Boolean
    Dim modo As Variant
    Dim errNum As Long, errDesc As String

    rotulo = "Cen" & ChrW(225) & "rio " & cenario & " (" & uf & ")"

    ColocarBase origemBase
    Pricing_LimparCacheImpostos
    resolvido = Config_ResolveDatabaseFile(DB_FILE_IMPOSTOS)
    If StrComp(resolvido, m_ArqBase, vbTextCompare) <> 0 Then
        Verificar False, rotulo & ": o motor leria outra base (" & resolvido & ")"
        Exit Function
    End If

    m_CelulaUF.Value2 = uf
    If Pricing_ObterSiglaUF() <> UCase$(uf) Then
        Verificar False, rotulo & ": " & ABA_PARAMETROS & "!" & CELULA_UF & " n" & ChrW(227) & "o devolve a UF " & UCase$(uf)
        Exit Function
    End If

    ' Mesma leitura que o motor fará: se falhar aqui, o motor abriria uma MsgBox
    On Error Resume Next
    Set dict = Impostos_CarregarPorUF(m_ArqBase, UCase$(uf), temCalc)
    errNum = Err.Number: errDesc = Err.Description
    On Error GoTo 0
    If errNum <> 0 Then
        Verificar False, rotulo & ": leitura da base sint" & ChrW(233) & "tica falhou (" & errNum & "): " & errDesc
        Exit Function
    End If
    Verificar (dict.Count = SKUS_NA_BASE), rotulo & ": " & dict.Count & " SKUs lidos da base sint" & ChrW(233) & "tica (esperado " & SKUS_NA_BASE & ")"
    Verificar (temCalc = temCalcEsperado), rotulo & ": colunas calc_* na base = " & IIf(temCalc, "sim", "n" & ChrW(227) & "o")
    If dict.Count = 0 Or temCalc <> temCalcEsperado Then Exit Function

    For Each modo In modos
        EscreverEntradas lo, CStr(modo)
        Pricing_LimparCacheImpostos
        MotorPrecificacaoMultidirecional CStr(modo)
        GuardarResultados lo, cenario, uf, CStr(modo)
    Next modo
    TstLog " [INFO] " & rotulo & ": motor rodado em " & (UBound(modos) - LBound(modos) + 1) & " modo(s)"
    RodarCenario = True
End Function

Private Sub EscreverEntradas(ByVal lo As ListObject, ByVal modo As String)
    Dim arr() As Variant
    Dim k As Long, j As Long, r As Long
    Dim colAncora As Long

    colAncora = ColunaAncora(modo)
    ReDim arr(1 To N_SKUS * N_OPS, 1 To N_COLS)
    For k = 1 To N_SKUS
        For j = 1 To N_OPS
            r = (k - 1) * N_OPS + j
            arr(r, C_COD) = CDbl(CodigoDoSku(k))
            arr(r, C_QTD) = QtdDoSku(k)
            arr(r, C_CUSTO) = CustoDoSku(k)
            arr(r, C_FRETE) = 0.02 + (k Mod 4) * 0.005
            arr(r, C_ACORDO) = AcordoDoSku(k)
            arr(r, C_COMISSAO) = 0.03 + (k Mod 5) * 0.01
            If k Mod 7 = 0 Then arr(r, C_OUTROS) = 0.01
            arr(r, C_OPERACAO) = OperacaoDaLinha(k, j)
            arr(r, colAncora) = AncoraDoSku(modo, k)
        Next j
    Next k
    lo.DataBodyRange.Value2 = arr
End Sub

Private Sub GuardarResultados(ByVal lo As ListObject, ByVal cenario As String, ByVal uf As String, ByVal modo As String)
    Dim arr As Variant
    Dim rec() As Variant
    Dim r As Long, k As Long, j As Long, c As Long

    arr = lo.DataBodyRange.Value2
    For r = 1 To UBound(arr, 1)
        k = (r - 1) \ N_OPS + 1
        j = (r - 1) Mod N_OPS + 1
        ReDim rec(0 To N_CAMPOS - 1)
        rec(F_CENARIO) = cenario
        rec(F_UF) = uf
        rec(F_MODO) = modo
        For c = C_COD To C_OPERACAO                  ' entradas, como o motor as leu
            rec(F_COD + c - C_COD) = arr(r, c)
        Next c
        rec(F_FATOR) = FatorDaOperacao(arr(r, C_OPERACAO))
        rec(F_ANCORA) = arr(r, ColunaAncora(modo))
        For c = C_ICMS To C_PBU                      ' saídas (impostos, IPIF, STF, margem e preços)
            rec(F_ICMS + c - C_ICMS) = arr(r, c)
        Next c

        m_NRecs = m_NRecs + 1
        If m_NRecs > UBound(m_Recs) Then ReDim Preserve m_Recs(1 To m_NRecs + 400)
        m_Recs(m_NRecs) = rec
        m_Indice(cenario & "|" & modo & "|" & CStr(k) & "|" & CStr(j)) = m_NRecs
    Next r
End Sub

' ==============================================================================
' Entradas fixas (mudar qualquer valor aqui invalida o congelamento)
' ==============================================================================
Private Function CodigoDoSku(ByVal k As Long) As Long
    If k = 50 Then CodigoDoSku = 26950 Else CodigoDoSku = 26000 + k
End Function

Private Function QtdDoSku(ByVal k As Long) As Variant
    Select Case k
        Case 13: QtdDoSku = 0#
        Case 29: QtdDoSku = Empty
        Case Else: QtdDoSku = CDbl(Choose((k Mod 4) + 1, 12, 6, 24, 1))
    End Select
End Function

Private Function CustoDoSku(ByVal k As Long) As Variant
    Select Case k
        Case 17: CustoDoSku = 0#
        Case 34: CustoDoSku = -5#
        Case 46: CustoDoSku = "abc"
        Case Else: CustoDoSku = Round(8# + k * 1.37, 2)
    End Select
End Function

Private Function AcordoDoSku(ByVal k As Long) As Variant
    Select Case k Mod 3
        Case 0: AcordoDoSku = 0.02
        Case 1: AcordoDoSku = Empty
        Case Else: AcordoDoSku = 0#
    End Select
End Function

' Valor da coluna-âncora de cada modo; 42 a 47 cobrem divisor <= 0, preço
' negativo, âncora vazia e âncora que não é número.
Private Function AncoraDoSku(ByVal modo As String, ByVal k As Long) As Variant
    Dim c As Double

    Select Case k
        Case 42
            If modo = MODO_MARGEM_BRUTA Then AncoraDoSku = 0.95 Else AncoraDoSku = -10#
            Exit Function
        Case 43
            AncoraDoSku = Empty
            Exit Function
        Case 47
            AncoraDoSku = "x"
            Exit Function
    End Select

    c = 8# + k * 1.37
    Select Case modo
        Case MODO_MARGEM_BRUTA:         AncoraDoSku = 0.12 + (k Mod 6) * 0.02
        Case MODO_PRECO_FINAL_CAIXA:    AncoraDoSku = Round(c * 1.9 + k * 0.37, 2)
        Case MODO_PRECO_FINAL_UNITARIO: AncoraDoSku = Round(c * 1.9 / 6# + k * 0.05, 2)
        Case MODO_PRECO_BASE_CAIXA:     AncoraDoSku = Round(c * 1.7 + k * 0.21, 2)
        Case MODO_PRECO_BASE_UNITARIO:  AncoraDoSku = Round(c * 1.7 / 6# + k * 0.03, 2)
    End Select
End Function

' 8 operações por SKU: as 6 da CfOperações, uma não cadastrada e a vazia.
' Nos SKUs ímpares a _OP12 vai em minúsculas (o motor ignora a caixa).
Private Function OperacaoDaLinha(ByVal k As Long, ByVal j As Long) As Variant
    Select Case j
        Case 1: OperacaoDaLinha = "_OP_INTG"
        Case 2: If k Mod 2 = 1 Then OperacaoDaLinha = "_op12" Else OperacaoDaLinha = "_OP12"
        Case 3: OperacaoDaLinha = "_OP13"
        Case 4: OperacaoDaLinha = "_OP14"
        Case 5: OperacaoDaLinha = "_OP100"
        Case 6: OperacaoDaLinha = "_OP66"
        Case 7: OperacaoDaLinha = "_OP_X"
        Case Else: OperacaoDaLinha = Empty
    End Select
End Function

' CfOperações sintética: as mesmas operações e fatores do modelo de 2026.
Private Function OperacoesSinteticas() As Variant
    OperacoesSinteticas = Array(Array("_OP_INTG", 1#), Array("_OP12", 0.5), Array("_OP13", 0.33333), _
                                Array("_OP14", 0.25), Array("_OP100", 0#), Array("_OP66", 0.66666))
End Function

Private Function FatorDaOperacao(ByVal operacao As Variant) As Variant
    Dim op As Variant

    If VarType(operacao) <> vbString Then Exit Function
    For Each op In OperacoesSinteticas()
        If StrComp(CStr(op(0)), CStr(operacao), vbTextCompare) = 0 Then
            FatorDaOperacao = op(1)
            Exit Function
        End If
    Next op
End Function

' Exceções (calc_icms, calc_pis_cofins, calc_ipi, calc_st), iguais às da base
' sintética (flags() em gen_mock_impostos_2026.py). Empty = SKU sem exceção.
Private Function FlagsDoSku(ByVal k As Long) As Variant
    Dim f(0 To 3) As Variant
    Dim nao As String

    nao = "N" & ChrW(227) & "o"
    f(0) = "Sim": f(1) = "Sim": f(2) = "Sim": f(3) = "Sim"
    Select Case k
        Case 4, 13, 24, 39: f(2) = nao
        Case 8, 16, 36:     f(3) = nao
        Case 12, 30:        f(0) = "n" & ChrW(227) & "o"
        Case 14, 33:        f(1) = "N" & ChrW(195) & "O"
        Case 9:             f(2) = "Nao"                 ' sem til: não desliga
        Case 20, 44:        f(0) = Empty: f(1) = Empty: f(2) = Empty: f(3) = Empty
        Case 27:            f(0) = nao: f(1) = nao: f(2) = nao: f(3) = nao
        Case Else
            FlagsDoSku = Empty
            Exit Function
    End Select
    FlagsDoSku = f
End Function

Private Function ColunaAncora(ByVal modo As String) As Long
    Select Case modo
        Case MODO_MARGEM_BRUTA:         ColunaAncora = C_MARGEM
        Case MODO_PRECO_FINAL_CAIXA:    ColunaAncora = C_PFC
        Case MODO_PRECO_FINAL_UNITARIO: ColunaAncora = C_PFU
        Case MODO_PRECO_BASE_CAIXA:     ColunaAncora = C_PBC
        Case MODO_PRECO_BASE_UNITARIO:  ColunaAncora = C_PBU
    End Select
End Function

Private Function CabecalhoPcfic() As Variant
    CabecalhoPcfic = Array(Col_Codigo(), Col_QtdPadrao(), Col_Custo(), Col_Frete(), Col_Acordo(), Col_Comissao(), _
                           Col_Outros(), Col_Operacao(), Col_ICMS(), Col_PisCofins(), Col_IPI(), Col_ICMSST(), _
                           Col_IPIF(), Col_STF(), Col_MargemBruta(), Col_PrecoFinalCaixa(), Col_PrecoFinalUnitario(), _
                           Col_PrecoBaseCaixa(), Col_PrecoBaseUnitario())
End Function

' ==============================================================================
' Conferências do ambiente: provam que o motor leu a base e as tabelas
' sintéticas (e não as do arquivo). Valores calculados à mão pela regra de 2026.
' ==============================================================================
Private Sub ConferirAmbiente()
    Dim r As Variant
    Dim e As Double, pfc As Double

    TstLog "--- Confer" & ChrW(234) & "ncias do ambiente (base e tabelas sint" & ChrW(233) & "ticas) ---"

    ' 26001: MG, ICMS 12%, IPI 3,25% (lido de coluna de texto), ST 0, PIS/COFINS 9,25%
    r = Reg("A", MODO_MARGEM_BRUTA, 1, 1)
    VerificarNum r(F_IPIF), 0.0325, "26001 IPIF = 0,0325 (base sint" & ChrW(233) & "tica)"
    VerificarNum r(F_STF), 0#, "26001 STF = 0"
    VerificarNum r(F_ICMS), 0.12 / 1.0325, "26001 ICMS = 0,12/1,0325 (MG; a linha RJ de 50% n" & ChrW(227) & "o entrou)"
    VerificarNum r(F_PC), 0.0925 * 0.88 / 1.0325, "26001 Pis/Cofins = 9,25% x 0,88/1,0325"
    VerificarNum r(F_IPI), 0.0325 / 1.0325, "26001 IPI por dentro = 0,0325/1,0325"
    VerificarNum r(F_ST), 0#, "26001 ICMS ST = 0"
    e = 0.025 + 0.04 + (0.12 + 0.0925 * 0.88 + 0.0325) / 1.0325
    pfc = 9.37 / (1# - e - 0.14)
    VerificarNum r(F_PFC), pfc, "26001 PFC = custo/(1 - E - M)"
    VerificarNum r(F_PBC), pfc / 1.0325, "26001 PBC = PFC/(1 + IPI)"
    VerificarNum r(F_PFU), pfc / 6#, "26001 PFU = PFC/6"
    VerificarNum r(F_MARGEM), 0.14, "26001 margem (" & ChrW(226) & "ncora) intacta"

    ' Operações (CfOperações sintética)
    r = Reg("A", MODO_MARGEM_BRUTA, 1, 2)
    VerificarNum r(F_ICMS), 0.5 * 0.12 / 1.0325, "26001 _op12 (min" & ChrW(250) & "sculas): fator 0,5"
    r = Reg("A", MODO_MARGEM_BRUTA, 1, 5)
    VerificarNum r(F_ICMS), 0#, "26001 _OP100: fator 0"
    r = Reg("A", MODO_MARGEM_BRUTA, 1, 7)
    VerificarVazio r(F_ICMS), "26001 _OP_X (n" & ChrW(227) & "o cadastrada): ICMS vazio"
    VerificarNum r(F_IPIF), 0.0325, "26001 _OP_X: IPIF preenchido"
    r = Reg("A", MODO_MARGEM_BRUTA, 1, 8)
    VerificarVazio r(F_ICMS), "26001 opera" & ChrW(231) & ChrW(227) & "o vazia: ICMS vazio"

    ' SKUs fora da base
    VerificarVazio Reg("A", MODO_MARGEM_BRUTA, 48, 1)(F_IPIF), "26048 (s" & ChrW(243) & " na aba de produto): sem impostos"
    VerificarVazio Reg("A", MODO_MARGEM_BRUTA, 49, 1)(F_IPIF), "26049 (s" & ChrW(243) & " na aba de UF): sem impostos"
    VerificarVazio Reg("A", MODO_MARGEM_BRUTA, 50, 1)(F_IPIF), "26950 (fora da base): sem impostos"

    ' Leitura da base: texto, pontos percentuais, UF com espaços, linha repetida
    VerificarNum Reg("A", MODO_MARGEM_BRUTA, 2, 1)(F_IPIF), 0.05, "26002 IPI ""0,05"" (texto com v" & ChrW(237) & "rgula)"
    VerificarNum Reg("A", MODO_MARGEM_BRUTA, 3, 1)(F_IPIF), 0.065, "26003 IPI ""0.065"" e c" & ChrW(243) & "digo como texto"
    VerificarNum Reg("A", MODO_MARGEM_BRUTA, 7, 1)(F_PC), 0.0925 * 0.88 / 1.05, "26007 PIS/COFINS ""1,65"" e ""7,6"" (texto)"
    VerificarNum Reg("A", MODO_MARGEM_BRUTA, 6, 1)(F_ICMS), 0.12 / 1.0325, "26006 linha repetida na UF: vale a 1" & ChrW(170)
    VerificarNum Reg("A", MODO_MARGEM_BRUTA, 10, 1)(F_IPIF), 0#, "26010 UF "" MG "" (com espa" & ChrW(231) & "os) encontrada"
    VerificarNum Reg("A", MODO_MARGEM_BRUTA, 22, 1)(F_ICMS), 0.07 / 1.05, "26022 ICMS 7 (pontos percentuais), IPI 5%"

    ' Exceções calc_*
    r = Reg("A", MODO_MARGEM_BRUTA, 27, 1)
    VerificarNum r(F_ICMS), 0#, "26027 calc_* = N" & ChrW(227) & "o nos quatro: ICMS zerado"
    VerificarNum r(F_PC), 0#, "26027 Pis/Cofins zerado"
    VerificarNum r(F_IPI), 0#, "26027 IPI zerado"
    VerificarNum r(F_ST), 0#, "26027 ICMS ST zerado"
    VerificarNum r(F_STF), 0.12, "26027 STF continua preenchido"
    VerificarNum Reg("A", MODO_MARGEM_BRUTA, 12, 1)(F_ICMS), 0#, "26012 calc_icms = ""n" & ChrW(227) & "o"" (min" & ChrW(250) & "sculas)"
    VerificarNum Reg("A", MODO_MARGEM_BRUTA, 14, 1)(F_PC), 0#, "26014 calc_pis_cofins = ""N" & ChrW(195) & "O"" (mai" & ChrW(250) & "sculas)"
    r = Reg("A", MODO_MARGEM_BRUTA, 4, 1)
    VerificarNum r(F_IPI), 0#, "26004 calc_ipi = N" & ChrW(227) & "o: IPI zerado"
    VerificarNum r(F_IPIF), 0.0975, "26004 IPIF continua 0,0975"
    Verificar EhNumero(Reg("A", MODO_MARGEM_BRUTA, 9, 1)(F_IPI)) And CDbl(Reg("A", MODO_MARGEM_BRUTA, 9, 1)(F_IPI)) > 0, _
              "26009 calc_ipi = ""Nao"" (sem til) n" & ChrW(227) & "o desliga o IPI"
    VerificarNum Reg("A", MODO_MARGEM_BRUTA, 8, 1)(F_ST), 0#, "26008 calc_st = N" & ChrW(227) & "o: ST zerado"

    ' Regras de linha do CalcularPrecoMulti
    VerificarVazio Reg("A", MODO_MARGEM_BRUTA, 17, 1)(F_PFC), "26017 custo 0: linha ignorada"
    VerificarVazio Reg("A", MODO_MARGEM_BRUTA, 46, 1)(F_PFC), "26046 custo ""abc"": linha ignorada"
    VerificarVazio Reg("A", MODO_MARGEM_BRUTA, 42, 1)(F_PFC), "26042 margem 0,95: divisor <= 0, derivadas limpas"
    VerificarVazio Reg("A", MODO_MARGEM_BRUTA, 43, 1)(F_PFC), "26043 " & ChrW(226) & "ncora vazia: derivadas limpas"
    VerificarVazio Reg("A", MODO_MARGEM_BRUTA, 47, 1)(F_PFC), "26047 " & ChrW(226) & "ncora ""x"": linha ignorada"
    r = Reg("A", MODO_MARGEM_BRUTA, 13, 1)
    Verificar EhNumero(r(F_PFC)) And IsEmpty(r(F_PFU)), "26013 Qtd 0: PFC calculado, PFU vazio"

    ' Modo Preço Final Caixa: a margem sai da âncora
    r = Reg("A", MODO_PRECO_FINAL_CAIXA, 1, 1)
    VerificarNum r(F_MARGEM), 1# - e - 9.37 / Round((8# + 1.37) * 1.9 + 0.37, 2), "26001 modo PFC: margem = 1 - E - custo/PFC"

    ' Cenário C (SP, sigla em minúsculas)
    VerificarNum Reg("C", MODO_MARGEM_BRUTA, 1, 1)(F_ICMS), 0.18 / 1.0325, "26001 SP (""sp""): ICMS 18%"
    VerificarNum Reg("C", MODO_MARGEM_BRUTA, 15, 1)(F_ICMS), 0.04, "26015 SP: ICMS 4 (pontos percentuais)"
End Sub

' Cenário B (exceções da tabela local) tem de dar exatamente o mesmo que o A.
Private Sub ConferirCenarioB()
    Dim k As Long, j As Long, c As Long
    Dim ra As Variant, rb As Variant
    Dim difs As Long

    For k = 1 To N_SKUS
        For j = 1 To N_OPS
            ra = Reg("A", MODO_MARGEM_BRUTA, k, j)
            rb = Reg("B", MODO_MARGEM_BRUTA, k, j)
            For c = F_COD To F_PBU
                If Campo(ra(c)) <> Campo(rb(c)) Then
                    difs = difs + 1
                    If difs <= 5 Then TstLog " [DIFF] B x A: " & CStr(CodigoDoSku(k)) & "/" & Campo(ra(F_OPERACAO)) & _
                                             " campo " & c & ": A [" & Campo(ra(c)) & "] B [" & Campo(rb(c)) & "]"
                End If
            Next c
        Next j
    Next k
    Verificar (difs = 0), "Cen" & ChrW(225) & "rio B (CfExcecoesImpostos local) = cen" & ChrW(225) & "rio A (calc_* na base): " & _
                          difs & " diferen" & ChrW(231) & "a(s)"
End Sub

Private Function Reg(ByVal cenario As String, ByVal modo As String, ByVal k As Long, ByVal j As Long) As Variant
    Reg = m_Recs(m_Indice(cenario & "|" & modo & "|" & CStr(k) & "|" & CStr(j)))
End Function

' ==============================================================================
' Congelamento (.csv separado por ";", números com ponto decimal via Str$)
' ==============================================================================
Private Function NomesDosCampos() As String
    NomesDosCampos = "cenario;uf;modo;codigo;qtd;custo;frete;acordo;comissao;outros;operacao;fator;ancora;" & _
                     "icms;pis_cofins;ipi;icms_st;ipif;stf;margem;pfc;pfu;pbc;pbu"
End Function

Private Function LinhaCsv(ByVal rec As Variant) As String
    Dim partes() As String
    Dim c As Long

    ReDim partes(0 To N_CAMPOS - 1)
    For c = 0 To N_CAMPOS - 1
        partes(c) = Campo(rec(c))
    Next c
    LinhaCsv = Join(partes, ";")
End Function

Private Sub Congelar(ByVal caminho As String)
    Dim linhas() As String
    Dim i As Long
    Dim f As Integer

    ReDim linhas(0 To m_NRecs + 1)
    linhas(0) = CABECALHO_VERSAO & ";gerado=" & Carimbo() & ";linhas=" & m_NRecs & ";motor=mod_Multidirectional_Engine"
    linhas(1) = NomesDosCampos()
    For i = 1 To m_NRecs
        linhas(i + 1) = LinhaCsv(m_Recs(i))
    Next i

    f = FreeFile
    Open caminho For Output As #f
    Print #f, Join(linhas, vbCrLf)
    Close #f

    TstLog " [INFO] Congelamento gravado: " & caminho & " (" & m_NRecs & " linhas). " & _
           "O run_vba_tests.ps1 faz o commit dele junto com o log."
    TstLog "--- Releitura do congelamento rec" & ChrW(233) & "m-gravado ---"
    CompararComCongelado caminho, True
End Sub

Private Sub CompararComCongelado(ByVal caminho As String, ByVal releitura As Boolean)
    Dim linhas As Variant
    Dim nomes As Variant
    Dim campos As Variant
    Dim rec As Variant
    Dim i As Long, n As Long, c As Long
    Dim difEntradas As Long, difSaidas As Long, difFormato As Long
    Dim mostradas As Long

    linhas = Split(Replace(LerArquivo(caminho), vbCr, vbNullString), vbLf)
    nomes = Split(NomesDosCampos(), ";")
    If UBound(linhas) < 1 Then
        Verificar False, "Congelamento vazio ou ileg" & ChrW(237) & "vel: " & caminho
        Exit Sub
    End If
    Verificar (Left$(linhas(0), Len(CABECALHO_VERSAO)) = CABECALHO_VERSAO), "Congelamento: vers" & ChrW(227) & "o " & CABECALHO_VERSAO
    Verificar (linhas(1) = NomesDosCampos()), "Congelamento: colunas esperadas"

    For i = 2 To UBound(linhas)
        If Len(linhas(i)) > 0 Then
            n = n + 1
            If n <= m_NRecs Then
                rec = m_Recs(n)
                campos = Split(linhas(i), ";")
                If UBound(campos) <> N_CAMPOS - 1 Then
                    difFormato = difFormato + 1
                    If mostradas < MAX_DIFERENCAS Then
                        mostradas = mostradas + 1
                        TstLog " [DIFF] linha " & (i + 1) & ": " & (UBound(campos) + 1) & " campos (esperado " & N_CAMPOS & ")"
                    End If
                Else
                    For c = 0 To N_CAMPOS - 1
                        If c <= F_ANCORA Then
                            If campos(c) <> Campo(rec(c)) Then
                                difEntradas = difEntradas + 1
                                Mostrar mostradas, i + 1, rec, CStr(nomes(c)), CStr(campos(c)), rec(c)
                            End If
                        ElseIf Not MesmoValor(CStr(campos(c)), rec(c)) Then
                            difSaidas = difSaidas + 1
                            Mostrar mostradas, i + 1, rec, CStr(nomes(c)), CStr(campos(c)), rec(c)
                        End If
                    Next c
                End If
            End If
        End If
    Next i

    Verificar (n = m_NRecs), "Congelamento: " & n & " linhas (calculadas agora: " & m_NRecs & ")"
    Verificar (difFormato = 0), "Congelamento: todas as linhas com " & N_CAMPOS & " campos"
    Verificar (difEntradas = 0), "Entradas iguais " & ChrW(224) & "s congeladas (c" & ChrW(243) & "digo, opera" & ChrW(231) & ChrW(227) & _
                                 "o, fator, custo, " & ChrW(226) & "ncora...): " & difEntradas & " diferen" & ChrW(231) & "a(s)"
    Verificar (difSaidas = 0), IIf(releitura, "Releitura: ", "Crit" & ChrW(233) & "rio 14: ") & _
                               m_NRecs & " linhas x 11 valores iguais ao congelado (diferen" & ChrW(231) & "a < 1E-12): " & _
                               difSaidas & " diferen" & ChrW(231) & "a(s)"
    If difEntradas > 0 And Not releitura Then
        TstLog " [INFO] Entradas diferentes indicam que o teste ou o gerador da base mudou depois do congelamento."
    End If
End Sub

Private Sub Mostrar(ByRef mostradas As Long, ByVal linha As Long, ByVal rec As Variant, ByVal coluna As String, _
                    ByVal congelado As String, ByVal obtido As Variant)
    If mostradas >= MAX_DIFERENCAS Then Exit Sub
    mostradas = mostradas + 1
    TstLog " [DIFF] linha " & linha & " (" & Campo(rec(F_CENARIO)) & "/" & Campo(rec(F_MODO)) & "/" & Campo(rec(F_COD)) & _
           "/" & Campo(rec(F_OPERACAO)) & ") " & coluna & ": congelado [" & congelado & "] obtido [" & Campo(obtido) & "]"
End Sub

' Valor congelado (texto) x valor calculado agora.
Private Function MesmoValor(ByVal congelado As String, ByVal obtido As Variant) As Boolean
    Dim a As Double, b As Double, lim As Double

    If Len(congelado) = 0 Then
        MesmoValor = IsEmpty(obtido)
        Exit Function
    End If
    If Not EhNumero(obtido) Then
        MesmoValor = (Campo(obtido) = congelado)
        Exit Function
    End If
    a = Val(congelado)
    b = CDbl(obtido)
    lim = TOLERANCIA
    If Abs(a) > 1# Then lim = TOLERANCIA * Abs(a)
    MesmoValor = (Abs(a - b) <= lim)
End Function

' Texto de um valor, sem depender da região: número com ponto (Str$), vazio = "".
Private Function Campo(ByVal v As Variant) As String
    Select Case VarType(v)
        Case vbEmpty, vbNull
            Campo = vbNullString
        Case vbDouble, vbSingle, vbInteger, vbLong, vbCurrency, vbDecimal, vbByte
            Campo = Trim$(Str$(v))
        Case vbString
            Campo = Replace(Replace(Replace(CStr(v), ";", ","), vbCr, " "), vbLf, " ")
        Case Else
            Campo = "?" & CStr(VarType(v))
    End Select
End Function

Private Function EhNumero(ByVal v As Variant) As Boolean
    Select Case VarType(v)
        Case vbDouble, vbSingle, vbInteger, vbLong, vbCurrency, vbDecimal, vbByte
            EhNumero = True
    End Select
End Function

Private Function Carimbo() As String
    Dim t As Date
    t = Now
    Carimbo = Year(t) & "-" & Format$(Month(t), "00") & "-" & Format$(Day(t), "00") & " " & _
              Format$(Hour(t), "00") & "h" & Format$(Minute(t), "00")
End Function

' ==============================================================================
' Ambiente: base sintética no caminho do motor, tabelas e UF
' ==============================================================================
Private Function PastaDaBase() As String
    PastaDaBase = ThisWorkbook.Path & m_Sep & "src" & m_Sep & "sheets" & m_Sep & "Cerulean_DB" & m_Sep & "database"
End Function

Private Function PrepararBase() As Boolean
    Dim partes As Variant
    Dim atual As String
    Dim i As Long
    Dim alvo As String
    Dim f As Integer

    alvo = PastaDaBase() & m_Sep & DB_FILE_IMPOSTOS
    If ExisteArquivo(alvo) Then
        Pular "Crit" & ChrW(233) & "rio 14", "j" & ChrW(225) & " existe uma base em " & alvo & _
              " (o teste n" & ChrW(227) & "o a sobrescreve; mova-a e rode de novo)"
        Exit Function
    End If

    partes = Array("src", "sheets", "Cerulean_DB", "database")
    atual = ThisWorkbook.Path
    For i = 0 To 3
        atual = atual & m_Sep & partes(i)
        If Not ExistePasta(atual) Then
            MkDir atual
            m_PastasCriadas.Add atual
        End If
    Next i

    m_ArqBase = alvo
    m_ArqMarca = atual & m_Sep & ARQ_MARCA
    f = FreeFile
    Open m_ArqMarca For Output As #f
    Print #f, "Base sintetica do tst_Pricing2026_ParityTests (spec-015). Pode apagar esta pasta se o teste foi interrompido."
    Close #f
    TstLog " [INFO] Base sint" & ChrW(233) & "tica posta em " & m_ArqBase & " durante o teste"
    PrepararBase = True
End Function

Private Sub ColocarBase(ByVal origem As String)
    If StrComp(origem, m_OrigemPosta, vbTextCompare) = 0 And ExisteArquivo(m_ArqBase) Then Exit Sub
    If Not ApagarComEspera(m_ArqBase) Then
        Err.Raise vbObjectError + 1401, "tst_Pricing2026_ParityTests", _
                  "A base sint" & ChrW(233) & "tica anterior continua em uso: " & m_ArqBase
    End If
    FileCopy origem, m_ArqBase
    m_OrigemPosta = origem
End Sub

' Apaga o arquivo; se o provedor ACE ainda o segurar, tenta de novo por até 5 s.
Private Function ApagarComEspera(ByVal caminho As String) As Boolean
    Dim tentativa As Long

    For tentativa = 1 To 6
        If Not ExisteArquivo(caminho) Then
            ApagarComEspera = True
            Exit Function
        End If
        On Error Resume Next
        Kill caminho
        Err.Clear
        On Error GoTo 0
        If Not ExisteArquivo(caminho) Then
            ApagarComEspera = True
            Exit Function
        End If
        Application.Wait Now + TimeSerial(0, 0, 1)
    Next tentativa
End Function

Private Sub RemoverBase()
    Dim i As Long

    On Error Resume Next
    If Len(m_ArqBase) > 0 Then
        If Not ApagarComEspera(m_ArqBase) Then
            ' A marca fica: a próxima execução reconhece a base como do teste e a apaga
            TstLog " [WARN] N" & ChrW(227) & "o foi poss" & ChrW(237) & "vel apagar " & m_ArqBase & _
                   " (a pr" & ChrW(243) & "xima execu" & ChrW(231) & ChrW(227) & "o apaga)"
            Err.Clear
            Exit Sub
        End If
    End If
    If Len(m_ArqMarca) > 0 Then
        If ExisteArquivo(m_ArqMarca) Then Kill m_ArqMarca
    End If
    For i = m_PastasCriadas.Count To 1 Step -1
        RmDir m_PastasCriadas(i)
    Next i
    Err.Clear
End Sub

Private Function GuardarCelulaUF() As Boolean
    Dim ws As Worksheet

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(ABA_PARAMETROS)
    On Error GoTo 0
    If ws Is Nothing Then
        Pular "Crit" & ChrW(233) & "rio 14", "aba " & ABA_PARAMETROS & " n" & ChrW(227) & "o encontrada (o motor l" & ChrW(234) & " a UF dela)"
        Exit Function
    End If
    Set m_CelulaUF = ws.Range(CELULA_UF)
    m_UFFormula = m_CelulaUF.Formula
    m_UFSalva = True
    GuardarCelulaUF = True
End Function

Private Function PrepararTabelas() As ListObject
    Dim nomes As Variant
    Dim i As Long
    Dim lo As ListObject
    Dim loPcfic As ListObject
    Dim ws As Worksheet
    Dim dados() As Variant
    Dim cab As Variant
    Dim ops As Variant
    Dim flags As Variant
    Dim k As Long, j As Long, n As Long
    Dim estado As New clsListState

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    ' 1. As tabelas verdadeiras saem do caminho (o motor procura pelo nome)
    nomes = Array(TABELA_PRECIFICACAO, Tabela_Operacoes(), TABELA_EXCECOES_IMPOSTOS)
    For i = 0 To 2
        Set lo = AcharTabela(CStr(nomes(i)))
        If Not lo Is Nothing Then
            lo.Name = PREFIXO_TABELA & CStr(nomes(i))
            m_Renomeadas.Add CStr(nomes(i))
        End If
    Next i

    Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    ws.Name = PREFIXO_ABA & "1"

    ' 2. CfPcfic sintética (A1): cabeçalho e os códigos; o resto a cada execução
    cab = CabecalhoPcfic()
    ReDim dados(1 To N_SKUS * N_OPS + 1, 1 To N_COLS)
    For j = 1 To N_COLS
        dados(1, j) = cab(j - 1)
    Next j
    For k = 1 To N_SKUS
        For j = 1 To N_OPS
            dados((k - 1) * N_OPS + j + 1, C_COD) = CDbl(CodigoDoSku(k))
        Next j
    Next k
    Set loPcfic = CriarTabelaEm(ws, ws.Range("A1"), dados, TABELA_PRECIFICACAO)

    ' 3. CfOperações sintética (V1)
    ops = OperacoesSinteticas()
    ReDim dados(1 To UBound(ops) + 2, 1 To 2)
    dados(1, 1) = Col_Operacao(): dados(1, 2) = ColOp_Fator()
    For i = 0 To UBound(ops)
        dados(i + 2, 1) = ops(i)(0)
        dados(i + 2, 2) = ops(i)(1)
    Next i
    CriarTabelaEm ws, ws.Range("V1"), dados, Tabela_Operacoes()

    ' 4. CfExcecoesImpostos sintética (Y1): só os SKUs com exceção
    For k = 1 To N_SKUS
        If Not IsEmpty(FlagsDoSku(k)) Then n = n + 1
    Next k
    ReDim dados(1 To n + 1, 1 To 5)
    dados(1, 1) = Col_Codigo(): dados(1, 2) = ColExc_ICMS(): dados(1, 3) = ColExc_PisCofins()
    dados(1, 4) = ColExc_IPI(): dados(1, 5) = ColExc_ST()
    n = 1
    For k = 1 To N_SKUS
        flags = FlagsDoSku(k)
        If Not IsEmpty(flags) Then
            n = n + 1
            dados(n, 1) = CDbl(CodigoDoSku(k))
            For j = 0 To 3
                dados(n, j + 2) = flags(j)
            Next j
        End If
    Next k
    CriarTabelaEm ws, ws.Range("Y1"), dados, TABELA_EXCECOES_IMPOSTOS

    ' 5. O motor vai achar a CfPcfic sintética, com todas as colunas
    If Not estado.Init() Then
        Verificar False, "CfPcfic sint" & ChrW(233) & "tica n" & ChrW(227) & "o encontrada pelo clsListState"
        Exit Function
    End If
    If estado.Planilha.Name <> ws.Name Then
        Verificar False, "O clsListState achou a CfPcfic na aba " & estado.Planilha.Name & ", n" & ChrW(227) & "o na sint" & ChrW(233) & "tica"
        Exit Function
    End If
    For j = 0 To N_COLS - 1
        If estado.IndiceColuna(CStr(cab(j))) <> j + 1 Then
            Verificar False, "CfPcfic sint" & ChrW(233) & "tica sem a coluna " & CStr(cab(j))
            Exit Function
        End If
    Next j
    If loPcfic.ListRows.Count <> N_SKUS * N_OPS Then
        Verificar False, "CfPcfic sint" & ChrW(233) & "tica com " & loPcfic.ListRows.Count & " linhas"
        Exit Function
    End If
    TstLog " [INFO] Tabelas sint" & ChrW(233) & "ticas na aba " & ws.Name & "; renomeadas durante o teste: " & m_Renomeadas.Count
    Set PrepararTabelas = loPcfic
End Function

Private Function CriarTabelaEm(ByVal ws As Worksheet, ByVal celula As Range, ByRef dados() As Variant, _
                               ByVal nome As String) As ListObject
    Dim rng As Range
    Dim lo As ListObject

    Set rng = celula.Resize(UBound(dados, 1), UBound(dados, 2))
    rng.Value2 = dados
    Set lo = ws.ListObjects.Add(xlSrcRange, rng, , xlYes)
    lo.Name = nome
    Set CriarTabelaEm = lo
End Function

Private Function AcharTabela(ByVal nome As String) As ListObject
    Dim ws As Worksheet
    Dim lo As ListObject

    For Each ws In ThisWorkbook.Worksheets
        For Each lo In ws.ListObjects
            If StrComp(lo.Name, nome, vbTextCompare) = 0 Then
                Set AcharTabela = lo
                Exit Function
            End If
        Next lo
    Next ws
End Function

' ==============================================================================
' Estado, limpeza e restauração
' ==============================================================================
Private Sub CapturarEstado()
    m_SU = Application.ScreenUpdating
    m_EV = Application.EnableEvents
    m_Calc = Application.Calculation
    Set m_AbaAtiva = ActiveSheet
End Sub

Private Sub RestaurarTudo()
    Dim nome As Variant

    On Error Resume Next
    RemoverAbasDeTeste
    RestaurarNomesDeTabelas
    For Each nome In m_Renomeadas
        Verificar Not (AcharTabela(CStr(nome)) Is Nothing), "Tabela " & CStr(nome) & " do arquivo de volta ao nome original"
    Next nome
    If m_UFSalva Then m_CelulaUF.Formula = m_UFFormula
    Pricing_LimparCacheImpostos
    RemoverBase
    Application.Calculation = m_Calc
    Application.EnableEvents = m_EV
    Application.ScreenUpdating = m_SU
    If Not m_AbaAtiva Is Nothing Then m_AbaAtiva.Activate
    Err.Clear
End Sub

' Apaga a aba de teste (desta execução ou de uma interrompida).
Private Sub RemoverAbasDeTeste()
    Dim nomes As New Collection
    Dim ws As Worksheet
    Dim n As Variant
    Dim alertas As Boolean

    On Error Resume Next
    For Each ws In ThisWorkbook.Worksheets
        If Left$(ws.Name, Len(PREFIXO_ABA)) = PREFIXO_ABA Then nomes.Add ws.Name
    Next ws
    If nomes.Count > 0 Then
        alertas = Application.DisplayAlerts
        Application.DisplayAlerts = False
        For Each n In nomes
            ThisWorkbook.Worksheets(CStr(n)).Delete
        Next n
        Application.DisplayAlerts = alertas
    End If
    Err.Clear
End Sub

' Tabelas tstpar_<nome> voltam a <nome> (se o nome estiver livre).
Private Sub RestaurarNomesDeTabelas()
    Dim ws As Worksheet
    Dim lo As ListObject
    Dim original As String

    On Error Resume Next
    For Each ws In ThisWorkbook.Worksheets
        For Each lo In ws.ListObjects
            If StrComp(Left$(lo.Name, Len(PREFIXO_TABELA)), PREFIXO_TABELA, vbTextCompare) = 0 Then
                original = Mid$(lo.Name, Len(PREFIXO_TABELA) + 1)
                If AcharTabela(original) Is Nothing Then lo.Name = original
            End If
        Next lo
    Next ws
    Err.Clear
End Sub

' Restos de uma execução interrompida: aba, nomes de tabela e base com a marca.
Private Sub LimparRestos()
    Dim pasta As String

    On Error Resume Next
    RemoverAbasDeTeste
    RestaurarNomesDeTabelas
    If Len(ThisWorkbook.Path) > 0 Then
        pasta = PastaDaBase()
        If ExisteArquivo(pasta & m_Sep & ARQ_MARCA) Then
            Kill pasta & m_Sep & DB_FILE_IMPOSTOS
            Kill pasta & m_Sep & ARQ_MARCA
            RmDir pasta
            RmDir ThisWorkbook.Path & m_Sep & "src" & m_Sep & "sheets" & m_Sep & "Cerulean_DB"
            RmDir ThisWorkbook.Path & m_Sep & "src" & m_Sep & "sheets"
            RmDir ThisWorkbook.Path & m_Sep & "src"
            TstLog " [INFO] Restos de uma execu" & ChrW(231) & ChrW(227) & "o interrompida foram apagados."
        End If
    End If
    Err.Clear
End Sub

' ==============================================================================
' Arquivos
' ==============================================================================
Private Function ExisteArquivo(ByVal caminho As String) As Boolean
    If Len(caminho) = 0 Then Exit Function
    On Error Resume Next
    ExisteArquivo = (Len(Dir$(caminho, vbNormal Or vbHidden Or vbReadOnly)) > 0)
    If Err.Number <> 0 Then ExisteArquivo = False
    On Error GoTo 0
End Function

Private Function ExistePasta(ByVal caminho As String) As Boolean
    On Error Resume Next
    ExistePasta = ((GetAttr(caminho) And vbDirectory) = vbDirectory)
    If Err.Number <> 0 Then ExistePasta = False
    On Error GoTo 0
End Function

Private Function PastaDoArquivo(ByVal caminho As String) As String
    PastaDoArquivo = Left$(caminho, InStrRev(caminho, m_Sep) - 1)
End Function

Private Function LerArquivo(ByVal caminho As String) As String
    Dim f As Integer
    Dim n As Long
    Dim s As String

    f = FreeFile
    Open caminho For Binary Access Read As #f
    n = LOF(f)
    If n > 0 Then
        s = Space$(n)
        Get #f, , s
    End If
    Close #f
    LerArquivo = s
End Function
