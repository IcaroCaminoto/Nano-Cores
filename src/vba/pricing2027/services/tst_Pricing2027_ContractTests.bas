Attribute VB_Name = "tst_Pricing2027_ContractTests"
' ==============================================================================
' Módulo de Testes: tst_Pricing2027_ContractTests                  [spec-015]
' Finalidade: Critérios 1 a 12 da spec-015 sobre a camada pura do motor de 2027
'             (clsProduto2027, mod_Pricing2027_Calculo, mod_Imposto2027Repository,
'             Util_AliquotaFracaoEstrita, Util_TentarData e mod_PricingSchema2027).
'             Sem planilha: as alíquotas vêm de DTOs e de coleções em memória
'             (o que o ADO devolveria). Só o teste 09 lê a base sintética
'             tests\fixtures\mock_Cerulean_DB_Impostos_2027*.xlsx (provedor ACE;
'             sem ela, [SKIP]). O Critério 14 (paridade de 2026) é do módulo
'             tst_Pricing2026_ParityTests; os Critérios 13 e 15 a 18 (Excel) são
'             do tst_Pricing2027_IntegTests.
'   Valores esperados: tabelas da spec-015 v1.2.0 (tolerância 0,005 em R$ e
'   1E-6 em frações, salvo indicação).
'   Cobertura:
'     01 Util_AliquotaFracaoEstrita e Util_TentarData (Safezone do Step 2)
'     02 mod_PricingSchema2027 (modos, colunas, IBGE, códigos de erro)
'     03 Critérios 1 a 4 (casos de ouro 1, 2, 2b, 3, 3B, 3C, 3D e referência SEFA)
'     04 Critério 5 (ida e volta multidirecional)
'     05 Critérios 6 e 7 (bases dos encargos e conferência da NF)
'     06 Critério 8 (fator, redução, calc_cbs e calc_ipi)
'     07 Critério 9 (vigência, em memória)
'     08 Critérios 10 e 11 (pinça por município e leitura estrita, em memória)
'     09 Critérios 9, 10, 11 e 12 sobre a base sintética (ACE)
'     10 datas de vigência (RF-02) e marcador de presença
' Execução: Janela Imediata (Ctrl+G) > RunPricing2027ContractTests
' Encoding: strings funcionais em ASCII; acentos via ChrW (encoding-rules).
' ==============================================================================

Option Explicit

Private Const TOL_RS As Double = 0.005
Private Const TOL_FR As Double = 0.000001
Private Const NOME_FIXTURE As String = "mock_Cerulean_DB_Impostos_2027.xlsx"
Private Const NOME_FIXTURE_SOBREPOSTA As String = "mock_Cerulean_DB_Impostos_2027_sobreposta.xlsx"
Private Const NOME_FIXTURE_SEM_CBS As String = "mock_Cerulean_DB_Impostos_2027_sem_calc_cbs.xlsx"

Private m_Total As Long
Private m_Passou As Long
Private m_Falhou As Long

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

Private Sub VerificarAprox(ByVal obtido As Double, ByVal esperado As Double, ByVal tol As Double, ByVal nomeTeste As String)
    m_Total = m_Total + 1
    If Abs(obtido - esperado) < tol Then
        m_Passou = m_Passou + 1
        TstLog " [PASS] " & nomeTeste
    Else
        m_Falhou = m_Falhou + 1
        TstLog "![FAIL] " & nomeTeste & " | esperado ~" & Num(esperado) & " obtido " & Num(obtido)
    End If
End Sub

Private Sub VerificarIgualTexto(ByVal obtido As String, ByVal esperado As String, ByVal nomeTeste As String)
    m_Total = m_Total + 1
    If obtido = esperado Then
        m_Passou = m_Passou + 1
        TstLog " [PASS] " & nomeTeste
    Else
        m_Falhou = m_Falhou + 1
        TstLog "![FAIL] " & nomeTeste & " | esperado [" & esperado & "] obtido [" & obtido & "]"
    End If
End Sub

' Erro esperado: numero (Err.Number) da faixa 1401-1407; trecho (opcional) tem de aparecer na mensagem.
Private Sub VerificarErro(ByVal errNum As Long, ByVal descricao As String, ByVal codigoEsperado As Long, _
                          ByVal trecho As String, ByVal nomeTeste As String)
    Dim ok As Boolean

    ok = (Rtc_CodigoDoErro(errNum) = codigoEsperado)
    If ok And Len(trecho) > 0 Then ok = (InStr(1, descricao, trecho, vbTextCompare) > 0)
    m_Total = m_Total + 1
    If ok Then
        m_Passou = m_Passou + 1
        TstLog " [PASS] " & nomeTeste
    Else
        m_Falhou = m_Falhou + 1
        TstLog "![FAIL] " & nomeTeste & " | esperado erro " & codigoEsperado & IIf(Len(trecho) > 0, " com """ & trecho & """", "") & _
               " | obtido " & Rtc_CodigoDoErro(errNum) & " (" & errNum & "): " & Left$(descricao, 300)
    End If
End Sub

Private Function Num(ByVal v As Double) As String
    Num = Trim$(Str$(v))
End Function

Private Sub Resumo(ByVal titulo As String)
    TstLog "=========================================================="
    TstLog titulo & ": " & m_Total & " asser" & ChrW(231) & ChrW(245) & "es | Aprovadas: " & m_Passou & " | Falhas: " & m_Falhou
    TstLog "=========================================================="
    If m_Falhou > 0 Then
        TstFalhar vbObjectError + 999, "tst_Pricing2027_ContractTests", _
                  "Uma ou mais assercoes contratuais da SPEC-015 (camada pura) falharam."
    End If
End Sub

Private Sub Pular(ByVal descricao As String, ByVal motivo As String)
    TstLog " [SKIP] " & descricao & ": " & motivo
End Sub

' ==============================================================================
' Ponto de entrada
' ==============================================================================
Public Sub RunPricing2027ContractTests()
    Dim errNum As Long, errDesc As String

    Zerar
    TstLog "--- AUDITORIA DE CONTRATOS (SPEC-015 / camada pura do motor de 2027) ---"

    On Error GoTo Falha
    Test_01_Utilitarios
    Test_02_Schema
    Test_03_CasosDeOuro
    Test_04_IdaEVolta
    Test_05_BasesENF
    Test_06_FatorEReducao
    Test_07_VigenciaEmMemoria
    Test_08_PincaEEstrita
    Test_09_BaseSintetica
    Test_10_DatasEMarcador

Fim:
    On Error Resume Next
    Pricing2027_AmbienteTeste Nothing
    On Error GoTo 0
    Resumo "EXECU" & ChrW(199) & ChrW(195) & "O CONCLU" & ChrW(205) & "DA (SPEC-015 / camada pura)"
    Exit Sub

Falha:
    errNum = Err.Number: errDesc = Err.Description
    Verificar False, "Erro inesperado no teste (" & errNum & "): " & errDesc
    Resume Fim
End Sub

' ==============================================================================
' 01: Util_AliquotaFracaoEstrita e Util_TentarData
' ==============================================================================
Private Sub Test_01_Utilitarios()
    Dim erros As Collection
    Dim d As Date

    TstLog "--- 01 Util_AliquotaFracaoEstrita e Util_TentarData ---"

    Set erros = New Collection
    VerificarAprox Util_AliquotaFracaoEstrita(0.1, "c", "k", False, 0.4, erros), 0.1, 0.000000000001, "01a 0,1 (Double)"
    VerificarAprox Util_AliquotaFracaoEstrita("0,1", "c", "k", False, 0.4, erros), 0.1, 0.000000000001, "01b ""0,1"" (texto com v" & ChrW(237) & "rgula)"
    VerificarAprox Util_AliquotaFracaoEstrita("0.001", "c", "k", False, 0.4, erros), 0.001, 0.000000000001, "01c ""0.001"" (texto com ponto)"
    VerificarAprox Util_AliquotaFracaoEstrita("0,001", "c", "k", False, 0.4, erros), 0.001, 0.000000000001, "01d ""0,001"""
    Verificar erros.Count = 0, "01e valores v" & ChrW(225) & "lidos n" & ChrW(227) & "o geram erro"

    Set erros = New Collection
    VerificarAprox Util_AliquotaFracaoEstrita(Empty, "c", "k", True, 0.4, erros), 0#, 0.000000000001, "01f vazio permitido vale 0"
    Verificar erros.Count = 0, "01g vazio permitido: sem erro"
    Call Util_AliquotaFracaoEstrita(Empty, "aliquota_icms", "PR/1", False, 0.4, erros)
    Verificar erros.Count = 1, "01h vazio obrigat" & ChrW(243) & "rio: 1 erro"
    Verificar InStr(1, erros(1), "aliquota_icms", vbTextCompare) > 0 And InStr(1, erros(1), "PR/1", vbTextCompare) > 0, "01i erro cita campo e chave"

    Set erros = New Collection
    Call Util_AliquotaFracaoEstrita("", "c", "k", False, 0.4, erros)
    Call Util_AliquotaFracaoEstrita("abc", "c", "k", True, 0.4, erros)
    Call Util_AliquotaFracaoEstrita(-0.01, "c", "k", True, 0.4, erros)
    Call Util_AliquotaFracaoEstrita(1, "c", "k", True, 0.4, erros)
    Call Util_AliquotaFracaoEstrita(1.5, "c", "k", True, 1, erros)
    Call Util_AliquotaFracaoEstrita(True, "c", "k", True, 1, erros)
    Call Util_AliquotaFracaoEstrita("5%", "c", "k", True, 1, erros)
    Verificar erros.Count = 7, "01j texto vazio, ""abc"", -0,01, 1 (teto 0,4), 1,5 (teto 1), Boolean e ""5%"": 7 erros (" & erros.Count & ")"
    VerificarAprox Util_AliquotaFracaoEstrita(1, "c", "k", True, 1, erros), 1#, 0.000000000001, "01k 1 vale quando o teto " & ChrW(233) & " 1 (inclusive)"
    VerificarAprox Util_AliquotaFracaoEstrita("abc", "c", "k", True, 0.4, erros), 0#, 0.000000000001, "01l valor inv" & ChrW(225) & "lido devolve 0, nunca padr" & ChrW(227) & "o"
    Set erros = Nothing
    Call Util_AliquotaFracaoEstrita(0.7, "c", "k", True, 0.4, erros)
    Verificar Not (erros Is Nothing), "01m cria a Collection de erros se vier Nothing"
    If Not erros Is Nothing Then Verificar erros.Count = 1, "01n e registra o erro"

    ' Util_TentarData
    Verificar Util_TentarData(46388#, d), "01o serial 46388 " & ChrW(233) & " data"
    VerificarIgualTexto Rtc_TextoData(d), "01/01/2027", "01p serial 46388 = 01/01/2027"
    Verificar Util_TentarData(DateSerial(2027, 4, 1), d), "01q Date"
    VerificarIgualTexto Rtc_TextoData(d), "01/04/2027", "01r Date 01/04/2027"
    Verificar Util_TentarData(#4/1/2027 3:45:00 PM#, d), "01s Date com hora"
    VerificarIgualTexto Rtc_TextoData(d), "01/04/2027", "01t a hora " & ChrW(233) & " descartada"
    Verificar Util_TentarData("01/04/2027", d), "01u ""01/04/2027"""
    VerificarIgualTexto Rtc_TextoData(d), "01/04/2027", "01v dia/m" & ChrW(234) & "s/ano, sem depender da regi" & ChrW(227) & "o"
    Verificar Util_TentarData("2027-04-01", d), "01w ""2027-04-01"""
    VerificarIgualTexto Rtc_TextoData(d), "01/04/2027", "01x aaaa-mm-dd"
    Verificar Util_TentarData("2027-04-01 10:30:00", d), "01y ISO com hora"
    Verificar Util_TentarData("1/4/2027", d), "01z d/m/aaaa"
    VerificarIgualTexto Rtc_TextoData(d), "01/04/2027", "01aa 1/4/2027 = 01/04/2027"
    Verificar Util_TentarData("46388", d), "01ab serial como texto (coluna mista lida por ADO)"
    VerificarIgualTexto Rtc_TextoData(d), "01/01/2027", "01ac ""46388"" = 01/01/2027"
    Verificar Not Util_TentarData("31/02/2027", d), "01ad 31/02/2027 n" & ChrW(227) & "o " & ChrW(233) & " data"
    Verificar Not Util_TentarData("13/13/2027", d), "01ae m" & ChrW(234) & "s 13 n" & ChrW(227) & "o " & ChrW(233) & " data"
    Verificar Not Util_TentarData("", d), "01af texto vazio"
    Verificar Not Util_TentarData("abc", d), "01ag ""abc"""
    Verificar Not Util_TentarData(Empty, d), "01ah Empty"
    Verificar Not Util_TentarData(Null, d), "01ai Null"
    Verificar Not Util_TentarData(CVErr(2042), d), "01aj erro de c" & ChrW(233) & "lula"
    Verificar Not Util_TentarData(0#, d), "01ak serial 0"
    Verificar Not Util_TentarData(-5#, d), "01al serial negativo"
    Verificar Not Util_TentarData("27/04", d), "01am dia e m" & ChrW(234) & "s sem ano"
End Sub

' ==============================================================================
' 02: mod_PricingSchema2027
' ==============================================================================
Private Sub Test_02_Schema()
    Dim ufs As Variant
    Dim u As Variant
    Dim vistos As Object

    TstLog "--- 02 mod_PricingSchema2027 ---"
    VerificarIgualTexto REGIME_RTC, "RTC_2027", "02a REGIME_RTC"
    VerificarIgualTexto Rtc_TextoData(DATA_INICIO_RTC), "01/01/2027", "02b DATA_INICIO_RTC"
    VerificarIgualTexto MODO_PRECO_NF_CAIXA, "PRECO_NF_CAIXA", "02c MODO_PRECO_NF_CAIXA"
    VerificarIgualTexto MODO_PRECO_NF_UNITARIO, "PRECO_NF_UNITARIO", "02d MODO_PRECO_NF_UNITARIO"
    VerificarIgualTexto Modo2027_Normalizar(MODO_PRECO_BASE_CAIXA), MODO_PRECO_NF_CAIXA, "02e MODO_PRECO_BASE_CAIXA -> NF_CAIXA"
    VerificarIgualTexto Modo2027_Normalizar(MODO_PRECO_BASE_UNITARIO), MODO_PRECO_NF_UNITARIO, "02f MODO_PRECO_BASE_UNITARIO -> NF_UNITARIO"
    VerificarIgualTexto Modo2027_Normalizar(MODO_MARGEM_BRUTA), MODO_MARGEM_BRUTA, "02g margem n" & ChrW(227) & "o muda"
    Verificar ModoValido2027(MODO_PRECO_NF_CAIXA) And ModoValido2027(MODO_PRECO_FINAL_CAIXA) And Not ModoValido2027(MODO_PRECO_BASE_CAIXA) And Not ModoValido2027("X"), _
              "02h modos v" & ChrW(225) & "lidos de 2027 (o Pre" & ChrW(231) & "o Base " & ChrW(233) & " inv" & ChrW(225) & "lido)"
    VerificarIgualTexto ModoPorColuna2027(Col_PrecoNFCaixa()), MODO_PRECO_NF_CAIXA, "02i coluna Pre" & ChrW(231) & "o NF Caixa -> modo"
    VerificarIgualTexto ModoPorColuna2027(Col_PrecoNFUnitario()), MODO_PRECO_NF_UNITARIO, "02j coluna Pre" & ChrW(231) & "o NF Unit" & ChrW(225) & "rio -> modo"
    VerificarIgualTexto ModoPorColuna2027(Col_MargemBruta()), MODO_MARGEM_BRUTA, "02k coluna Margem -> modo"
    VerificarIgualTexto ModoPorColuna2027(Col_PrecoBaseCaixa()), vbNullString, "02l coluna Pre" & ChrW(231) & "o Base n" & ChrW(227) & "o " & ChrW(233) & " " & ChrW(226) & "ncora em 2027"
    VerificarIgualTexto ColunaAncoraDoModo2027(MODO_PRECO_NF_UNITARIO), Col_PrecoNFUnitario(), "02m modo -> coluna"
    Verificar UBound(TodosOsModos2027()) - LBound(TodosOsModos2027()) + 1 = 5, "02n cinco modos"
    VerificarIgualTexto Col_CBSIBS(), "CBS/IBS", "02o Col_CBSIBS"
    VerificarIgualTexto Col_PrecoNFCaixa(), "Pre" & ChrW(231) & "o NF Caixa", "02p Col_PrecoNFCaixa"
    VerificarIgualTexto Col_PrecoNFUnitario(), "Pre" & ChrW(231) & "o NF Unit" & ChrW(225) & "rio", "02q Col_PrecoNFUnitario"

    ufs = Array("RO", "AC", "AM", "RR", "PA", "AP", "TO", "MA", "PI", "CE", "RN", "PB", "PE", "AL", "SE", "BA", "MG", "ES", "RJ", "SP", _
                "PR", "SC", "RS", "MS", "MT", "GO", "DF")
    Set vistos = CreateObject("Scripting.Dictionary")
    For Each u In ufs
        If Len(Ibge_CodigoUF(CStr(u))) = 2 Then vistos(Ibge_CodigoUF(CStr(u))) = True
    Next u
    Verificar UBound(ufs) - LBound(ufs) + 1 = 27 And vistos.Count = 27, "02r 27 UFs com c" & ChrW(243) & "digos IBGE diferentes (" & vistos.Count & ")"
    VerificarIgualTexto Ibge_CodigoUF("PR"), "41", "02s PR = 41"
    VerificarIgualTexto Ibge_CodigoUF(" sp "), "35", "02t SP = 35 (min" & ChrW(250) & "sculas e espa" & ChrW(231) & "os)"
    VerificarIgualTexto Ibge_CodigoUF("XX"), vbNullString, "02u UF desconhecida = vazio"
    Verificar Ibge_MunicipioValido("PR", "4106902"), "02v Curitiba " & ChrW(233) & " de PR"
    Verificar Not Ibge_MunicipioValido("PR", "3550308"), "02w S" & ChrW(227) & "o Paulo n" & ChrW(227) & "o " & ChrW(233) & " de PR"
    Verificar Not Ibge_MunicipioValido("PR", "41069"), "02x 5 d" & ChrW(237) & "gitos"
    Verificar Not Ibge_MunicipioValido("PR", "41069X2"), "02y letra no c" & ChrW(243) & "digo"
    Verificar Not Ibge_MunicipioValido("PR", ""), "02z vazio n" & ChrW(227) & "o " & ChrW(233) & " c" & ChrW(243) & "digo v" & ChrW(225) & "lido"
    Verificar Rtc_CodigoDoErro(vbObjectError + 1403) = 1403 And Rtc_CodigoDoErro(vbObjectError + 1407) = 1407, "02aa Rtc_CodigoDoErro 1403 e 1407"
    Verificar Rtc_CodigoDoErro(vbObjectError + 1408) = 0 And Rtc_CodigoDoErro(9) = 0 And Rtc_CodigoDoErro(vbObjectError + 1400) = 0, "02ab fora da faixa = 0"
    Verificar ALIQ_MAX_ICMS = 0.4 And ALIQ_MAX_IPI = 0.5 And ALIQ_MAX_ST = 0.5 And ALIQ_MAX_CBS = 0.3 And ALIQ_MAX_IBS = 0.3 And REDUCAO_MAX = 1, "02ac tetos do RF-05"
End Sub

' ==============================================================================
' Construção de casos (alíquotas -> clsProduto2027 -> uma linha calculada)
' ==============================================================================
Private Function NovoDTO(ByVal icms As Double, ByVal ipi As Double, ByVal st As Double, ByVal cbs As Double, _
                         Optional ByVal red As Double = 0#, Optional ByVal ibsUF As Double = 0.0005, _
                         Optional ByVal ibsMun As Double = 0.0005) As clsAliquotas2027DTO
    Dim dto As New clsAliquotas2027DTO

    dto.Chave = "T"
    dto.ICMS = icms: dto.IPI = ipi: dto.ST = st: dto.CBS = cbs
    dto.IBSUF = ibsUF: dto.IBSMun = ibsMun: dto.ReducaoIBSCBS = red
    Set NovoDTO = dto
End Function

Private Function Produto(ByVal dto As clsAliquotas2027DTO, Optional ByVal fator As Double = 1#) As clsProduto2027
    Dim p As New clsProduto2027

    p.Init dto
    p.AplicarOperacao fator
    Set Produto = p
End Function

' Resolve uma linha. Devolve um Dictionary com as grandezas da spec (R$ e frações).
Private Function Resolver(ByVal p As clsProduto2027, ByVal custo As Double, ByVal frete As Double, ByVal com As Double, _
                          ByVal ac As Double, ByVal outros As Double, ByVal modo As String, ByVal ancora As Double, _
                          Optional ByVal qtd As Double = 12#) As Object
    Dim r As Object
    Dim e As Double, pfc As Double, b As Double
    Dim limpar As Boolean
    Dim ok As Boolean

    Set r = CreateObject("Scripting.Dictionary")
    e = Calc2027_Encargos(frete, com, ac, outros, p)
    ok = Calc2027_PFCDaAncora(modo, ancora, custo, qtd, e, p.FatorPrecoNF, pfc, limpar)
    r("ok") = ok
    r("E") = e
    If Not ok Then
        Set Resolver = r
        Exit Function
    End If
    b = pfc * p.FatorPrecoNF
    r("PFC") = pfc
    r("PFU") = pfc / qtd
    r("PNC") = b
    r("PNU") = b / qtd
    r("T") = pfc * p.FatorValorSemIPIST
    r("V") = pfc * p.FatorValorLiquido
    r("B") = b
    r("G") = pfc * p.FatorBaseIPIST
    r("ICMS") = pfc * p.ICMS
    r("CBS") = pfc * p.CBS
    r("IBS") = pfc * p.IBS
    r("IBSUF") = pfc * p.IBSUF
    r("IBSMUN") = pfc * p.IBSMun
    r("IPI") = pfc * p.IPI
    r("ST") = pfc * p.ST
    r("COM") = com * b
    r("AC") = ac * b
    r("FRETE") = frete * pfc
    r("OUTROS") = outros * pfc
    r("M") = Calc2027_Margem(custo, e, pfc)
    r("MARG") = r("M") * pfc
    Set Resolver = r
End Function

' ==============================================================================
' 03: Critérios 1 a 4
' ==============================================================================
Private Sub Test_03_CasosDeOuro()
    Dim p As clsProduto2027
    Dim r As Object

    TstLog "--- 03 Crit" & ChrW(233) & "rios 1 a 4 (casos de ouro) ---"

    ' ---- Critério 1 -----------------------------------------------------------
    Set p = Produto(NovoDTO(0.12, 0#, 0#, 0.11))
    Set r = Resolver(p, 500#, 0.12, 0.05, 0#, 0#, MODO_MARGEM_BRUTA, 0.28)
    VerificarAprox p.FatorPrecoNF, 0.912079, TOL_FR, "C1 beta/D"
    VerificarAprox r("E"), 0.373525, TOL_FR, "C1 E"
    VerificarAprox p.CBS, 0.087129, TOL_FR, "C1 CBS_d"
    VerificarAprox p.IBS, 0.000792, TOL_FR, "C1 IBS_d"
    VerificarAprox p.CBSIBS, 0.087921, TOL_FR, "C1 coluna CBS/IBS"
    VerificarAprox p.D, 1#, TOL_FR, "C1 D = 1"
    VerificarAprox r("PFC"), 1443.1045, TOL_RS, "C1 PFC"
    VerificarAprox r("PFU"), 120.2587, TOL_RS, "C1 PFU"
    VerificarAprox r("PNC"), 1316.2256, TOL_RS, "C1 PNC"
    VerificarAprox r("PNU"), 109.6855, TOL_RS, "C1 PNU"
    VerificarAprox r("V"), 1143.0531, TOL_RS, "C1 V"
    VerificarAprox r("ICMS"), 173.1725, TOL_RS, "C1 ICMS"
    VerificarAprox r("CBS"), 125.7358, TOL_RS, "C1 CBS"
    VerificarAprox r("IBS"), 1.1431, TOL_RS, "C1 IBS"
    VerificarAprox r("IBSUF"), 0.5715, TOL_RS, "C1 IBS UF"
    VerificarAprox r("IBSMUN"), 0.5715, TOL_RS, "C1 IBS munic" & ChrW(237) & "pio"
    VerificarAprox r("COM"), 65.8113, TOL_RS, "C1 comiss" & ChrW(227) & "o"
    VerificarAprox r("FRETE"), 173.1725, TOL_RS, "C1 frete"
    VerificarAprox r("MARG"), 404.0693, TOL_RS, "C1 margem R$"
    VerificarAprox r("ST"), 0#, TOL_RS, "C1 ST"

    ' ---- Critério 2 e caso 2b ---------------------------------------------------
    Set p = Produto(NovoDTO(0.195, 0#, 0#, 0.112))
    Set r = Resolver(p, 315.975, 0.1, 0.05, 0.05, 0#, MODO_MARGEM_BRUTA, 0.3)
    VerificarAprox p.FatorPrecoNF, 0.91827, TOL_FR, "C2 beta/D"
    VerificarAprox r("E"), 0.468557, TOL_FR, "C2 E"
    VerificarAprox p.CBS, 0.081006, TOL_FR, "C2 CBS_d"
    VerificarAprox p.IBS, 0.000723, TOL_FR, "C2 IBS_d"
    VerificarAprox p.CBSIBS, 0.08173, TOL_FR, "C2 coluna CBS/IBS"
    VerificarAprox r("PFC"), 1365.2366, TOL_RS, "C2 PFC"
    VerificarAprox r("PFU"), 113.7697, TOL_RS, "C2 PFU"
    VerificarAprox r("PNC"), 1253.6564, TOL_RS, "C2 PNC"
    VerificarAprox r("PNU"), 104.4714, TOL_RS, "C2 PNU"
    VerificarAprox r("V"), 987.4353, TOL_RS, "C2 V"
    VerificarAprox r("ICMS"), 266.2211, TOL_RS, "C2 ICMS"
    VerificarAprox r("CBS"), 110.5928, TOL_RS, "C2 CBS"
    VerificarAprox r("IBS"), 0.9874, TOL_RS, "C2 IBS"
    VerificarAprox r("COM"), 62.6828, TOL_RS, "C2 comiss" & ChrW(227) & "o"
    VerificarAprox r("AC"), 62.6828, TOL_RS, "C2 acordo"
    VerificarAprox r("FRETE"), 136.5237, TOL_RS, "C2 frete"
    VerificarAprox r("MARG"), 409.571, TOL_RS, "C2 margem R$"
    Set r = Resolver(p, 319.995, 0.1, 0.05, 0.05, 0#, MODO_MARGEM_BRUTA, 0.3)
    VerificarAprox r("PFC"), 1382.6059, TOL_RS, "C2b PFC"
    VerificarAprox r("PNC"), 1269.6061, TOL_RS, "C2b PNC"
    VerificarAprox r("V"), 999.998, TOL_RS, "C2b V"
    VerificarAprox r("ICMS"), 269.6081, TOL_RS, "C2b ICMS"
    VerificarAprox r("CBS"), 111.9998, TOL_RS, "C2b CBS"
    VerificarAprox r("IBS"), 1#, TOL_RS, "C2b IBS"
    VerificarAprox r("COM"), 63.4803, TOL_RS, "C2b comiss" & ChrW(227) & "o"
    VerificarAprox r("AC"), 63.4803, TOL_RS, "C2b acordo"
    VerificarAprox r("FRETE"), 138.2606, TOL_RS, "C2b frete"
    VerificarAprox r("MARG"), 414.7818, TOL_RS, "C2b margem R$"

    ' ---- Critério 3 (ST 10%) ----------------------------------------------------
    Set p = Produto(NovoDTO(0.12, 0#, 0.1, 0.11))
    Set r = Resolver(p, 500#, 0.12, 0.05, 0#, 0#, MODO_MARGEM_BRUTA, 0.28)
    VerificarAprox p.Beta, 0.912079, TOL_FR, "C3 beta"
    VerificarAprox p.Gamma, 0.90009, TOL_FR, "C3 gamma"
    VerificarAprox p.D, 1.090009, TOL_FR, "C3 D"
    VerificarAprox p.ST, 0.082576, TOL_FR, "C3 ST_d"
    VerificarAprox p.ICMS, 0.110091, TOL_FR, "C3 ICMS_d"
    VerificarAprox p.CBS, 0.079934, TOL_FR, "C3 CBS_d"
    VerificarAprox p.IBS, 0.000727, TOL_FR, "C3 IBS_d"
    VerificarAprox p.FatorPrecoNF, 0.836763, TOL_FR, "C3 beta/D"
    VerificarAprox r("E"), 0.435166, TOL_FR, "C3 E"
    VerificarAprox r("PFC"), 1755.4083, TOL_RS, "C3 PFC"
    VerificarAprox r("PFU"), 146.284, TOL_RS, "C3 PFU"
    VerificarAprox r("PNC"), 1468.8607, TOL_RS, "C3 PNC"
    VerificarAprox r("PNU"), 122.4051, TOL_RS, "C3 PNU"
    VerificarAprox r("T"), 1610.453, TOL_RS, "C3 T"
    VerificarAprox r("V"), 1275.6063, TOL_RS, "C3 V"
    VerificarAprox r("G"), 1449.5527, TOL_RS, "C3 G (base IPI/ST)"
    VerificarAprox r("ICMS"), 193.2544, TOL_RS, "C3 ICMS"
    VerificarAprox r("CBS"), 140.3167, TOL_RS, "C3 CBS"
    VerificarAprox r("IBS"), 1.2756, TOL_RS, "C3 IBS"
    VerificarAprox r("ST"), 144.9553, TOL_RS, "C3 ST (10% de G)"
    VerificarAprox r("COM"), 73.443, TOL_RS, "C3 comiss" & ChrW(227) & "o (5% de B)"
    VerificarAprox r("FRETE"), 210.649, TOL_RS, "C3 frete"
    VerificarAprox r("MARG"), 491.5143, TOL_RS, "C3 margem R$"

    ' ---- Critério 3B (IPI 5% e ST 10%) -------------------------------------------
    Set p = Produto(NovoDTO(0.12, 0.05, 0.1, 0.11))
    Set r = Resolver(p, 500#, 0.12, 0.05, 0#, 0#, MODO_MARGEM_BRUTA, 0.28)
    VerificarAprox p.Gamma, 0.90009, TOL_FR, "C3B gamma"
    VerificarAprox p.D, 1.135014, TOL_FR, "C3B D"
    VerificarAprox p.ICMS, 0.105726, TOL_FR, "C3B ICMS_d"
    VerificarAprox p.CBS, 0.076764, TOL_FR, "C3B CBS_d"
    VerificarAprox p.IBS, 0.000698, TOL_FR, "C3B IBS_d"
    VerificarAprox p.IPI, 0.039651, TOL_FR, "C3B IPI_d"
    VerificarAprox p.ST, 0.079302, TOL_FR, "C3B ST_d"
    VerificarAprox p.FatorPrecoNF, 0.803584, TOL_FR, "C3B beta/D"
    VerificarAprox r("E"), 0.46232, TOL_FR, "C3B E"
    VerificarAprox r("PFC"), 1940.394, TOL_RS, "C3B PFC"
    VerificarAprox r("PFU"), 161.6995, TOL_RS, "C3B PFU"
    VerificarAprox r("PNC"), 1559.2705, TOL_RS, "C3B PNC"
    VerificarAprox r("PNU"), 129.9392, TOL_RS, "C3B PNU"
    VerificarAprox r("T"), 1709.5779, TOL_RS, "C3B T"
    VerificarAprox r("V"), 1354.1211, TOL_RS, "C3B V"
    VerificarAprox r("G"), 1538.774, TOL_RS, "C3B G"
    VerificarAprox r("ICMS"), 205.1494, TOL_RS, "C3B ICMS"
    VerificarAprox r("CBS"), 148.9533, TOL_RS, "C3B CBS"
    VerificarAprox r("IBS"), 1.3541, TOL_RS, "C3B IBS"
    VerificarAprox r("IPI"), 76.9387, TOL_RS, "C3B IPI"
    VerificarAprox r("ST"), 153.8774, TOL_RS, "C3B ST"
    VerificarAprox r("COM"), 77.9635, TOL_RS, "C3B comiss" & ChrW(227) & "o"
    VerificarAprox r("FRETE"), 232.8473, TOL_RS, "C3B frete"
    VerificarAprox r("MARG"), 543.3103, TOL_RS, "C3B margem R$"

    ' ---- Critério 3C (planilha 5) ------------------------------------------------
    Set p = Produto(NovoDTO(0.195, 0.05, 0.1, 0.112))
    Set r = Resolver(p, 319.995, 0.1, 0.05, 0.05, 0#, MODO_MARGEM_BRUTA, 0.3)
    VerificarAprox p.Beta, 0.91827, TOL_FR, "C3C beta"
    VerificarAprox p.Gamma, 0.898473, TOL_FR, "C3C gamma"
    VerificarAprox p.D, 1.134771, TOL_FR, "C3C D"
    VerificarAprox p.ICMS, 0.171841, TOL_FR, "C3C coluna ICMS"
    VerificarAprox p.CBSIBS, 0.072023, TOL_FR, "C3C coluna CBS/IBS"
    VerificarAprox p.IPI, 0.039588, TOL_FR, "C3C coluna IPI"
    VerificarAprox p.ST, 0.079177, TOL_FR, "C3C coluna ICMS ST"
    VerificarAprox p.FatorPrecoNF, 0.809212, TOL_FR, "C3C beta/D"
    VerificarAprox r("PFC"), 2045.3484, TOL_RS, "C3C PFC"
    VerificarAprox r("PNC"), 1655.1209, TOL_RS, "C3C PNC"
    VerificarAprox r("T"), 1802.4329, TOL_RS, "C3C T"
    VerificarAprox r("V"), 1303.6464, TOL_RS, "C3C V"
    VerificarAprox r("G"), 1619.4366, TOL_RS, "C3C G (N5)"
    VerificarAprox r("B") - r("G"), 35.6843, TOL_RS, "C3C parcela de CBS/IBS no ICMS (O5)"
    VerificarAprox r("ICMS"), 351.4744, TOL_RS, "C3C ICMS"
    VerificarAprox r("CBS") + r("IBS"), 147.312, TOL_RS, "C3C CBS + IBS"
    VerificarAprox r("IPI"), 80.9718, TOL_RS, "C3C IPI"
    VerificarAprox r("ST"), 161.9437, TOL_RS, "C3C ST"
    VerificarAprox r("COM"), 82.756, TOL_RS, "C3C comiss" & ChrW(227) & "o"
    VerificarAprox r("AC"), 82.756, TOL_RS, "C3C acordo"
    VerificarAprox r("FRETE"), 204.5348, TOL_RS, "C3C frete"
    VerificarAprox r("MARG"), 613.6045, TOL_RS, "C3C margem R$"

    ' ---- Critério 3D (exemplo do usuário) ----------------------------------------
    ' Âncora PFC = 1264,77 + 110,80 = 1375,57. O G exato do exemplo é 1000/(1 - 0,12) = 1136,3636
    ' (a spec escreve 1.136,36 e o PFC arredondado a duas casas desloca G em 0,0015).
    Set p = Produto(NovoDTO(0.12, 0.0975, 0#, 0.112))
    Set r = Resolver(p, 1#, 0#, 0#, 0#, 0#, MODO_PRECO_FINAL_CAIXA, 1375.57)
    Verificar r("ok"), "C3D PFC aceito como " & ChrW(226) & "ncora"
    VerificarAprox r("V"), 1000#, TOL_RS, "C3D V = 1.000,00"
    VerificarAprox r("G"), 1000# / (1# - 0.12), TOL_RS, "C3D G = V/(1 - icms) = 1.136,36"
    VerificarAprox r("IPI"), 110.8, TOL_RS, "C3D IPI = 110,80"
    VerificarAprox r("ICMS"), 151.77, TOL_RS, "C3D ICMS = 151,77"
    VerificarAprox r("T"), 1264.77, TOL_RS, "C3D T = 1.264,77"
    VerificarAprox r("B"), 1151.77, TOL_RS, "C3D B = 1.151,77"
    VerificarAprox r("B") - r("G"), 15.41, TOL_RS, "C3D parcela = 15,41"

    ' ---- Critério 4 (referência SEFA-PR) -----------------------------------------
    Set p = Produto(NovoDTO(0.12, 0#, 0#, 0.087))
    Set r = Resolver(p, 1#, 0#, 0#, 0#, 0#, MODO_PRECO_FINAL_CAIXA, 123.6364)
    VerificarAprox r("V"), 100#, TOL_RS, "C4 V = 100,00"
    VerificarAprox r("ICMS"), 14.84, TOL_RS, "C4 ICMS = 14,84"
    VerificarAprox r("CBS"), 8.7, TOL_RS, "C4 CBS = 8,70"
    VerificarAprox r("IBS"), 0.1, TOL_RS, "C4 IBS = 0,10"
End Sub

' ==============================================================================
' 04: Critério 5 (ida e volta multidirecional)
' ==============================================================================
Private Sub Test_04_IdaEVolta()
    Dim casos As Variant
    Dim modos As Variant
    Dim i As Long, j As Long
    Dim p As clsProduto2027
    Dim r0 As Object, r1 As Object
    Dim ancora As Double
    Dim modo As String
    Dim nome As String
    Dim dif As Double, k As Variant

    TstLog "--- 04 Crit" & ChrW(233) & "rio 5 (ida e volta) ---"
    casos = Array(Array("1", 0.12, 0#, 0#), Array("3", 0.12, 0#, 0.1), Array("3B", 0.12, 0.05, 0.1))
    modos = TodosOsModos2027()

    For i = 0 To UBound(casos)
        Set p = Produto(NovoDTO(CDbl(casos(i)(1)), CDbl(casos(i)(2)), CDbl(casos(i)(3)), 0.11))
        Set r0 = Resolver(p, 500#, 0.12, 0.05, 0.03, 0.02, MODO_MARGEM_BRUTA, 0.28)
        For j = LBound(modos) To UBound(modos)
            modo = CStr(modos(j))
            Select Case modo
                Case MODO_MARGEM_BRUTA:         ancora = 0.28
                Case MODO_PRECO_FINAL_CAIXA:    ancora = r0("PFC")
                Case MODO_PRECO_FINAL_UNITARIO: ancora = r0("PFU")
                Case MODO_PRECO_NF_CAIXA:       ancora = r0("PNC")
                Case MODO_PRECO_NF_UNITARIO:    ancora = r0("PNU")
            End Select
            Set r1 = Resolver(p, 500#, 0.12, 0.05, 0.03, 0.02, modo, ancora)
            nome = "C5 caso " & CStr(casos(i)(0)) & " modo " & modo
            Verificar r1("ok"), nome & ": calculou"
            VerificarAprox r1("M"), 0.28, 0.000000001, nome & ": margem volta a 28%"
            dif = 0#
            For Each k In Array("PFC", "PFU", "PNC", "PNU", "ICMS", "CBS", "IBS", "IPI", "ST", "COM", "AC", "FRETE", "OUTROS")
                If Abs(r1(k) - r0(k)) > dif Then dif = Abs(r1(k) - r0(k))
            Next k
            VerificarAprox dif, 0#, 0.000000001, nome & ": demais colunas iguais (maior diferen" & ChrW(231) & "a " & Num(dif) & ")"
        Next j
    Next i
End Sub

' ==============================================================================
' 05: Critérios 6 (bases dos encargos) e 7 (conferência da NF)
' ==============================================================================
Private Sub Test_05_BasesENF()
    Dim cenarios As Variant
    Dim i As Long
    Dim dto As clsAliquotas2027DTO
    Dim p As clsProduto2027
    Dim r As Object
    Dim nome As String
    Dim custo As Double, fr As Double, co As Double, ac As Double, ou As Double
    Dim k As Double
    Dim pfc As Double, e As Double, qtd As Double

    TstLog "--- 05 Crit" & ChrW(233) & "rios 6 e 7 ---"
    ' icms, ipi, st, cbs, fator, red, custo, frete, comissao, acordo, outros, margem
    cenarios = Array( _
        Array("1", 0.12, 0#, 0#, 0.11, 1#, 0#, 500#, 0.12, 0.05, 0#, 0#, 0.28), _
        Array("2", 0.195, 0#, 0#, 0.112, 1#, 0#, 315.975, 0.1, 0.05, 0.05, 0#, 0.3), _
        Array("3B", 0.12, 0.05, 0.1, 0.11, 1#, 0#, 500#, 0.12, 0.05, 0.02, 0.01, 0.28), _
        Array("3C", 0.195, 0.05, 0.1, 0.112, 1#, 0#, 319.995, 0.1, 0.05, 0.05, 0.015, 0.3), _
        Array("fator", 0.18, 0.0975, 0.2, 0.113, 0.5, 0.6, 120#, 0.03, 0.04, 0.02, 0.01, 0.2))

    For i = 0 To UBound(cenarios)
        Set dto = NovoDTO(CDbl(cenarios(i)(1)), CDbl(cenarios(i)(2)), CDbl(cenarios(i)(3)), CDbl(cenarios(i)(4)), CDbl(cenarios(i)(6)))
        Set p = Produto(dto, CDbl(cenarios(i)(5)))
        custo = cenarios(i)(7): fr = cenarios(i)(8): co = cenarios(i)(9): ac = cenarios(i)(10): ou = cenarios(i)(11)
        Set r = Resolver(p, custo, fr, co, ac, ou, MODO_MARGEM_BRUTA, CDbl(cenarios(i)(12)))
        nome = "caso " & CStr(cenarios(i)(0))
        pfc = r("PFC"): e = r("E"): qtd = 12#
        k = p.K

        ' Critério 6 (< 1E-12)
        VerificarAprox r("COM") / r("B"), co, 0.000000000001, "C6 " & nome & ": comiss" & ChrW(227) & "o / B = c"
        VerificarAprox r("AC") / r("B"), ac, 0.000000000001, "C6 " & nome & ": acordo / B = a"
        VerificarAprox r("FRETE") / pfc, fr, 0.000000000001, "C6 " & nome & ": frete / PFC = f"
        VerificarAprox r("OUTROS") / pfc, ou, 0.000000000001, "C6 " & nome & ": outros / PFC = o"
        VerificarAprox r("M"), 1# - e - custo / pfc, 0.000000000001, "C6 " & nome & ": M = 1 - E - Custo/PFC"
        VerificarAprox r("M"), 1# - e - (custo / qtd) / r("PFU"), 0.000000001, "C6 " & nome & ": M = 1 - E - Custo_un/PFU"
        VerificarAprox r("M"), CDbl(cenarios(i)(12)), 0.000000000001, "C6 " & nome & ": M volta " & ChrW(224) & " margem pedida"

        ' Critério 7 (< 1E-9)
        VerificarAprox r("V") + r("ICMS") + r("CBS") + r("IBS"), r("T"), 0.000000001, "C7 " & nome & ": V + ICMS + CBS + IBS = T"
        VerificarAprox r("T") + r("IPI") + r("ST"), pfc, 0.000000001, "C7 " & nome & ": T + IPI + ST = PFC"
        VerificarAprox r("V") + r("ICMS"), r("PNC"), 0.000000001, "C7 " & nome & ": V + ICMS = B = PNC"
        VerificarAprox r("PNC") + r("IPI") + r("ST") + r("CBS") + r("IBS"), pfc, 0.000000001, "C7 " & nome & ": PNC + IPI + ST + CBS + IBS = PFC"
        VerificarAprox r("CBS") / r("V"), dto.CBS * (1# - dto.ReducaoIBSCBS) * p.Fator, 0.000000001, "C7 " & nome & ": CBS / V = cbs*"
        VerificarAprox r("ICMS") / r("T"), dto.ICMS * p.Fator, 0.000000001, "C7 " & nome & ": ICMS / T = icms*"
        VerificarAprox r("G"), r("V") / (1# - dto.ICMS * p.Fator), 0.000000001, "C7 " & nome & ": G = V/(1 - icms*)"
        VerificarAprox r("G"), r("T") / k, 0.000000001, "C7 " & nome & ": G = T/K"
        VerificarAprox r("B") - r("G"), r("ICMS") * (k - 1#) / k, 0.000000001, "C7 " & nome & ": B - G = ICMS (K-1)/K"
        If dto.IPI > 0 Then VerificarAprox r("IPI") / r("G"), dto.IPI * p.Fator, 0.000000001, "C7 " & nome & ": IPI / G = ipi*"
        If dto.ST > 0 Then VerificarAprox r("ST") / r("G"), dto.ST * p.Fator, 0.000000001, "C7 " & nome & ": ST / G = st*"
        VerificarAprox p.FatorPrecoNF, 1# - p.CBS - p.IBS - p.IPI - p.ST, 0.000000000001, "C7 " & nome & ": beta/D = 1 - CBS_d - IBS_d - IPI_d - ST_d"
    Next i
End Sub

' ==============================================================================
' 06: Critério 8 (fator, redução, calc_cbs, calc_ipi)
' ==============================================================================
Private Sub Test_06_FatorEReducao()
    Dim p As clsProduto2027
    Dim r As Object, r3 As Object
    Dim dto As clsAliquotas2027DTO

    TstLog "--- 06 Crit" & ChrW(233) & "rio 8 ---"

    Set p = Produto(NovoDTO(0.12, 0#, 0#, 0.11), 0.5)
    Set r = Resolver(p, 500#, 0.12, 0.05, 0#, 0#, MODO_MARGEM_BRUTA, 0.28)
    VerificarAprox p.FatorPrecoNF, 0.950573, TOL_FR, "C8 fator 0,5: beta/D"
    VerificarAprox r("PFC"), 1128.5547, TOL_RS, "C8 fator 0,5: PFC"
    VerificarAprox r("PNC"), 1072.7739, TOL_RS, "C8 fator 0,5: PNC"
    VerificarAprox r("ICMS"), 67.7133, TOL_RS, "C8 fator 0,5: ICMS"
    VerificarAprox r("CBS"), 55.2783, TOL_RS, "C8 fator 0,5: CBS"
    VerificarAprox r("IBS"), 0.5025, TOL_RS, "C8 fator 0,5: IBS"
    VerificarAprox r("MARG"), 315.9953, TOL_RS, "C8 fator 0,5: margem R$"

    Set p = Produto(NovoDTO(0.12, 0#, 0#, 0.11, 0.6))
    Set r = Resolver(p, 500#, 0.12, 0.05, 0#, 0#, MODO_MARGEM_BRUTA, 0.28)
    VerificarAprox r("PFC"), 1267.557, TOL_RS, "C8 redu" & ChrW(231) & ChrW(227) & "o 0,6: PFC"
    VerificarAprox r("PNC"), 1220.1364, TOL_RS, "C8 redu" & ChrW(231) & ChrW(227) & "o 0,6: PNC"
    VerificarAprox r("CBS"), 46.9933, TOL_RS, "C8 redu" & ChrW(231) & ChrW(227) & "o 0,6: CBS"
    VerificarAprox r("IBS"), 0.4272, TOL_RS, "C8 redu" & ChrW(231) & ChrW(227) & "o 0,6: IBS"
    VerificarAprox r("MARG"), 354.9159, TOL_RS, "C8 redu" & ChrW(231) & ChrW(227) & "o 0,6: margem R$"
    VerificarAprox r("CBS") / r("V"), 0.044, 0.000000001, "C8 redu" & ChrW(231) & ChrW(227) & "o 0,6: cbs* = 0,044"

    Set p = Produto(NovoDTO(0.12, 0#, 0#, 0.11, 1#))
    Set r = Resolver(p, 500#, 0.12, 0.05, 0#, 0#, MODO_MARGEM_BRUTA, 0.28)
    VerificarAprox p.CBSIBS, 0#, 0.000000000001, "C8 redu" & ChrW(231) & ChrW(227) & "o 1: sem CBS nem IBS"
    VerificarAprox p.FatorPrecoNF, 1#, 0.000000000001, "C8 redu" & ChrW(231) & ChrW(227) & "o 1: beta/D = 1"

    Set dto = NovoDTO(0.12, 0#, 0#, 0.11)
    dto.CalcCBS = False
    Set p = Produto(dto)
    VerificarAprox p.CBS, 0#, 0.000000000001, "C8 calc_cbs = N" & ChrW(227) & "o: CBS_d = 0"
    VerificarAprox p.CBSIBS, p.IBS, 0.000000000001, "C8 calc_cbs = N" & ChrW(227) & "o: a coluna CBS/IBS fica s" & ChrW(243) & " com o IBS"
    Verificar p.IBS > 0, "C8 calc_cbs = N" & ChrW(227) & "o: o IBS continua"

    Set dto = NovoDTO(0.12, 0.05, 0.1, 0.11)
    dto.CalcIPI = False
    Set p = Produto(dto)
    Set r = Resolver(p, 500#, 0.12, 0.05, 0#, 0#, MODO_MARGEM_BRUTA, 0.28)
    Set r3 = Resolver(Produto(NovoDTO(0.12, 0#, 0.1, 0.11)), 500#, 0.12, 0.05, 0#, 0#, MODO_MARGEM_BRUTA, 0.28)
    VerificarAprox p.IPI, 0#, 0.000000000001, "C8 calc_ipi = N" & ChrW(227) & "o no caso 3B: coluna IPI = 0"
    VerificarAprox r("PFC"), r3("PFC"), 0.000000001, "C8 calc_ipi = N" & ChrW(227) & "o: resultado do caso 3 (PFC)"
    VerificarAprox r("PFC"), 1755.4083, TOL_RS, "C8 calc_ipi = N" & ChrW(227) & "o: PFC 1.755,4083"
    VerificarAprox p.IPIFora, 0.05, 0.000000000001, "C8 calc_ipi = N" & ChrW(227) & "o: IPIF continua 0,05 (informativo)"

    Set dto = NovoDTO(0.12, 0.05, 0.1, 0.11)
    dto.CalcICMS = False: dto.CalcST = False
    Set p = Produto(dto)
    VerificarAprox p.ICMS, 0#, 0.000000000001, "C8 calc_icms = N" & ChrW(227) & "o: ICMS_d = 0"
    VerificarAprox p.ST, 0#, 0.000000000001, "C8 calc_st = N" & ChrW(227) & "o: ST_d = 0"
    VerificarAprox p.STFora, 0.1, 0.000000000001, "C8 calc_st = N" & ChrW(227) & "o: STF continua 0,10"

    Set p = Produto(NovoDTO(0.12, 0.05, 0.1, 0.11), 0#)
    VerificarAprox p.TotalTributos, 0#, 0.000000000001, "C8 fator 0: nenhum tributo"
    VerificarAprox p.D, 1#, 0.000000000001, "C8 fator 0: D = 1"
    VerificarAprox p.FatorPrecoNF, 1#, 0.000000000001, "C8 fator 0: beta/D = 1"

    ' Regras de linha de Calc2027_PFCDaAncora
    Set p = Produto(NovoDTO(0.12, 0#, 0#, 0.11))
    Verificar Not Calc2027_PFCDaAncora(MODO_MARGEM_BRUTA, 0.95, 500#, 12#, 0.4, p.FatorPrecoNF, 0#), "C8 divisor <= 0: sem PFC"
    Verificar Not Calc2027_PFCDaAncora(MODO_MARGEM_BRUTA, 0.2, 0#, 12#, 0.4, p.FatorPrecoNF, 0#), "C8 custo 0: linha ignorada"
    Verificar Not Calc2027_PFCDaAncora(MODO_PRECO_FINAL_UNITARIO, 10#, 5#, 0#, 0.4, p.FatorPrecoNF, 0#), "C8 Qtd 0 em modo unit" & ChrW(225) & "rio: ignorada"
    Verificar Not Calc2027_PFCDaAncora(MODO_PRECO_FINAL_CAIXA, -5#, 5#, 12#, 0.4, p.FatorPrecoNF, 0#), "C8 PFC negativo: sem PFC"
    Verificar Not Calc2027_PFCDaAncora("X", 1#, 5#, 12#, 0.4, p.FatorPrecoNF, 0#), "C8 modo desconhecido"
    Call VerificarLimpar(MODO_MARGEM_BRUTA, 0.95, 500#, 12#, 0.4, p.FatorPrecoNF, True, "C8 divisor <= 0: derivadas limpas")
    Call VerificarLimpar(MODO_PRECO_FINAL_CAIXA, -5#, 5#, 12#, 0.4, p.FatorPrecoNF, True, "C8 PFC negativo: derivadas limpas")
    Call VerificarLimpar(MODO_MARGEM_BRUTA, 0.2, 0#, 12#, 0.4, p.FatorPrecoNF, False, "C8 custo 0: nada " & ChrW(233) & " limpo")
    Call VerificarLimpar(MODO_PRECO_FINAL_UNITARIO, 10#, 5#, 0#, 0.4, p.FatorPrecoNF, False, "C8 Qtd 0: nada " & ChrW(233) & " limpo")
End Sub

Private Sub VerificarLimpar(ByVal modo As String, ByVal ancora As Double, ByVal custo As Double, ByVal qtd As Double, _
                            ByVal e As Double, ByVal fp As Double, ByVal esperado As Boolean, ByVal nome As String)
    Dim limpar As Boolean
    Dim pfc As Double

    Call Calc2027_PFCDaAncora(modo, ancora, custo, qtd, e, fp, pfc, limpar)
    Verificar limpar = esperado, nome
End Sub

' ==============================================================================
' Registros em memória (o que Ado_ConsultarRegistros devolveria)
' ==============================================================================
Private Function Reg(ParamArray pares() As Variant) As Object
    Dim d As Object
    Dim i As Long

    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbTextCompare
    For i = LBound(pares) To UBound(pares) Step 2
        d(CStr(pares(i))) = pares(i + 1)
    Next i
    Set Reg = d
End Function

Private Function Colecao(ParamArray itens() As Variant) As Collection
    Dim c As New Collection
    Dim i As Long

    For i = LBound(itens) To UBound(itens)
        c.Add itens(i)
    Next i
    Set Colecao = c
End Function

Private Function Dt(ByVal a As Long, ByVal m As Long, ByVal d As Long) As Date
    Dt = DateSerial(a, m, d)
End Function

' Regimes_Vigencia da fixture (o início de cada linha em formatos diferentes de propósito)
Private Function RegimesMem() As Collection
    Set RegimesMem = Colecao( _
        Reg("regime", "RTC_2027", "inicio_vigencia", Dt(2027, 1, 1), "fim_vigencia", Dt(2027, 3, 31), "aliquota_cbs", 0.11, "aliquota_ibs_uf", 0.0005, "aliquota_ibs_mun", 0.0005), _
        Reg("regime", "RTC_2027", "inicio_vigencia", 46478#, "fim_vigencia", Empty, "aliquota_cbs", 0.113, "aliquota_ibs_uf", 0.0005, "aliquota_ibs_mun", 0.0005), _
        Reg("regime", "OUTRO", "inicio_vigencia", Dt(2027, 1, 1), "fim_vigencia", Empty, "aliquota_cbs", 0.99, "aliquota_ibs_uf", 0.99, "aliquota_ibs_mun", 0.99))
End Function

Private Function IbsUFMem() As Collection
    Set IbsUFMem = Colecao(Reg("uf", "PR", "inicio_vigencia", Dt(2029, 1, 1), "fim_vigencia", Empty, "aliquota_ibs_uf", 0.0006))
End Function

Private Function IbsMunMem() As Collection
    Set IbsMunMem = Colecao( _
        Reg("cod_ibge", "4106902", "uf", "PR", "municipio", "Curitiba", "inicio_vigencia", Dt(2029, 1, 1), "fim_vigencia", Empty, "aliquota_ibs_mun", 0.0007), _
        Reg("cod_ibge", "4113700", "uf", "PR", "municipio", "Londrina", "inicio_vigencia", Dt(2029, 1, 1), "fim_vigencia", Empty, "aliquota_ibs_mun", 0.0009), _
        Reg("cod_ibge", 3550308#, "uf", "SP", "municipio", "Sao Paulo", "inicio_vigencia", Dt(2029, 1, 1), "fim_vigencia", Empty, "aliquota_ibs_mun", 0.001))
End Function

Private Function FedReg(ByVal sku As Variant, Optional ByVal ipi As Variant = 0#, Optional ByVal red As Variant = 0#, _
                        Optional ByVal calcCBS As String = "Sim", Optional ByVal calcIPI As String = "Sim") As Object
    Set FedReg = Reg("sku_codigo_produto", sku, "aliquota_pis", 1.65, "aliquota_cofins", 7.6, "aliquota_ipi", ipi, _
                     "reducao_ibs_cbs", red, "cclass_trib", Empty, "calc_icms", "Sim", "calc_pis_cofins", "Sim", _
                     "calc_ipi", calcIPI, "calc_st", "Sim", "calc_cbs", calcCBS, "calc_ibs", "Sim")
End Function

Private Function MatReg(ByVal uf As String, ByVal sku As Variant, Optional ByVal icms As Variant = 0.12, _
                        Optional ByVal st As Variant = Empty, Optional ByVal stRtc As Variant = Empty) As Object
    Set MatReg = Reg("uf_destino", uf, "sku_codigo_produto", sku, "aliquota_icms", icms, "aliquota_st", st, "aliquota_st_rtc", stRtc)
End Function

Private Function FederaisMem() As Collection
    Set FederaisMem = Colecao(FedReg(27001#), FedReg(27002#, , 0.6), FedReg(27004#, , , "N" & ChrW(227) & "o"), _
                              FedReg(27006#, 0.05, , , "N" & ChrW(227) & "o"), FedReg(27008#), FedReg(27009#, 0.05), FedReg(27090#))
End Function

Private Function MatrizMem() As Collection
    Set MatrizMem = Colecao(MatReg("PR", 27001#), MatReg("PR", 27002#), MatReg("PR", 27004#), MatReg("PR", 27006#), _
                            MatReg("PR", 27008#, 0.12, 0.1, 0.07), MatReg("PR", 27009#, 0.12, 0.1), MatReg("PR", 27091#), _
                            MatReg("SP", 27001#, 0.18))
End Function

' Resultado de Impostos2027_Montar sobre a fixture em memória.
Private Function Montar(ByVal uf As String, ByVal ibge As String, ByVal data As Date, ByRef errNum As Long, _
                        ByRef errDesc As String, Optional ByVal regimes As Collection, Optional ByVal federais As Collection, _
                        Optional ByVal matriz As Collection) As Object
    Dim res As Object

    If regimes Is Nothing Then Set regimes = RegimesMem()
    If federais Is Nothing Then Set federais = FederaisMem()
    If matriz Is Nothing Then Set matriz = MatrizMem()
    errNum = 0: errDesc = vbNullString
    On Error Resume Next
    Set res = Impostos2027_Montar(regimes, IbsUFMem(), IbsMunMem(), matriz, federais, uf, ibge, data)
    errNum = Err.Number: errDesc = Err.Description
    Err.Clear
    On Error GoTo 0
    Set Montar = res
End Function

' ==============================================================================
' 07: Critério 9 em memória (vigência)
' ==============================================================================
Private Sub Test_07_VigenciaEmMemoria()
    Dim res As Object
    Dim errNum As Long, errDesc As String
    Dim regs As Collection
    Dim regime As clsRegime2027DTO

    TstLog "--- 07 Crit" & ChrW(233) & "rio 9 (vig" & ChrW(234) & "ncia, em mem" & ChrW(243) & "ria) ---"

    Set res = Montar("PR", "", Dt(2026, 12, 31), errNum, errDesc)
    VerificarErro errNum, errDesc, 1401, "demonstrativo de 2026", "C9 31/12/2026 -> 1401 (orienta o uso do demonstrativo de 2026)"

    Set res = Montar("PR", "", Dt(2027, 1, 1), errNum, errDesc)
    Verificar errNum = 0, "C9 01/01/2027: sem erro (" & errDesc & ")"
    If errNum = 0 Then VerificarAprox res("27001").CBS, 0.11, 0.000000000001, "C9 01/01/2027: linha 1 (CBS 0,11)"

    Set res = Montar("PR", "", Dt(2027, 3, 31), errNum, errDesc)
    If errNum = 0 Then VerificarAprox res("27001").CBS, 0.11, 0.000000000001, "C9 31/03/2027: ainda a linha 1 (fim inclusive)"

    Set res = Montar("PR", "", Dt(2027, 4, 1), errNum, errDesc)
    Verificar errNum = 0, "C9 01/04/2027: sem erro (" & errDesc & ")"
    If errNum = 0 Then VerificarAprox res("27001").CBS, 0.113, 0.000000000001, "C9 01/04/2027: linha 2 (CBS 0,113)"

    ' a linha do regime "OUTRO" (CBS 0,99) nunca vale
    Set res = Montar("PR", "", Dt(2028, 6, 1), errNum, errDesc)
    If errNum = 0 Then VerificarAprox res("27001").CBS, 0.113, 0.000000000001, "C9 regime OUTRO " & ChrW(233) & " ignorado"

    ' sobreposição: uma terceira linha cobre 01/07/2027 junto com a 2ª
    Set regs = RegimesMem()
    regs.Add Reg("regime", "RTC_2027", "inicio_vigencia", Dt(2027, 6, 1), "fim_vigencia", Dt(2027, 12, 31), "aliquota_cbs", 0.12, _
                 "aliquota_ibs_uf", 0.0005, "aliquota_ibs_mun", 0.0005)
    Set res = Montar("PR", "", Dt(2027, 7, 1), errNum, errDesc, regs)
    VerificarErro errNum, errDesc, 1405, "", "C9 duas linhas cobrem 01/07/2027 -> 1405"
    Set res = Montar("PR", "", Dt(2027, 5, 1), errNum, errDesc, regs)
    Verificar errNum = 0, "C9 01/05/2027 n" & ChrW(227) & "o " & ChrW(233) & " coberto pela linha nova: sem erro"

    ' nenhuma linha cobre a data
    Set regs = Colecao(Reg("regime", "RTC_2027", "inicio_vigencia", Dt(2028, 1, 1), "fim_vigencia", Empty, "aliquota_cbs", 0.11, _
                           "aliquota_ibs_uf", 0.0005, "aliquota_ibs_mun", 0.0005))
    Set res = Montar("PR", "", Dt(2027, 6, 1), errNum, errDesc, regs)
    VerificarErro errNum, errDesc, 1401, "Nenhuma linha", "C9 nenhuma linha cobre a data -> 1401"

    ' fim anterior ao início
    Set regs = Colecao(Reg("regime", "RTC_2027", "inicio_vigencia", Dt(2027, 6, 1), "fim_vigencia", Dt(2027, 5, 1), "aliquota_cbs", 0.11, _
                           "aliquota_ibs_uf", 0.0005, "aliquota_ibs_mun", 0.0005))
    Set res = Montar("PR", "", Dt(2027, 6, 15), errNum, errDesc, regs)
    VerificarErro errNum, errDesc, 1403, "fim_vigencia", "C9 fim anterior ao in" & ChrW(237) & "cio -> 1403"

    ' início vazio
    Set regs = Colecao(Reg("regime", "RTC_2027", "inicio_vigencia", Empty, "fim_vigencia", Empty, "aliquota_cbs", 0.11, _
                           "aliquota_ibs_uf", 0.0005, "aliquota_ibs_mun", 0.0005))
    Set res = Montar("PR", "", Dt(2027, 6, 15), errNum, errDesc, regs)
    VerificarErro errNum, errDesc, 1403, "inicio_vigencia", "C9 in" & ChrW(237) & "cio vazio -> 1403"

    ' alíquotas da linha vigente: obrigatórias e estritas
    Set regs = Colecao(Reg("regime", "RTC_2027", "inicio_vigencia", Dt(2027, 1, 1), "fim_vigencia", Empty, "aliquota_cbs", Empty, _
                           "aliquota_ibs_uf", 0.0005, "aliquota_ibs_mun", 0.0005))
    Set res = Montar("PR", "", Dt(2027, 6, 15), errNum, errDesc, regs)
    VerificarErro errNum, errDesc, 1403, "aliquota_cbs", "C9 CBS vazia na vig" & ChrW(234) & "ncia -> 1403"

    ' Impostos2027_ResolverRegime isolado
    Set regime = Impostos2027_ResolverRegime(RegimesMem(), Dt(2027, 2, 10))
    VerificarAprox regime.AliquotaCBS, 0.11, 0.000000000001, "C9 ResolverRegime: CBS"
    VerificarAprox regime.AliquotaIBSUF + regime.AliquotaIBSMun, 0.001, 0.000000000001, "C9 ResolverRegime: IBS UF + munic" & ChrW(237) & "pio"
    Verificar regime.TemFim And Rtc_TextoData(regime.FimVigencia) = "31/03/2027" And Rtc_TextoData(regime.InicioVigencia) = "01/01/2027", "C9 ResolverRegime: per" & ChrW(237) & "odo"
End Sub

' ==============================================================================
' 08: Critérios 10 e 11 em memória
' ==============================================================================
Private Sub Test_08_PincaEEstrita()
    Dim res As Object
    Dim errNum As Long, errDesc As String
    Dim dto As clsAliquotas2027DTO
    Dim regs As Collection

    TstLog "--- 08 Crit" & ChrW(233) & "rios 10 e 11 (pin" & ChrW(231) & "a e leitura estrita, em mem" & ChrW(243) & "ria) ---"

    ' ---- Critério 10 ----------------------------------------------------------------
    Set res = Montar("PR", "4106902", Dt(2029, 1, 1), errNum, errDesc)
    Verificar errNum = 0, "C10 Curitiba: sem erro (" & errDesc & ")"
    If errNum = 0 Then
        Set dto = res("27001")
        VerificarAprox dto.IBSUF, 0.0006, 0.000000000001, "C10 Curitiba: IBS UF 0,0006"
        VerificarAprox dto.IBSMun, 0.0007, 0.000000000001, "C10 Curitiba: IBS munic" & ChrW(237) & "pio 0,0007"
    End If
    Set res = Montar("PR", "4113700", Dt(2029, 1, 1), errNum, errDesc)
    If errNum = 0 Then
        Set dto = res("27001")
        VerificarAprox dto.IBSUF, 0.0006, 0.000000000001, "C10 Londrina: IBS UF 0,0006"
        VerificarAprox dto.IBSMun, 0.0009, 0.000000000001, "C10 Londrina: IBS munic" & ChrW(237) & "pio 0,0009"
    End If
    Set res = Montar("PR", "", Dt(2029, 1, 1), errNum, errDesc)
    If errNum = 0 Then
        Set dto = res("27001")
        VerificarAprox dto.IBSUF, 0.0006, 0.000000000001, "C10 vazio: IBS UF 0,0006"
        VerificarAprox dto.IBSMun, 0.0009, 0.000000000001, "C10 vazio: maior munic" & ChrW(237) & "pio da UF (0,0009)"
    End If
    Set res = Montar("PR", "4115200", Dt(2029, 1, 1), errNum, errDesc)
    If errNum = 0 Then
        Set dto = res("27001")
        VerificarAprox dto.IBSUF, 0.0006, 0.000000000001, "C10 Maring" & ChrW(225) & " (sem linha): IBS UF 0,0006"
        VerificarAprox dto.IBSMun, 0.0005, 0.000000000001, "C10 Maring" & ChrW(225) & " (sem linha): refer" & ChrW(234) & "ncia 0,0005"
    End If
    Set res = Montar("SP", "", Dt(2029, 1, 1), errNum, errDesc)
    If errNum = 0 Then
        Set dto = res("27001")
        VerificarAprox dto.IBSUF, 0.0005, 0.000000000001, "C10 SP: sem linha de UF, vale a refer" & ChrW(234) & "ncia"
        VerificarAprox dto.IBSMun, 0.001, 0.000000000001, "C10 SP vazio: S" & ChrW(227) & "o Paulo 0,0010"
    End If
    Set res = Montar("PR", "", Dt(2027, 1, 1), errNum, errDesc)
    If errNum = 0 Then
        Set dto = res("27001")
        VerificarAprox dto.IBSUF + dto.IBSMun, 0.001, 0.000000000001, "C10 01/01/2027 vazio: 0,0005 + 0,0005"
    End If
    Set res = Montar("PR", "4106902", Dt(2027, 1, 1), errNum, errDesc)
    If errNum = 0 Then
        Set dto = res("27001")
        VerificarAprox dto.IBSUF + dto.IBSMun, 0.001, 0.000000000001, "C10 01/01/2027 Curitiba: 0,0005 + 0,0005 (a linha " & ChrW(233) & " de 2029)"
    End If
    Set res = Montar("PR", "41069", Dt(2029, 1, 1), errNum, errDesc)
    VerificarErro errNum, errDesc, 1406, "41069", "C10 ""41069"" -> 1406"
    Set res = Montar("PR", "3550308", Dt(2029, 1, 1), errNum, errDesc)
    VerificarErro errNum, errDesc, 1406, "3550308", "C10 S" & ChrW(227) & "o Paulo com UF PR -> 1406"

    ' sobreposição municipal e linha municipal incoerente
    Set regs = IbsMunMem()
    regs.Add Reg("cod_ibge", "4106902", "uf", "PR", "municipio", "Curitiba", "inicio_vigencia", Dt(2029, 6, 1), "fim_vigencia", Empty, "aliquota_ibs_mun", 0.0008)
    Set res = Nothing
    On Error Resume Next
    Set res = Impostos2027_Montar(RegimesMem(), IbsUFMem(), regs, MatrizMem(), FederaisMem(), "PR", "4106902", Dt(2029, 7, 1))
    errNum = Err.Number: errDesc = Err.Description: Err.Clear
    On Error GoTo 0
    VerificarErro errNum, errDesc, 1405, "4106902", "C10 duas linhas do mesmo munic" & ChrW(237) & "pio cobrem a data -> 1405"
    Set regs = Colecao(Reg("cod_ibge", "3550308", "uf", "PR", "municipio", "Sao Paulo", "inicio_vigencia", Dt(2029, 1, 1), "fim_vigencia", Empty, "aliquota_ibs_mun", 0.001))
    On Error Resume Next
    Set res = Impostos2027_Montar(RegimesMem(), IbsUFMem(), regs, MatrizMem(), FederaisMem(), "PR", "", Dt(2029, 1, 1))
    errNum = Err.Number: errDesc = Err.Description: Err.Clear
    On Error GoTo 0
    VerificarErro errNum, errDesc, 1403, "cod_ibge", "C10 linha municipal com UF incoerente -> 1403"

    ' ---- Critério 11 ----------------------------------------------------------------
    Set res = Montar("PR", "", Dt(2027, 1, 1), errNum, errDesc, , Colecao(FedReg(27901#, , "abc")), Colecao(MatReg("PR", 27901#)))
    VerificarErro errNum, errDesc, 1403, "reducao_ibs_cbs", "C11 redu" & ChrW(231) & ChrW(227) & "o ""abc"" -> 1403 citando o campo"
    VerificarErro errNum, errDesc, 1403, "27901", "C11 redu" & ChrW(231) & ChrW(227) & "o ""abc"" -> 1403 citando a chave"
    Set res = Montar("PR", "", Dt(2027, 1, 1), errNum, errDesc, , Colecao(FedReg(27902#, , "1,5")), Colecao(MatReg("PR", 27902#)))
    VerificarErro errNum, errDesc, 1403, "reducao_ibs_cbs", "C11 redu" & ChrW(231) & ChrW(227) & "o ""1,5"" -> 1403"
    Set res = Montar("PR", "", Dt(2027, 1, 1), errNum, errDesc, , Colecao(FedReg(27902#, , 1.5)), Colecao(MatReg("PR", 27902#)))
    VerificarErro errNum, errDesc, 1403, "reducao_ibs_cbs", "C11 redu" & ChrW(231) & ChrW(227) & "o 1,5 (n" & ChrW(250) & "mero) -> 1403"
    Set regs = Colecao(Reg("regime", "RTC_2027", "inicio_vigencia", Dt(2027, 1, 1), "fim_vigencia", Empty, "aliquota_cbs", 0.35, _
                           "aliquota_ibs_uf", 0.0005, "aliquota_ibs_mun", 0.0005))
    Set res = Montar("PR", "", Dt(2027, 6, 1), errNum, errDesc, regs)
    VerificarErro errNum, errDesc, 1403, "aliquota_cbs", "C11 aliquota_cbs = 0,35 -> 1403"
    Set res = Montar("PR", "", Dt(2027, 1, 1), errNum, errDesc, , , Colecao(MatReg("PR", 27001#, Empty)))
    VerificarErro errNum, errDesc, 1403, "aliquota_icms", "C11 aliquota_icms vazia -> 1403"
    Set res = Montar("PR", "", Dt(2027, 1, 1), errNum, errDesc, , , Colecao(MatReg("PR", 27001#, 0.5)))
    VerificarErro errNum, errDesc, 1403, "aliquota_icms", "C11 aliquota_icms = 0,5 (acima do teto) -> 1403"
    Set res = Montar("PR", "", Dt(2027, 1, 1), errNum, errDesc, , , Colecao(MatReg("PR", 27001#, 0.12, "x")))
    VerificarErro errNum, errDesc, 1403, "aliquota_st", "C11 aliquota_st texto -> 1403"
    Set res = Montar("PR", "", Dt(2027, 1, 1), errNum, errDesc, , , Colecao(MatReg("PR", 27008#, 0.12, "x", 0.07)))
    Verificar errNum = 0, "C11 aliquota_st " & ChrW(233) & " ignorada quando aliquota_st_rtc est" & ChrW(225) & " preenchida"
    Set res = Montar("PR", "", Dt(2027, 1, 1), errNum, errDesc, , Colecao(FedReg(27001#, -0.01)), Colecao(MatReg("PR", 27001#)))
    VerificarErro errNum, errDesc, 1403, "aliquota_ipi", "C11 aliquota_ipi negativa -> 1403"

    ' erros acumulados: uma mensagem só, com o total e no máximo 20 chaves
    Dim fed As New Collection, mat As New Collection
    Dim i As Long
    For i = 1 To 30
        fed.Add FedReg(CDbl(28000 + i), , "abc")
        mat.Add MatReg("PR", CDbl(28000 + i))
    Next i
    Set res = Montar("PR", "", Dt(2027, 1, 1), errNum, errDesc, , fed, mat)
    VerificarErro errNum, errDesc, 1403, "(30 problema(s))", "C11 30 SKUs inv" & ChrW(225) & "lidos: uma mensagem com o total"
    Verificar InStr(1, errDesc, "28020", vbTextCompare) > 0 And InStr(1, errDesc, "28021", vbTextCompare) = 0, "C11 a mensagem lista no m" & ChrW(225) & "ximo 20 chaves"

    ' colunas ausentes
    Set regs = Colecao(Reg("sku_codigo_produto", 27001#, "aliquota_ipi", 0#, "reducao_ibs_cbs", 0#, "calc_icms", "Sim", "calc_ipi", "Sim", _
                           "calc_st", "Sim", "calc_ibs", "Sim"))
    Set res = Montar("PR", "", Dt(2027, 1, 1), errNum, errDesc, , regs)
    VerificarErro errNum, errDesc, 1402, "calc_cbs", "C11 base sem calc_cbs -> 1402"
    Set regs = Colecao(Reg("regime", "RTC_2027", "inicio_vigencia", Dt(2027, 1, 1), "aliquota_cbs", 0.11))
    Set res = Montar("PR", "", Dt(2027, 1, 1), errNum, errDesc, regs)
    VerificarErro errNum, errDesc, 1402, "aliquota_ibs_uf", "C11 Regimes_Vigencia sem colunas -> 1402 com a lista"

    ' SKU fora da base: não entra no dicionário (a linha fica sem impostos no motor)
    Set res = Montar("PR", "", Dt(2027, 1, 1), errNum, errDesc)
    If errNum = 0 Then
        Verificar Not res.Exists("27090"), "C11 SKU s" & ChrW(243) & " em Impostos_Federais n" & ChrW(227) & "o entra"
        Verificar Not res.Exists("27091"), "C11 SKU s" & ChrW(243) & " em Matriz_ICMS_ST n" & ChrW(227) & "o entra"
        Verificar Not res.Exists("99999"), "C11 SKU inexistente n" & ChrW(227) & "o entra"
        Verificar res.Count = 6, "C11 6 SKUs de PR nas duas abas (" & res.Count & ")"
    End If

    ' ---- Critério 12 (sem PIS/COFINS) ---------------------------------------------
    Dim base As Object, semPis As Collection
    Set res = Montar("PR", "", Dt(2027, 1, 1), errNum, errDesc)
    Set semPis = New Collection
    Dim rf As Object
    For Each rf In FederaisMem()
        Set base = Reg("sku_codigo_produto", rf("sku_codigo_produto"), "aliquota_ipi", rf("aliquota_ipi"), "reducao_ibs_cbs", rf("reducao_ibs_cbs"), _
                       "cclass_trib", Empty, "calc_icms", rf("calc_icms"), "calc_ipi", rf("calc_ipi"), "calc_st", rf("calc_st"), _
                       "calc_cbs", rf("calc_cbs"), "calc_ibs", rf("calc_ibs"))
        semPis.Add base
    Next rf
    Dim res2 As Object
    Set res2 = Montar("PR", "", Dt(2027, 1, 1), errNum, errDesc, , semPis)
    Verificar errNum = 0, "C12 base sem colunas de PIS e COFINS: sem erro (" & errDesc & ")"
    If errNum = 0 And Not res Is Nothing Then
        Verificar IguaisOsDTOs(res, res2), "C12 com aliquota_pis = 1,65 na base nada muda (mesmos DTOs)"
        Set dto = res("27001")
        Set rf = Nothing
        Verificar ResolverComPis(dto), "C12 casos 1 a 3D n" & ChrW(227) & "o dependem de PIS/COFINS"
    End If
End Sub

Private Function IguaisOsDTOs(ByVal a As Object, ByVal b As Object) As Boolean
    Dim k As Variant
    Dim x As clsAliquotas2027DTO, y As clsAliquotas2027DTO

    If a.Count <> b.Count Then Exit Function
    For Each k In a.Keys
        If Not b.Exists(CStr(k)) Then Exit Function
        Set x = a(k): Set y = b(k)
        If x.ICMS <> y.ICMS Or x.IPI <> y.IPI Or x.ST <> y.ST Or x.CBS <> y.CBS Or x.IBSUF <> y.IBSUF Or x.IBSMun <> y.IBSMun Then Exit Function
        If x.ReducaoIBSCBS <> y.ReducaoIBSCBS Or x.CalcCBS <> y.CalcCBS Or x.CalcIPI <> y.CalcIPI Or x.CalcST <> y.CalcST Then Exit Function
    Next k
    IguaisOsDTOs = True
End Function

' O DTO de 2027 não tem campo de PIS/COFINS; o caso 1 calculado com ele dá o valor do Critério 1.
Private Function ResolverComPis(ByVal dto As clsAliquotas2027DTO) As Boolean
    Dim p As clsProduto2027
    Dim r As Object

    Set p = Produto(NovoDTO(0.12, 0#, 0#, 0.11))
    Set r = Resolver(p, 500#, 0.12, 0.05, 0#, 0#, MODO_MARGEM_BRUTA, 0.28)
    ResolverComPis = (Abs(r("PFC") - 1443.1045) < TOL_RS) And (dto.ICMS > 0)
End Function

' ==============================================================================
' 09: base sintética (ACE)
' ==============================================================================
Private Sub Test_09_BaseSintetica()
    Dim caminho As String
    Dim res As Object
    Dim errNum As Long, errDesc As String
    Dim dto As clsAliquotas2027DTO
    Dim faltantes As Collection
    Dim regDto As clsRegime2027DTO
    Dim conn As Object

    TstLog "--- 09 base sint" & ChrW(233) & "tica (ACE) ---"
    caminho = TstCaminhoFixture(NOME_FIXTURE)
    If Len(caminho) = 0 Then
        Pular "09", NOME_FIXTURE & " n" & ChrW(227) & "o encontrada (rode tests/fixtures/gen_mock_impostos_2027.py)"
        Exit Sub
    End If
    On Error Resume Next
    Set conn = Ado_AbrirConexaoExcel(caminho)
    errNum = Err.Number: Err.Clear
    Ado_FecharConexao conn
    On Error GoTo 0
    If errNum <> 0 Then
        Pular "09", "provedor Microsoft.ACE.OLEDB.12.0 indispon" & ChrW(237) & "vel"
        Exit Sub
    End If

    Set faltantes = Impostos2027_ColunasFaltantes(caminho)
    Verificar faltantes.Count = 0, "09a a base sint" & ChrW(233) & "tica tem todas as abas e colunas (faltam: " & Util_JuntarLista(faltantes, 20) & ")"

    ' Critério 9
    Set res = CarregarFix(caminho, "PR", "", Dt(2026, 12, 31), errNum, errDesc)
    VerificarErro errNum, errDesc, 1401, "demonstrativo de 2026", "09b 31/12/2026 -> 1401"
    Set res = CarregarFix(caminho, "PR", "", Dt(2027, 1, 1), errNum, errDesc)
    Verificar errNum = 0, "09c 01/01/2027: sem erro (" & errDesc & ")"
    If errNum <> 0 Then Exit Sub
    VerificarAprox res("27001").CBS, 0.11, 0.000000000001, "09d 01/01/2027: CBS 0,11"
    Verificar res.Count = 11, "09e PR: 11 SKUs nas duas abas (" & res.Count & ")"
    Verificar Not res.Exists("27090") And Not res.Exists("27091"), "09f SKUs de uma aba s" & ChrW(243) & " ficam de fora"
    Set res = CarregarFix(caminho, "PR", "", Dt(2027, 4, 1), errNum, errDesc)
    If errNum = 0 Then VerificarAprox res("27001").CBS, 0.113, 0.000000000001, "09g 01/04/2027: CBS 0,113"

    ' Critério 12 e Input Contract 04 (SKUs da fixture)
    Set res = CarregarFix(caminho, "PR", "", Dt(2027, 1, 1), errNum, errDesc)
    Set dto = res("27001")
    VerificarAprox dto.ICMS, 0.12, 0.000000000001, "09h 27001 ICMS 0,12"
    VerificarAprox dto.IBSUF + dto.IBSMun, 0.001, 0.000000000001, "09i 27001 IBS 0,0005 + 0,0005"
    Set dto = res("27002")
    VerificarAprox dto.ReducaoIBSCBS, 0.6, 0.000000000001, "09j 27002 redu" & ChrW(231) & ChrW(227) & "o 0,6"
    VerificarIgualTexto dto.ClassTrib, "200032", "09k 27002 cclass_trib"
    VerificarAprox res("27003").ReducaoIBSCBS, 1#, 0.000000000001, "09l 27003 redu" & ChrW(231) & ChrW(227) & "o 1"
    Verificar Not res("27004").CalcCBS And res("27004").CalcIBS, "09m 27004 calc_cbs = N" & ChrW(227) & "o"
    VerificarAprox res("27005").IPI, 0.05, 0.000000000001, "09n 27005 IPI 5%"
    Verificar res("27006").IPI = 0.05 And Not res("27006").CalcIPI, "09o 27006 IPI 5% com calc_ipi = N" & ChrW(227) & "o"
    VerificarAprox res("27007").ST, 0.1, 0.000000000001, "09p 27007 ST 10%"
    VerificarAprox res("27008").ST, 0.07, 0.000000000001, "09q 27008: aliquota_st_rtc (7%) vale no lugar de aliquota_st (10%)"
    VerificarAprox res("27009").IPI + res("27009").ST, 0.15, 0.000000000001, "09r 27009 IPI 5% e ST 10%"
    VerificarAprox res("27010").ICMS, 0.195, 0.000000000001, "09s 27010 ICMS ""0,195"" (texto)"
    VerificarAprox res("27011").ST, 0#, 0.000000000001, "09t 27011 sem aliquota_st: 0"

    ' Critério 10
    Set res = CarregarFix(caminho, "PR", "4106902", Dt(2029, 1, 1), errNum, errDesc)
    If errNum = 0 Then VerificarAprox res("27001").IBSUF + res("27001").IBSMun, 0.0006 + 0.0007, 0.000000000001, "09u Curitiba 2029: 0,0006 + 0,0007"
    Set res = CarregarFix(caminho, "PR", "4113700", Dt(2029, 1, 1), errNum, errDesc)
    If errNum = 0 Then VerificarAprox res("27001").IBSUF + res("27001").IBSMun, 0.0006 + 0.0009, 0.000000000001, "09v Londrina 2029: 0,0006 + 0,0009"
    Set res = CarregarFix(caminho, "PR", "", Dt(2029, 1, 1), errNum, errDesc)
    If errNum = 0 Then VerificarAprox res("27001").IBSUF + res("27001").IBSMun, 0.0006 + 0.0009, 0.000000000001, "09w vazio 2029: 0,0006 + 0,0009"
    Set res = CarregarFix(caminho, "PR", "4115200", Dt(2029, 1, 1), errNum, errDesc)
    If errNum = 0 Then VerificarAprox res("27001").IBSUF + res("27001").IBSMun, 0.0006 + 0.0005, 0.000000000001, "09x Maring" & ChrW(225) & " 2029: 0,0006 + 0,0005"
    Set res = CarregarFix(caminho, "PR", "4106902", Dt(2027, 1, 1), errNum, errDesc)
    If errNum = 0 Then VerificarAprox res("27001").IBSUF + res("27001").IBSMun, 0.001, 0.000000000001, "09y Curitiba 2027: 0,0005 + 0,0005"
    Set res = CarregarFix(caminho, "PR", "41069", Dt(2029, 1, 1), errNum, errDesc)
    VerificarErro errNum, errDesc, 1406, "", "09z ""41069"" -> 1406"
    Set res = CarregarFix(caminho, "PR", "3550308", Dt(2029, 1, 1), errNum, errDesc)
    VerificarErro errNum, errDesc, 1406, "", "09aa S" & ChrW(227) & "o Paulo com UF PR -> 1406"
    Set res = CarregarFix(caminho, "SP", "", Dt(2029, 1, 1), errNum, errDesc)
    If errNum = 0 Then
        VerificarAprox res("27001").ICMS, 0.18, 0.000000000001, "09ab SP: ICMS 18% (a linha de PR n" & ChrW(227) & "o entra)"
        VerificarAprox res("27001").IBSMun, 0.001, 0.000000000001, "09ac SP vazio 2029: S" & ChrW(227) & "o Paulo 0,0010"
    End If

    ' Critério 11
    Set res = CarregarFix(caminho, "RS", "", Dt(2027, 1, 1), errNum, errDesc)
    VerificarErro errNum, errDesc, 1403, "reducao_ibs_cbs", "09ad RS: redu" & ChrW(231) & ChrW(227) & "o ""abc"" -> 1403 (campo)"
    VerificarErro errNum, errDesc, 1403, "27901", "09ae RS: 1403 cita a chave 27901"
    Set res = CarregarFix(caminho, "SC", "", Dt(2027, 1, 1), errNum, errDesc)
    VerificarErro errNum, errDesc, 1403, "27902", "09af SC: redu" & ChrW(231) & ChrW(227) & "o ""1,5"" -> 1403"
    Set res = CarregarFix(caminho, "BA", "", Dt(2027, 1, 1), errNum, errDesc)
    VerificarErro errNum, errDesc, 1403, "aliquota_icms", "09ag BA: aliquota_icms vazia -> 1403"
    Set res = CarregarFix(caminho, "GO", "", Dt(2027, 1, 1), errNum, errDesc)
    VerificarErro errNum, errDesc, 1403, "27904", "09ah GO: aliquota_icms 0,5 -> 1403"
    Set res = CarregarFix(caminho, "MT", "", Dt(2027, 1, 1), errNum, errDesc)
    VerificarErro errNum, errDesc, 1403, "aliquota_ipi", "09ai MT: IPI negativo -> 1403"
    Set res = CarregarFix(caminho, "AM", "", Dt(2027, 1, 1), errNum, errDesc)
    If errNum = 0 Then Verificar res.Count = 0, "09aj UF sem SKUs: dicion" & ChrW(225) & "rio vazio, sem erro"

    ' Impostos2027_VigenciaDaData
    On Error Resume Next
    Set regDto = Impostos2027_VigenciaDaData(caminho, Dt(2027, 4, 15))
    errNum = Err.Number: errDesc = Err.Description: Err.Clear
    On Error GoTo 0
    Verificar errNum = 0, "09ak VigenciaDaData 15/04/2027: sem erro (" & errDesc & ")"
    If errNum = 0 Then VerificarAprox regDto.AliquotaCBS, 0.113, 0.000000000001, "09al VigenciaDaData 15/04/2027: CBS 0,113"
    On Error Resume Next
    Set regDto = Impostos2027_VigenciaDaData(caminho, Dt(2026, 6, 1))
    errNum = Err.Number: errDesc = Err.Description: Err.Clear
    On Error GoTo 0
    VerificarErro errNum, errDesc, 1401, "", "09am VigenciaDaData 2026 -> 1401"

    ' variantes
    caminho = TstCaminhoFixture(NOME_FIXTURE_SOBREPOSTA)
    If Len(caminho) = 0 Then
        Pular "09an", NOME_FIXTURE_SOBREPOSTA & " n" & ChrW(227) & "o encontrada"
    Else
        Set res = CarregarFix(caminho, "PR", "", Dt(2027, 7, 1), errNum, errDesc)
        VerificarErro errNum, errDesc, 1405, "", "09an duas linhas cobrem 01/07/2027 (datas em texto e n" & ChrW(250) & "mero) -> 1405"
        Set res = CarregarFix(caminho, "PR", "", Dt(2027, 5, 1), errNum, errDesc)
        Verificar errNum = 0, "09ao 01/05/2027 n" & ChrW(227) & "o " & ChrW(233) & " coberto pela linha de sobreposi" & ChrW(231) & ChrW(227) & "o (" & errDesc & ")"
    End If
    caminho = TstCaminhoFixture(NOME_FIXTURE_SEM_CBS)
    If Len(caminho) = 0 Then
        Pular "09ap", NOME_FIXTURE_SEM_CBS & " n" & ChrW(227) & "o encontrada"
    Else
        Set res = CarregarFix(caminho, "PR", "", Dt(2027, 1, 1), errNum, errDesc)
        VerificarErro errNum, errDesc, 1402, "calc_cbs", "09ap base sem calc_cbs -> 1402"
        Set faltantes = Impostos2027_ColunasFaltantes(caminho)
        Verificar faltantes.Count = 1, "09aq ColunasFaltantes lista s" & ChrW(243) & " calc_cbs (" & Util_JuntarLista(faltantes, 20) & ")"
    End If
End Sub

Private Function CarregarFix(ByVal caminho As String, ByVal uf As String, ByVal ibge As String, ByVal data As Date, _
                             ByRef errNum As Long, ByRef errDesc As String) As Object
    Dim res As Object

    errNum = 0: errDesc = vbNullString
    On Error Resume Next
    Set res = Impostos2027_Carregar(caminho, uf, ibge, data)
    errNum = Err.Number: errDesc = Err.Description
    Err.Clear
    On Error GoTo 0
    Set CarregarFix = res
End Function

' ==============================================================================
' 10: datas de vigência (RF-02) e marcador de presença
' ==============================================================================
Private Sub Test_10_DatasEMarcador()
    Dim d As Date
    Dim errNum As Long, errDesc As String
    Dim caminho As String
    Dim marc As Object
    Dim amb As Object
    Dim conn As Object

    TstLog "--- 10 datas de vig" & ChrW(234) & "ncia e marcador de presen" & ChrW(231) & "a ---"

    On Error Resume Next
    d = Pricing_ValidarDataVigencia(Empty)
    errNum = Err.Number: errDesc = Err.Description: Err.Clear
    On Error GoTo 0
    VerificarErro errNum, errDesc, 1404, "cfg_DataVigencia", "10a vig" & ChrW(234) & "ncia vazia -> 1404"
    On Error Resume Next
    d = Pricing_ValidarDataVigencia("abc")
    errNum = Err.Number: errDesc = Err.Description: Err.Clear
    On Error GoTo 0
    VerificarErro errNum, errDesc, 1404, "", "10b vig" & ChrW(234) & "ncia ""abc"" -> 1404"
    On Error Resume Next
    d = Pricing_ValidarDataVigencia(Dt(2026, 12, 31))
    errNum = Err.Number: errDesc = Err.Description: Err.Clear
    On Error GoTo 0
    VerificarErro errNum, errDesc, 1401, "demonstrativo de 2026", "10c 31/12/2026 -> 1401"
    d = Pricing_ValidarDataVigencia(Dt(2027, 1, 1))
    VerificarIgualTexto Rtc_TextoData(d), "01/01/2027", "10d 01/01/2027 vale"
    d = Pricing_ValidarDataVigencia(46478#)
    VerificarIgualTexto Rtc_TextoData(d), "01/04/2027", "10e serial 46478 = 01/04/2027"
    d = Pricing_ValidarDataVigencia("2027-04-01")
    VerificarIgualTexto Rtc_TextoData(d), "01/04/2027", "10f texto aaaa-mm-dd"
    VerificarIgualTexto Pricing_RegimeAtual(), "RTC_2027", "10g Pricing_RegimeAtual = RTC_2027 (RF-15)"

    ' Município: a validação do RF-03 não precisa de planilha
    On Error Resume Next
    Impostos2027_ValidarMunicipio "PR", "41069"
    errNum = Err.Number: errDesc = Err.Description: Err.Clear
    On Error GoTo 0
    VerificarErro errNum, errDesc, 1406, "41069", "10h munic" & ChrW(237) & "pio de 5 d" & ChrW(237) & "gitos -> 1406"
    On Error Resume Next
    Impostos2027_ValidarMunicipio "PR", ""
    errNum = Err.Number: Err.Clear
    On Error GoTo 0
    Verificar errNum = 0, "10i munic" & ChrW(237) & "pio vazio " & ChrW(233) & " permitido"
    On Error Resume Next
    Impostos2027_ValidarMunicipio "PR", "4106902"
    errNum = Err.Number: Err.Clear
    On Error GoTo 0
    Verificar errNum = 0, "10j Curitiba em PR " & ChrW(233) & " v" & ChrW(225) & "lido"

    ' Marcador de presença (Integration Contract 01), com a base sintética pelo gancho
    caminho = TstCaminhoFixture(NOME_FIXTURE)
    If Len(caminho) = 0 Then
        Pular "10k", NOME_FIXTURE & " n" & ChrW(227) & "o encontrada"
        Exit Sub
    End If
    On Error Resume Next
    Set conn = Ado_AbrirConexaoExcel(caminho)
    errNum = Err.Number: Err.Clear
    Ado_FecharConexao conn
    On Error GoTo 0
    If errNum <> 0 Then
        Pular "10k", "provedor ACE indispon" & ChrW(237) & "vel"
        Exit Sub
    End If

    Set amb = CreateObject("Scripting.Dictionary")
    amb("base") = caminho
    amb("data") = Dt(2027, 1, 1)
    amb("municipio") = ""
    amb("uf") = "PR"
    Pricing2027_AmbienteTeste amb
    Set marc = Pricing_ObterImpostosDaUF("PR")
    Verificar Not marc Is Nothing, "10k marcador devolvido para PR em 01/01/2027"
    If Not marc Is Nothing Then
        Verificar marc.Count = 11 And marc.Exists("27001") And Not marc.Exists("27091"), "10l marcador com os 11 SKUs que t" & ChrW(234) & "m impostos"
        Verificar TypeName(marc("27001")) = "clsAliquotasDTO", "10m o marcador " & ChrW(233) & " um clsAliquotasDTO"
        If TypeName(marc("27001")) = "clsAliquotasDTO" Then Verificar marc("27001").Chave = "27001", "10n marcador s" & ChrW(243) & " com a Chave"
    End If
    amb("data") = Dt(2026, 12, 31)
    Pricing2027_AmbienteTeste amb
    Set marc = Pricing_ObterImpostosDaUF("PR")
    Verificar marc Is Nothing, "10o vig" & ChrW(234) & "ncia de 2026: o marcador devolve Nothing (o cat" & ChrW(225) & "logo segue sem o aviso)"
    amb("data") = Dt(2027, 1, 1)
    amb("municipio") = "41069"
    Pricing2027_AmbienteTeste amb
    Set marc = Pricing_ObterImpostosDaUF("PR")
    Verificar marc Is Nothing, "10p munic" & ChrW(237) & "pio inv" & ChrW(225) & "lido: o marcador devolve Nothing"
    Pricing2027_AmbienteTeste Nothing
End Sub
