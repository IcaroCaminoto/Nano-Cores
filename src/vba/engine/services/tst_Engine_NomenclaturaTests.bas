Attribute VB_Name = "tst_Engine_NomenclaturaTests"
' ==============================================================================
' Módulo de Testes: tst_Engine_NomenclaturaTests          [spec-012, Step 1]
' Finalidade: Auditoria do mod_Engine_NomenclaturaService (Module 1 da
'             spec-012), em memória, sem planilha, formulário ou disco:
'   - RunEngineNomenclaturaContractTests:
'       * Critério 12 (DecomporNomeDemonstrativo, ProximaRevisao,
'         ProximoNumeroLivre e SanitizarNome);
'       * Critério 5, parte pura (sanitização "A/B: C?" -> "A-B- C-");
'       * montagem dos nomes de pasta, arquivo e orçamento (RF-04) e o texto
'         de cfg_RegistroEngine (RF-11).
' Execução: Editor VBA > Janela Imediata (Ctrl+G) >
'             RunEngineNomenclaturaContractTests
' Hosts: o módulo de nomenclatura vai no Engine e nos demonstrativos (botão
'        Nova revisão da spec-010), por isso este teste roda nos dois (AMBOS).
' Observação: os testes de integração do Engine (spec-012, Module 10,
'             tst_Engine_ContractTests) ficam para os Steps seguintes.
' Encoding: strings funcionais em ASCII; acentos via ChrW (encoding-rules).
' ==============================================================================

Option Explicit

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

Private Sub VerificarIgual(ByVal obtido As Variant, ByVal esperado As Variant, ByVal nomeTeste As String)
    m_Total = m_Total + 1
    If CStr(obtido) = CStr(esperado) Then
        m_Passou = m_Passou + 1
        TstLog " [PASS] " & nomeTeste
    Else
        m_Falhou = m_Falhou + 1
        TstLog "![FAIL] " & nomeTeste & " | Esperado: [" & esperado & "] obtido: [" & obtido & "]"
    End If
End Sub

Private Sub Resumo(ByVal titulo As String)
    TstLog "=========================================================="
    TstLog titulo & ": " & m_Total & " asser" & ChrW(231) & ChrW(245) & "es | Aprovadas: " & m_Passou & " | Falhas: " & m_Falhou
    TstLog "=========================================================="
    If m_Falhou > 0 Then
        TstFalhar vbObjectError + 999, "tst_Engine_NomenclaturaTests", _
                  "Uma ou mais assercoes contratuais da SPEC-012 (nomenclatura) falharam."
    End If
End Sub

Private Function Lista(ParamArray nomes() As Variant) As Collection
    Dim c As New Collection
    Dim i As Long
    For i = LBound(nomes) To UBound(nomes)
        c.Add nomes(i)
    Next i
    Set Lista = c
End Function

' "DEMAIS REGIÕES"
Private Function T_DemaisRegioes() As String
    T_DemaisRegioes = "DEMAIS REGI" & ChrW(213) & "ES"
End Function

' ==============================================================================
' Ponto de entrada
' ==============================================================================
Public Sub RunEngineNomenclaturaContractTests()
    Dim errNum As Long, errDesc As String, errSrc As String

    Zerar
    TstLog "--- AUDITORIA DE CONTRATOS DE NOMENCLATURA (SPEC-012, STEP 1) ---"
    On Error GoTo Falha

    Test_01_Sanitizar
    Test_02_NomesDePastaEArquivo
    Test_03_DecomporDemonstrativo
    Test_04_DecomporPastaTabela
    Test_05_ProximaRevisao
    Test_06_ProximoNumeroLivre
    Test_07_Orcamento
    Test_08_RegistroEngine

    On Error GoTo 0
    Resumo "EXECU" & ChrW(199) & ChrW(195) & "O CONCLU" & ChrW(205) & "DA (SPEC-012 / nomenclatura)"
    Exit Sub

Falha:
    errNum = Err.Number: errDesc = Err.Description: errSrc = Err.Source
    TstLog "![ERRO] " & errNum & ": " & errDesc
    TstFalhar errNum, errSrc, errDesc
End Sub

' ------------------------------------------------------------------------------
' Teste 1: SanitizarNome (Critérios 5 e 12)
' ------------------------------------------------------------------------------
Private Sub Test_01_Sanitizar()
    VerificarIgual Engine_SanitizarNome("A/B: C?"), "A-B- C-", "01a Criterio 5: A/B: C? -> A-B- C-"
    VerificarIgual Engine_SanitizarNome("a\b*c""d<e>f|g"), "a-b-c-d-e-f-g", "01b todos os invalidos viram -"
    VerificarIgual Engine_SanitizarNome("  NORTE   -   PIONEIRO  "), "NORTE - PIONEIRO", "01c espacos repetidos e pontas"
    VerificarIgual Engine_SanitizarNome("NORTE - PIONEIRO"), "NORTE - PIONEIRO", "01d ' - ' interno mantido"
    VerificarIgual Engine_SanitizarNome(T_DemaisRegioes()), T_DemaisRegioes(), "01e acentos mantidos"
    VerificarIgual Engine_SanitizarNome("   "), "", "01f so espacos -> vazio"
    VerificarIgual Engine_SanitizarNome(""), "", "01g vazio -> vazio"
End Sub

' ------------------------------------------------------------------------------
' Teste 2: montagem dos nomes de pasta e arquivo (RF-04)
' ------------------------------------------------------------------------------
Private Sub Test_02_NomesDePastaEArquivo()
    VerificarIgual Engine_NomePastaTabela("1004", "Curitiba / RM"), "1004 - Curitiba - RM", "02a pasta sanitizada"
    VerificarIgual Engine_NomePastaTabela("1004", "  "), "", "02b descricao vazia -> vazio"
    VerificarIgual Engine_NomeArquivoDemonstrativo("1002", "pr", T_DemaisRegioes(), 11), _
                   "1002 - PR - " & T_DemaisRegioes() & " - REV11.xlsm", "02c arquivo com UF em maiusculas"
    VerificarIgual Engine_NomeArquivoDemonstrativo("1010", "PR", "NORTE - PIONEIRO", 4), _
                   "1010 - PR - NORTE - PIONEIRO - REV4.xlsm", "02d nome com ' - ' interno"
    VerificarIgual Engine_NomeArquivoDemonstrativo("1002", "PR", "X", 0), "", "02e revisao 0 -> vazio"
    VerificarIgual Engine_NomeArquivoDemonstrativo("1002", "", "X", 1), "", "02f UF vazia -> vazio"
End Sub

' ------------------------------------------------------------------------------
' Teste 3: DecomporNomeDemonstrativo (Critério 12)
' ------------------------------------------------------------------------------
Private Sub Test_03_DecomporDemonstrativo()
    Dim n As String, uf As String, nome As String, rev As Long
    Dim ok As Boolean

    ok = Engine_DecomporNomeDemonstrativo("1010 - PR - NORTE - PIONEIRO - REV4.xlsm", n, uf, nome, rev)
    Verificar ok, "03a padrao reconhecido"
    VerificarIgual n, "1010", "03b numero"
    VerificarIgual uf, "PR", "03c UF"
    VerificarIgual nome, "NORTE - PIONEIRO", "03d nome com ' - ' interno"
    VerificarIgual rev, 4, "03e n = 4"

    ok = Engine_DecomporNomeDemonstrativo("1002 - pr - " & T_DemaisRegioes() & " - rev12.xlsm", n, uf, nome, rev)
    Verificar ok, "03f rev minusculo reconhecido"
    VerificarIgual rev, 12, "03g rev12 -> 12"
    VerificarIgual uf, "PR", "03h UF em maiusculas"

    ok = Engine_DecomporNomeDemonstrativo("1002 - PR - X - REV3", n, uf, nome, rev)
    Verificar ok And rev = 3, "03i sem extensao"

    ok = Engine_DecomporNomeDemonstrativo("1002 - PR - X.xlsm", n, uf, nome, rev)
    Verificar Not ok, "03j 1002 - PR - X.xlsm fora do padrao"
    Verificar Len(n) = 0 And Len(uf) = 0 And Len(nome) = 0 And rev = 0, "03k fora do padrao: saidas vazias"

    Verificar Not Engine_DecomporNomeDemonstrativo("1002 - PR - X - REV0.xlsm", n, uf, nome, rev), "03l REV0 fora do padrao"
    Verificar Not Engine_DecomporNomeDemonstrativo("1002 - PRX - X - REV1.xlsm", n, uf, nome, rev), "03m UF com 3 letras"
    Verificar Not Engine_DecomporNomeDemonstrativo("10A2 - PR - X - REV1.xlsm", n, uf, nome, rev), "03n numero com letra"
    Verificar Not Engine_DecomporNomeDemonstrativo("1002 - PR - X - REVA.xlsm", n, uf, nome, rev), "03o revisao sem digitos"
    Verificar Not Engine_DecomporNomeDemonstrativo("1002 - PR -  - REV1.xlsm", n, uf, nome, rev), "03p nome vazio"
    Verificar Not Engine_DecomporNomeDemonstrativo("", n, uf, nome, rev), "03q vazio"
    Verificar Not Engine_DecomporNomeDemonstrativo("Demonstrativo.xlsm", n, uf, nome, rev), "03r nome solto"
End Sub

' ------------------------------------------------------------------------------
' Teste 4: DecomporNomePastaTabela (RF-04)
' ------------------------------------------------------------------------------
Private Sub Test_04_DecomporPastaTabela()
    Dim n As String, d As String

    Verificar Engine_DecomporNomePastaTabela("1004 - Curitiba e Regi" & ChrW(227) & "o Metropolitana", n, d), "04a pasta no padrao"
    VerificarIgual n, "1004", "04b numero"
    VerificarIgual d, "Curitiba e Regi" & ChrW(227) & "o Metropolitana", "04c descricao"
    Verificar Not Engine_DecomporNomePastaTabela("Rascunhos", n, d), "04d Rascunhos fora do padrao"
    Verificar Len(n) = 0 And Len(d) = 0, "04e fora do padrao: saidas vazias"
    Verificar Not Engine_DecomporNomePastaTabela("2005 - ", n, d), "04f descricao vazia"
    Verificar Not Engine_DecomporNomePastaTabela("X1 - Teste", n, d), "04g numero com letra"
End Sub

' ------------------------------------------------------------------------------
' Teste 5: ProximaRevisao (Critério 12 e Critério 20 da spec-010)
' ------------------------------------------------------------------------------
Private Sub Test_05_ProximaRevisao()
    Dim nomes As Collection

    VerificarIgual Engine_ProximaRevisao(New Collection, "1002"), 1, "05a lista vazia -> 1"
    VerificarIgual Engine_ProximaRevisao(Nothing, "1002"), 1, "05b Nothing -> 1"

    Set nomes = Lista("1002 - PR - X - REV1.xlsm", "1002 - PR - X - REV3.xlsm", "1002 - PR - X - REV10.xlsm")
    VerificarIgual Engine_ProximaRevisao(nomes, "1002"), 11, "05c REV1, REV3, REV10 -> 11"

    Set nomes = Lista("1002 - PR - " & T_DemaisRegioes() & " - REV1.xlsm", _
                      "1002 - PR - " & T_DemaisRegioes() & " - REV2.xlsm", _
                      "1002 - PR - " & T_DemaisRegioes() & " - REV10.xlsm", _
                      "1004 - PR - CURITIBA - REV40.xlsm", _
                      "~$1002 - PR - X - REV50.xlsm", _
                      "Copia de 1002.xlsm", _
                      "1002 - PR - X - rev7.xlsm")
    VerificarIgual Engine_ProximaRevisao(nomes, "1002"), 11, "05d ignora outro numero, arquivo temporario e fora do padrao"
    VerificarIgual Engine_ProximaRevisao(nomes, "1004"), 41, "05e so o numero pedido"
    VerificarIgual Engine_ProximaRevisao(nomes, "2005"), 1, "05f numero sem arquivos -> 1"
    VerificarIgual Engine_ProximaRevisao(nomes, "01002"), 11, "05g numero com zero a esquerda"
End Sub

' ------------------------------------------------------------------------------
' Teste 6: ProximoNumeroLivre (Critério 12, RF-06)
' ------------------------------------------------------------------------------
Private Sub Test_06_ProximoNumeroLivre()
    Dim ocupados As Object
    Dim n As Long

    Set ocupados = CreateObject("Scripting.Dictionary")
    VerificarIgual Engine_ProximoNumeroLivre(ocupados, 2000), "2000", "06a faixa vazia -> inicio"
    VerificarIgual Engine_ProximoNumeroLivre(Nothing, 1000), "1000", "06b Nothing -> inicio"

    ocupados("1003") = True
    ocupados("1000") = True
    ocupados(1001) = True                         ' chave numerica tambem conta
    ocupados("1002") = True
    ocupados("1005") = True
    VerificarIgual Engine_ProximoNumeroLivre(ocupados, 1000), "1004", "06c ocupados fora da ordem -> menor livre"

    Set ocupados = CreateObject("Scripting.Dictionary")
    For n = 28000 To 28999
        ocupados(CStr(n)) = True
    Next n
    VerificarIgual Engine_ProximoNumeroLivre(ocupados, 28000), "", "06d faixa cheia -> vazio"

    ocupados.Remove "28999"
    VerificarIgual Engine_ProximoNumeroLivre(ocupados, 28000), "28999", "06e ultima posicao livre"
End Sub

' ------------------------------------------------------------------------------
' Teste 7: orçamento (RF-04 e RF-14)
' ------------------------------------------------------------------------------
Private Sub Test_07_Orcamento()
    Dim ano As Long, seq As Long

    VerificarIgual Engine_NomeArquivoOrcamento(2026, 3, "MERCADO EXEMPLO"), _
                   "ORC-2026-0003 - MERCADO EXEMPLO.xlsm", "07a nome do orcamento (Criterio 10)"
    VerificarIgual Engine_NomeArquivoOrcamento(2026, 0, "X"), "", "07b sequencia 0 -> vazio"
    VerificarIgual Engine_NomeArquivoOrcamento(2026, 1, "  "), "", "07c cliente vazio -> vazio"

    Verificar Engine_DecomporNomeOrcamento("ORC-2026-0002 - X.xlsm", ano, seq), "07d padrao reconhecido"
    VerificarIgual ano, 2026, "07e ano"
    VerificarIgual seq, 2, "07f sequencia"
    Verificar Engine_DecomporNomeOrcamento("orc-2026-0010 - CLIENTE - FILIAL", ano, seq) And seq = 10, "07g minusculo e sem extensao"
    Verificar Not Engine_DecomporNomeOrcamento("ORC-2026-002 - X.xlsm", ano, seq), "07h sequencia com 3 digitos"
    Verificar Not Engine_DecomporNomeOrcamento("ORC-2026-0002.xlsm", ano, seq), "07i sem cliente"
    Verificar ano = 0 And seq = 0, "07j fora do padrao: saidas 0"
    Verificar Not Engine_DecomporNomeOrcamento("1002 - PR - X - REV1.xlsm", ano, seq), "07k demonstrativo nao e orcamento"
End Sub

' ------------------------------------------------------------------------------
' Teste 8: texto de cfg_RegistroEngine (RF-11)
' ------------------------------------------------------------------------------
Private Sub Test_08_RegistroEngine()
    Dim momento As Date
    momento = DateSerial(2026, 12, 1) + TimeSerial(9, 5, 7)

    VerificarIgual Engine_TextoRegistroEngine(momento, "icaro", "NOVO", "2026.11.1"), _
                   "CRIADO|2026-12-01 09:05:07|icaro|NOVO|2026.11.1", "08a criacao nova"
    VerificarIgual Engine_TextoRegistroEngine(momento, "icaro", "HERANCA:1002", "2027.01.1"), _
                   "CRIADO|2026-12-01 09:05:07|icaro|HERANCA:1002|2027.01.1", "08b heranca"
End Sub
