Attribute VB_Name = "tst_PriceTable_UiContractTests"
' ==============================================================================
' Módulo de Testes: tst_PriceTable_UiContractTests                   [spec-010]
' Finalidade: Auditoria dos contratos da spec-010 (parametrização da tabela de
'             preços), conforme a skill code-spec-validator.
'   - RunPriceTablePureContractTests : funções puras dos Modules 1 e 1B
'       (mod_PriceTable_ParamService e mod_PriceTable_Regioes), em memória, sem
'       planilha, forma, formulário ou disco:
'         * Critério 14 (derivação pelo nome do arquivo e das pastas);
'         * Critério 15 (faixas e avisos, parte pura);
'         * Safezone do Step 1 (nome inválido, texto da caixa, ordenação);
'         * Critério 17, parte pura (validação e formatação da cotação).
'   - RunPriceTableUiContractTests : adapter e formulários (Steps 2 a 7),
'       no demonstrativo:
'         * Critérios 2, 3, 4, 5, 7 e 8 (caixa, integração ausente, tempo);
'         * Critérios 12 e 13 (abertura: cópia para outra pasta e nova
'           revisão silenciosa, por PriceTable_AoAbrirDemonstrativo);
'         * Critérios 15, 16, 17 e 18 (formulários, sem Show);
'         * Critério 19 (PriceTable_DefinirIdentificacao) e estado do RF-03;
'         * Critério 20 (Step 8): bloqueio do "Salvar como", nome da próxima
'           revisão e Nova revisão de ponta a ponta em cópias numa pasta
'           tmp_test_novarevisao ao lado do arquivo.
'       Guarda e devolve os nomes cfg_*, a caixa e a coluna A.
'     Ainda sem teste automático: Critérios 1, 6, 10 e 11 (manuais, ver o
'     Guia de Testes; o 11 precisa de um .csv salvo deste demonstrativo) e o
'     menu "Salvar como" de verdade (Critério 20, manual).
' Execução: Editor VBA > Janela Imediata (Ctrl+G) >
'             RunPriceTablePureContractTests
'             RunPriceTableUiContractTests
' Observação: os auxiliares de asserção são Private (não colidem com os de
'             outros módulos de teste).
' Encoding: strings funcionais em ASCII; acentos via ChrW (encoding-rules).
' ==============================================================================

Option Explicit

Private m_Total As Long
Private m_Passou As Long
Private m_Falhou As Long

' Estado guardado pelos testes de interface (RunPriceTableUiContractTests)
Private Const AUSENTE As String = "<ausente>"
Private m_CfgGuardados(0 To 4) As String
Private m_TinhaCaixa As Boolean
Private m_ColunaAOculta As Boolean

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
    If IsEmpty(obtido) And IsEmpty(esperado) Then
        m_Passou = m_Passou + 1
        TstLog " [PASS] " & nomeTeste
    ElseIf IsEmpty(obtido) Or IsEmpty(esperado) Then
        m_Falhou = m_Falhou + 1
        TstLog "![FAIL] " & nomeTeste & " | Esperado: [" & esperado & "] obtido: [" & obtido & "]"
    ElseIf CStr(obtido) = CStr(esperado) Then
        m_Passou = m_Passou + 1
        TstLog " [PASS] " & nomeTeste
    Else
        m_Falhou = m_Falhou + 1
        TstLog "![FAIL] " & nomeTeste & " | Esperado: [" & esperado & "] obtido: [" & obtido & "]"
    End If
End Sub

Private Sub VerificarAprox(ByVal obtido As Double, ByVal esperado As Double, ByVal nomeTeste As String)
    m_Total = m_Total + 1
    If Abs(obtido - esperado) <= 0.0000001 Then
        m_Passou = m_Passou + 1
        TstLog " [PASS] " & nomeTeste
    Else
        m_Falhou = m_Falhou + 1
        TstLog "![FAIL] " & nomeTeste & " | Esperado ~[" & esperado & "] obtido: [" & obtido & "]"
    End If
End Sub

Private Sub Resumo(ByVal titulo As String)
    TstLog "=========================================================="
    TstLog titulo & ": " & m_Total & " asser" & ChrW(231) & ChrW(245) & "es | Aprovadas: " & m_Passou & " | Falhas: " & m_Falhou
    TstLog "=========================================================="
    If m_Falhou > 0 Then
        TstFalhar vbObjectError + 999, "tst_PriceTable_UiContractTests", _
                  "Uma ou mais assercoes contratuais da SPEC-010 falharam."
    End If
End Sub

' True se a Collection tem exatamente o texto informado.
Private Function Contem(ByVal itens As Collection, ByVal texto As String) As Boolean
    Dim item As Variant
    If itens Is Nothing Then Exit Function
    For Each item In itens
        If CStr(item) = texto Then
            Contem = True
            Exit Function
        End If
    Next item
End Function

' Primeiro item da Collection, ou "<vazia>" (evita erro 5 se a lista vier vazia).
Private Function PrimeiroItem(ByVal itens As Collection) As String
    If itens Is Nothing Then
        PrimeiroItem = "<Nothing>"
    ElseIf itens.Count = 0 Then
        PrimeiroItem = "<vazia>"
    Else
        PrimeiroItem = CStr(itens(1))
    End If
End Function

' Campo da derivação (ler uma chave ausente de um Dictionary criaria a chave e
' esconderia a falha; aqui a ausência vira o marcador "<ausente>").
Private Function Campo(ByVal d As Object, ByVal chave As String) As String
    If d Is Nothing Then
        Campo = "<Nothing>"
    ElseIf Not d.Exists(chave) Then
        Campo = "<ausente>"
    Else
        Campo = CStr(d(chave))
    End If
End Function

' ------------------------------------------------------------------------------
' Textos acentuados usados nos fixtures (ChrW, encoding-rules)
' ------------------------------------------------------------------------------
Private Function T_Parana() As String
    T_Parana = "Paran" & ChrW(225)
End Function

Private Function T_Exportacoes() As String
    T_Exportacoes = "Exporta" & ChrW(231) & ChrW(245) & "es"
End Function

Private Function T_DemaisRegioesMai() As String
    T_DemaisRegioesMai = "DEMAIS REGI" & ChrW(213) & "ES"
End Function

Private Function T_CuritibaRm() As String
    T_CuritibaRm = "Curitiba e Regi" & ChrW(227) & "o Metropolitana"
End Function

' G:\Ícaro\arquivo gerencial de preços
Private Function T_Raiz() As String
    T_Raiz = "G:\" & ChrW(205) & "caro\arquivo gerencial de pre" & ChrW(231) & "os"
End Function

' ==============================================================================
' Ponto de entrada: contratos puros (Modules 1 e 1B)
' ==============================================================================
Public Sub RunPriceTablePureContractTests()
    Zerar
    TstLog "--- AUDITORIA DE CONTRATOS PUROS (SPEC-010) ---"

    Test_01_FaixasPorEstado
    Test_02_EstadoDaUfEExportacao
    Test_03_RemoverAcentos
    Test_04_IdentificacaoValida
    Test_05_Derivacao
    Test_06_AvisosDoRf16
    Test_07_TextoDaCaixa
    Test_08_Cotacao
    Test_09_Pastas
    Test_10_OrdenarPorDataDesc

    Resumo "EXECU" & ChrW(199) & ChrW(195) & "O CONCLU" & ChrW(205) & "DA (SPEC-010 / contratos puros)"
End Sub

' ------------------------------------------------------------------------------
' Teste 1: faixas do RF-16 (Critério 15, parte pura)
' ------------------------------------------------------------------------------
Private Sub Test_01_FaixasPorEstado()
    Dim uf As String
    Dim estado As String
    Dim ok As Boolean
    Dim k As Long
    Dim todasOk As Boolean
    Dim ufs As Object
    Dim ufInicio As String, estadoInicio As String
    Dim ufFim As String, estadoFim As String

    ok = PriceTable_RegiaoDoNumero("1000", uf, estado)
    Verificar ok, "01a 1000 pertence a uma faixa"
    VerificarIgual uf, "PR", "01b 1000 -> PR"
    VerificarIgual estado, T_Parana(), "01c 1000 -> Parana (com acento)"

    ok = PriceTable_RegiaoDoNumero("1999", uf, estado)
    Verificar ok And uf = "PR", "01d 1999 -> PR (limite superior)"
    ok = PriceTable_RegiaoDoNumero("2000", uf, estado)
    Verificar ok And uf = "SC", "01e 2000 -> SC"
    VerificarIgual estado, "Santa Catarina", "01f 2000 -> Santa Catarina"
    ok = PriceTable_RegiaoDoNumero("28999", uf, estado)
    Verificar ok And uf = "EX", "01g 28999 -> EX"
    VerificarIgual estado, T_Exportacoes(), "01h 28999 -> Exportacoes"
    ok = PriceTable_RegiaoDoNumero("28000", uf, estado)
    Verificar ok And uf = UF_EXPORTACAO, "01i 28000 -> UF_EXPORTACAO"
    ok = PriceTable_RegiaoDoNumero(" 1002 ", uf, estado)
    Verificar ok And uf = "PR", "01j espacos nas pontas ignorados"

    uf = "XX": estado = "YY"
    ok = PriceTable_RegiaoDoNumero("999", uf, estado)
    Verificar Not ok, "01k 999 fora das faixas"
    Verificar uf = "" And estado = "", "01l 999 limpa outUf e outEstado"
    uf = "XX": estado = "YY"
    ok = PriceTable_RegiaoDoNumero("29000", uf, estado)
    Verificar Not ok And uf = "" And estado = "", "01m 29000 fora das faixas, saidas vazias"
    uf = "XX": estado = "YY"
    ok = PriceTable_RegiaoDoNumero("abc", uf, estado)
    Verificar Not ok And uf = "" And estado = "", "01n texto nao numerico -> vazio"
    Verificar Not PriceTable_RegiaoDoNumero("", uf, estado), "01o texto vazio -> False"
    Verificar Not PriceTable_RegiaoDoNumero("10a2", uf, estado), "01p digitos com letra -> False"
    Verificar Not PriceTable_RegiaoDoNumero("-1002", uf, estado), "01q sinal negativo -> False"
    Verificar Not PriceTable_RegiaoDoNumero("1002.5", uf, estado), "01r decimal -> False"
    Verificar Not PriceTable_RegiaoDoNumero("99999999999", uf, estado), "01s texto longo sem estouro -> False"

    ' As 28 faixas: inicio e fim de cada uma, UF unica e ida e volta UF -> estado
    Set ufs = CreateObject("Scripting.Dictionary")
    todasOk = True
    For k = 1 To 28
        If Not PriceTable_RegiaoDoNumero(CStr(k * 1000), ufInicio, estadoInicio) Then todasOk = False
        If Not PriceTable_RegiaoDoNumero(CStr(k * 1000 + 999), ufFim, estadoFim) Then todasOk = False
        If ufInicio <> ufFim Or estadoInicio <> estadoFim Then todasOk = False
        If Len(ufInicio) <> 2 Or Len(estadoInicio) = 0 Then todasOk = False
        If ufs.Exists(ufInicio) Then todasOk = False Else ufs.Add ufInicio, estadoInicio
        If PriceTable_EstadoDaUf(ufInicio) <> estadoInicio Then todasOk = False
    Next k
    Verificar todasOk, "01t 28 faixas contiguas, UFs unicas e EstadoDaUf coerente"
    VerificarIgual ufs.Count, 28, "01u 28 UFs distintas"
End Sub

' ------------------------------------------------------------------------------
' Teste 2: EstadoDaUf e EhExportacao
' ------------------------------------------------------------------------------
Private Sub Test_02_EstadoDaUfEExportacao()
    VerificarIgual PriceTable_EstadoDaUf("PR"), T_Parana(), "02a PR -> Parana"
    VerificarIgual PriceTable_EstadoDaUf("pr"), T_Parana(), "02b sem diferenciar maiusculas"
    VerificarIgual PriceTable_EstadoDaUf("SP"), "S" & ChrW(227) & "o Paulo", "02c SP -> Sao Paulo"
    VerificarIgual PriceTable_EstadoDaUf("EX"), T_Exportacoes(), "02d EX -> Exportacoes"
    VerificarIgual PriceTable_EstadoDaUf("ZZ"), "", "02e UF desconhecida -> vazio"
    VerificarIgual PriceTable_EstadoDaUf(""), "", "02f UF vazia -> vazio"

    Verificar PriceTable_EhExportacao("28001"), "02g 28001 e exportacao"
    Verificar PriceTable_EhExportacao("28000"), "02h 28000 e exportacao"
    Verificar PriceTable_EhExportacao("28999"), "02i 28999 e exportacao"
    Verificar Not PriceTable_EhExportacao("1002"), "02j 1002 nao e exportacao"
    Verificar Not PriceTable_EhExportacao("27999"), "02k 27999 (PI) nao e exportacao"
    Verificar Not PriceTable_EhExportacao("29000"), "02l 29000 nao e exportacao"
    Verificar Not PriceTable_EhExportacao(""), "02m vazio nao e exportacao"
    Verificar Not PriceTable_EhExportacao("abc"), "02n texto nao e exportacao"

    Dim regioes As Variant
    regioes = PriceTable_ListarRegioes()
    VerificarIgual UBound(regioes, 1), 28, "02o ListarRegioes tem 28 faixas"
    VerificarIgual regioes(1, 1), 1000, "02p primeira faixa comeca em 1000"
    VerificarIgual regioes(1, 2), 1999, "02q primeira faixa termina em 1999"
    VerificarIgual regioes(1, 3), "PR", "02r primeira faixa e PR"
    VerificarIgual regioes(28, 3), UF_EXPORTACAO, "02s ultima faixa e EX"
    VerificarIgual regioes(28, 2), 28999, "02t ultima faixa termina em 28999"
End Sub

' ------------------------------------------------------------------------------
' Teste 3: RemoverAcentos
' ------------------------------------------------------------------------------
Private Sub Test_03_RemoverAcentos()
    VerificarIgual RemoverAcentos(T_Parana()), "Parana", "03a Parana"
    VerificarIgual RemoverAcentos("S" & ChrW(227) & "o Paulo"), "Sao Paulo", "03b Sao Paulo"
    VerificarIgual RemoverAcentos(T_Exportacoes()), "Exportacoes", "03c Exportacoes"
    VerificarIgual RemoverAcentos(ChrW(193) & ChrW(201) & ChrW(205) & ChrW(211) & ChrW(218) & _
                                  ChrW(199) & ChrW(195) & ChrW(213) & ChrW(194) & ChrW(202) & _
                                  ChrW(212) & ChrW(192) & ChrW(220)), _
                   "AEIOUCAOAEOAU", "03d maiusculas acentuadas mantem a caixa"
    VerificarIgual RemoverAcentos(ChrW(225) & ChrW(233) & ChrW(237) & ChrW(243) & ChrW(250) & _
                                  ChrW(231) & ChrW(227) & ChrW(245) & ChrW(226) & ChrW(234) & _
                                  ChrW(244) & ChrW(224) & ChrW(252)), _
                   "aeioucaoaeoau", "03e minusculas acentuadas"
    VerificarIgual RemoverAcentos("Santa Catarina 123"), "Santa Catarina 123", "03f texto sem acento inalterado"
    VerificarIgual RemoverAcentos(""), "", "03g vazio"
    Verificar StrComp(RemoverAcentos("PARANA"), RemoverAcentos(T_Parana()), vbTextCompare) = 0, _
              "03h PARANA e Parana coincidem com vbTextCompare"
End Sub

' ------------------------------------------------------------------------------
' Teste 4: IdentificacaoValida (Safezone do Step 1) e TiposFrete
' ------------------------------------------------------------------------------
Private Sub Test_04_IdentificacaoValida()
    Dim tipos As Variant

    Verificar PriceTable_IdentificacaoValida(T_DemaisRegioesMai(), "1002", "CIF"), "04a identificacao completa valida (CIF)"
    Verificar PriceTable_IdentificacaoValida("EXTERIOR", "28001", "FOB"), "04b exportacao valida (FOB)"
    Verificar PriceTable_IdentificacaoValida("  CURITIBA E RM  ", "1004", "CIF"), "04c espacos nas pontas do nome aceitos"
    Verificar PriceTable_IdentificacaoValida(String$(60, "A"), "1002", "CIF"), "04d nome com 60 caracteres valido"

    Verificar Not PriceTable_IdentificacaoValida("", "1002", "CIF"), "04e nome vazio invalido"
    Verificar Not PriceTable_IdentificacaoValida("     ", "1002", "CIF"), "04f nome so com espacos invalido"
    Verificar Not PriceTable_IdentificacaoValida(String$(61, "A"), "1002", "CIF"), "04g nome com 61 caracteres invalido"
    Verificar Not PriceTable_IdentificacaoValida("DEMAIS" & vbLf & "REGIOES", "1002", "CIF"), "04h nome com vbLf invalido"
    Verificar Not PriceTable_IdentificacaoValida("DEMAIS" & vbCr & "REGIOES", "1002", "CIF"), "04i nome com vbCr invalido"
    Verificar Not PriceTable_IdentificacaoValida("DEMAIS REGIOES" & vbCrLf, "1002", "CIF"), "04j quebra no fim do nome invalida"

    Verificar Not PriceTable_IdentificacaoValida("X", "999", "CIF"), "04k numero 999 invalido"
    Verificar Not PriceTable_IdentificacaoValida("X", "29000", "CIF"), "04l numero 29000 invalido"
    Verificar Not PriceTable_IdentificacaoValida("X", "", "CIF"), "04m numero vazio invalido"
    Verificar Not PriceTable_IdentificacaoValida("X", "abc", "CIF"), "04n numero com letras invalido"
    Verificar Not PriceTable_IdentificacaoValida("X", "001002", "CIF"), "04o numero com 6 caracteres invalido"

    Verificar Not PriceTable_IdentificacaoValida("X", "1002", ""), "04p frete vazio invalido"
    Verificar Not PriceTable_IdentificacaoValida("X", "1002", "cif"), "04q frete minusculo invalido"
    Verificar Not PriceTable_IdentificacaoValida("X", "1002", "FOB "), "04r frete com espaco invalido"
    Verificar Not PriceTable_IdentificacaoValida("X", "1002", "XYZ"), "04s frete desconhecido invalido"

    tipos = PriceTable_TiposFrete()
    VerificarIgual UBound(tipos) - LBound(tipos) + 1, 2, "04t dois tipos de frete"
    VerificarIgual tipos(LBound(tipos)), FRETE_CIF, "04u primeiro item CIF"
    VerificarIgual tipos(LBound(tipos) + 1), FRETE_FOB, "04v segundo item FOB"
    VerificarIgual NOME_MAX, 60, "04w NOME_MAX = 60"
    VerificarIgual NUMERO_MAX, 5, "04x NUMERO_MAX = 5"
End Sub

' ------------------------------------------------------------------------------
' Teste 5: DerivarIdentificacao (Critério 14 e spec-012 D3)
' ------------------------------------------------------------------------------
Private Sub Test_05_Derivacao()
    Dim d As Object
    Dim pastaTabela As String

    ' 14.1 padrão completo
    pastaTabela = T_Raiz() & "\" & T_Parana() & "\1002 - Demais Regi" & ChrW(245) & "es"
    Set d = PriceTable_DerivarIdentificacao(pastaTabela & "\1002 - PR - " & T_DemaisRegioesMai() & " - REV1.xlsm", "\")
    VerificarIgual Campo(d, "numero"), "1002", "05a numero do arquivo"
    VerificarIgual Campo(d, "uf"), "PR", "05b UF do arquivo"
    VerificarIgual Campo(d, "nome"), T_DemaisRegioesMai(), "05c nome do arquivo"
    VerificarIgual Campo(d, "revisao"), "REV1", "05d revisao do arquivo"
    VerificarIgual Campo(d, "estado_pasta"), T_Parana(), "05e estado da pasta"
    VerificarIgual Campo(d, "numero_pasta"), "1002", "05f numero da pasta da tabela"
    VerificarIgual Campo(d, "pasta_tabela"), pastaTabela, "05g caminho da pasta da tabela"

    ' 14.2 arquivo fora do padrão, pasta no padrão
    Set d = PriceTable_DerivarIdentificacao(T_Raiz() & "\" & T_Parana() & "\1004 - " & T_CuritibaRm() & "\Demonstrativo.xlsm", "\")
    VerificarIgual Campo(d, "numero"), "1004", "05h numero vem da pasta"
    VerificarIgual Campo(d, "nome"), T_CuritibaRm(), "05i nome vem da descricao da pasta"
    VerificarIgual Campo(d, "uf"), "", "05j UF vazia"
    VerificarIgual Campo(d, "revisao"), "", "05k revisao vazia"
    VerificarIgual Campo(d, "estado_pasta"), T_Parana(), "05l estado da pasta"

    ' 14.3 nome com " - " interno
    Set d = PriceTable_DerivarIdentificacao(T_Raiz() & "\" & T_Parana() & "\1010 - Norte Pioneiro\1010 - PR - NORTE - PIONEIRO - REV4.xlsm", "\")
    VerificarIgual Campo(d, "nome"), "NORTE - PIONEIRO", "05m nome com separador interno"
    VerificarIgual Campo(d, "numero"), "1010", "05n numero"
    VerificarIgual Campo(d, "revisao"), "REV4", "05o revisao REV4"

    ' 14.4 arquivo e pastas fora de qualquer padrão
    Set d = PriceTable_DerivarIdentificacao("C:\Users\fulano\Documents\Planilha qualquer.xlsm", "\")
    Verificar Campo(d, "numero") = "" And Campo(d, "uf") = "" And Campo(d, "nome") = "" And _
              Campo(d, "revisao") = "" And Campo(d, "numero_pasta") = "" And _
              Campo(d, "estado_pasta") = "" And Campo(d, "numero_arquivo") = "", _
              "05p fora do padrao: tudo vazio, sem erro"

    ' Arquivo nunca salvo: todas as chaves, todas vazias
    Set d = PriceTable_DerivarIdentificacao("Pasta1", "\")
    Verificar Campo(d, "numero") = "" And Campo(d, "pasta_tabela") = "" And Campo(d, "estado_pasta") = "", _
              "05q arquivo nunca salvo: chaves vazias"
    Set d = PriceTable_DerivarIdentificacao("", "\")
    VerificarIgual Campo(d, "revisao"), "", "05r caminho vazio: revisao vazia"

    ' Critério 12: cópia para a 1004 com o arquivo já renomeado
    Set d = PriceTable_DerivarIdentificacao(T_Raiz() & "\" & T_Parana() & "\1004 - " & T_CuritibaRm() & "\1004 - PR - CURITIBA E RM - REV1.xlsm", "\")
    VerificarIgual Campo(d, "numero"), "1004", "05s copia: numero 1004"
    VerificarIgual Campo(d, "nome"), "CURITIBA E RM", "05t copia: nome do arquivo"

    ' spec-012 D3: número do arquivo diverge da pasta -> vale a pasta
    Set d = PriceTable_DerivarIdentificacao(T_Raiz() & "\" & T_Parana() & "\1004 - Curitiba\1002 - PR - CURITIBA E RM - REV2.xlsm", "\")
    VerificarIgual Campo(d, "numero"), "1004", "05u D3: sugestao de numero usa a pasta"
    VerificarIgual Campo(d, "numero_arquivo"), "1002", "05v D3: numero do arquivo preservado"
    VerificarIgual Campo(d, "nome"), "CURITIBA E RM", "05w D3: nome continua do arquivo"
    VerificarIgual Campo(d, "uf"), "PR", "05x D3: UF continua do arquivo"

    ' Arquivo no padrão fora de pasta de tabela: número do arquivo, sem estado
    Set d = PriceTable_DerivarIdentificacao("C:\Downloads\1002 - pr - DEMAIS - rev3.xlsm", "\")
    VerificarIgual Campo(d, "numero"), "1002", "05y sem pasta de tabela: numero do arquivo"
    VerificarIgual Campo(d, "uf"), "PR", "05z UF normalizada em maiusculas"
    VerificarIgual Campo(d, "revisao"), "REV3", "05aa revisao normalizada em maiusculas"
    VerificarIgual Campo(d, "estado_pasta"), "", "05ab sem pasta de tabela: estado vazio"

    ' Separador "/" recebido por parâmetro
    Set d = PriceTable_DerivarIdentificacao("/Volumes/G/" & T_Parana() & "/1002 - Demais/1002 - PR - DEMAIS - REV1.xlsm", "/")
    VerificarIgual Campo(d, "numero"), "1002", "05ac separador / por parametro"
    VerificarIgual Campo(d, "estado_pasta"), T_Parana(), "05ad estado com separador /"

    ' Padrão incompleto no arquivo (sem nome) cai na pasta
    Set d = PriceTable_DerivarIdentificacao(T_Raiz() & "\" & T_Parana() & "\1004 - Curitiba\1004 - PR - REV1.xlsm", "\")
    VerificarIgual Campo(d, "nome"), "Curitiba", "05ae 3 blocos: nome da pasta"
    VerificarIgual Campo(d, "revisao"), "", "05af 3 blocos: sem revisao"
End Sub

' ------------------------------------------------------------------------------
' Teste 6: ValidarIdentificacao (avisos do RF-16; Critério 15, parte pura)
' ------------------------------------------------------------------------------
Private Sub Test_06_AvisosDoRf16()
    Dim d As Object
    Dim avisos As Collection
    Dim msgEstado As String
    Dim msgUf As String
    Dim msgNumero As String
    Dim msgFora As String
    Dim msgDestino As String

    Set d = PriceTable_DerivarIdentificacao(T_Raiz() & "\" & T_Parana() & "\1002 - Demais Regi" & ChrW(245) & "es\1002 - PR - " & T_DemaisRegioesMai() & " - REV1.xlsm", "\")

    Set avisos = PriceTable_ValidarIdentificacao("1002", d, T_Parana())
    VerificarIgual avisos.Count, 0, "06a tudo coerente: nenhum aviso"
    Set avisos = PriceTable_ValidarIdentificacao("1002", d, "PARANA")
    VerificarIgual avisos.Count, 0, "06b destino sem acento e em maiusculas coincide"
    Set avisos = PriceTable_ValidarIdentificacao("1002", d, "PR")
    VerificarIgual avisos.Count, 0, "06c destino informado como sigla coincide"

    ' Critério 15: 2005 num arquivo da pasta Paraná
    msgEstado = "A tabela 2005 pertence a Santa Catarina, mas o arquivo est" & ChrW(225) & " na pasta " & T_Parana() & "."
    msgUf = "O nome do arquivo indica PR, mas a tabela 2005 " & ChrW(233) & " de SC."
    msgNumero = "O n" & ChrW(250) & "mero digitado (2005) " & ChrW(233) & " diferente do n" & ChrW(250) & "mero do arquivo/pasta (1002)."
    Set avisos = PriceTable_ValidarIdentificacao("2005", d, "")
    Verificar Contem(avisos, msgEstado), "06d 2005 na pasta Parana: aviso de estado divergente"
    Verificar Contem(avisos, msgUf), "06e 2005: aviso de UF do arquivo"
    Verificar Contem(avisos, msgNumero), "06f 2005: aviso de numero diferente do arquivo/pasta"
    VerificarIgual avisos.Count, 3, "06g 2005: exatamente 3 avisos (numero de arquivo e pasta iguais)"
    VerificarIgual PrimeiroItem(avisos), msgEstado, "06h ordem do RF-16: estado da pasta primeiro"

    ' 999: fora das faixas
    msgFora = "N" & ChrW(250) & "mero fora das faixas de tabela conhecidas."
    Set avisos = PriceTable_ValidarIdentificacao("999", d, "")
    Verificar Contem(avisos, msgFora), "06i 999: numero fora das faixas"
    VerificarIgual PrimeiroItem(avisos), msgFora, "06j fora das faixas e o primeiro aviso"

    ' UF de destino (E9) divergente
    msgDestino = "A UF de destino da precifica" & ChrW(231) & ChrW(227) & "o " & ChrW(233) & _
                 " Santa Catarina, mas a tabela 1002 " & ChrW(233) & " de " & T_Parana() & "."
    Set avisos = PriceTable_ValidarIdentificacao("1002", d, "Santa Catarina")
    VerificarIgual avisos.Count, 1, "06k destino divergente: um aviso"
    Verificar Contem(avisos, msgDestino), "06l texto do aviso de destino"

    ' Exportações: o aviso de destino não se aplica
    Set d = PriceTable_DerivarIdentificacao(T_Raiz() & "\" & T_Exportacoes() & "\28001 - Exterior\28001 - EX - EXTERIOR - REV1.xlsm", "\")
    Set avisos = PriceTable_ValidarIdentificacao("28001", d, T_Parana())
    VerificarIgual avisos.Count, 0, "06m exportacao: sem aviso de destino, pasta Exportacoes coincide"

    ' spec-012 D3: arquivo 1002 na pasta 1004, número sugerido (1004) mantido
    Set d = PriceTable_DerivarIdentificacao(T_Raiz() & "\" & T_Parana() & "\1004 - Curitiba\1002 - PR - CURITIBA E RM - REV2.xlsm", "\")
    Set avisos = PriceTable_ValidarIdentificacao(Campo(d, "numero"), d, "")
    VerificarIgual avisos.Count, 1, "06n D3: um aviso"
    Verificar Contem(avisos, "O n" & ChrW(250) & "mero digitado (1004) " & ChrW(233) & " diferente do n" & ChrW(250) & "mero do arquivo/pasta (1002)."), _
              "06o D3: aviso cita o numero do arquivo"
    Set avisos = PriceTable_ValidarIdentificacao("1006", d, "")
    VerificarIgual avisos.Count, 2, "06p numero diferente do arquivo e da pasta: dois avisos"

    ' Sem derivação (Nothing) e número vazio
    Set avisos = PriceTable_ValidarIdentificacao("1002", Nothing, "")
    VerificarIgual avisos.Count, 0, "06q derivacao Nothing: sem erro e sem aviso"
    Set avisos = PriceTable_ValidarIdentificacao("", d, "")
    VerificarIgual avisos.Count, 0, "06r numero vazio: sem aviso"
End Sub

' ------------------------------------------------------------------------------
' Teste 7: TextoIdentificacao (RF-05, RF-14 e RF-20)
' ------------------------------------------------------------------------------
Private Sub Test_07_TextoDaCaixa()
    Dim sp As String
    Dim prefixoTabela As String
    Dim confirme As String

    sp = " " & ChrW(183) & " "
    prefixoTabela = "Tabela n" & ChrW(186) & " "
    confirme = "(confirme a identifica" & ChrW(231) & ChrW(227) & "o)"

    VerificarIgual PriceTable_TextoIdentificacao(T_DemaisRegioesMai(), "1002", "PR", "CIF", "REV1"), _
                   T_DemaisRegioesMai() & vbLf & prefixoTabela & "1002" & sp & "PR" & sp & "CIF" & sp & "REV1", _
                   "07a texto completo"
    VerificarIgual PriceTable_TextoIdentificacao("X", "1002", "", "FOB", ""), _
                   "X" & vbLf & prefixoTabela & "1002" & sp & "FOB", _
                   "07b sem UF e sem revisao: separadores omitidos"
    VerificarIgual PriceTable_TextoIdentificacao("X", "1002", "PR", "", "REV2"), _
                   "X" & vbLf & prefixoTabela & "1002" & sp & "PR" & sp & "REV2", _
                   "07c sem frete (Criterio 13)"
    VerificarIgual PriceTable_TextoIdentificacao("X", "1002", "PR", "CIF", "REV1", True), _
                   "X" & vbLf & prefixoTabela & "1002" & sp & "PR" & sp & "CIF" & sp & "REV1" & vbLf & confirme, _
                   "07d herdada: terceira linha de confirmacao"
    VerificarIgual PriceTable_TextoIdentificacao("EXTERIOR", "28001", "EX", "FOB", "REV1", False, 5.15), _
                   "EXTERIOR" & vbLf & prefixoTabela & "28001" & sp & "EX" & sp & "FOB" & sp & "US$ 5,1500" & sp & "REV1", _
                   "07e exportacao: cotacao antes da revisao (Criterio 17)"
    VerificarIgual PriceTable_TextoIdentificacao("X", "1002", "PR", "CIF", "REV1", False, 0), _
                   "X" & vbLf & prefixoTabela & "1002" & sp & "PR" & sp & "CIF" & sp & "REV1", _
                   "07f cotacao zero omitida"
    VerificarIgual PriceTable_TextoIdentificacao("X", "", "", "", ""), "X", "07g so o nome: uma linha"
End Sub

' ------------------------------------------------------------------------------
' Teste 8: CotacaoValida e FormatarCotacao (Critério 17, parte pura)
' ------------------------------------------------------------------------------
Private Sub Test_08_Cotacao()
    Dim v As Double

    Verificar PriceTable_CotacaoValida("5,15", v), "08a 5,15 valida"
    VerificarAprox v, 5.15, "08b 5,15 -> 5.15"
    v = 0
    Verificar PriceTable_CotacaoValida("5.15", v), "08c 5.15 valida"
    VerificarAprox v, 5.15, "08d 5.15 -> 5.15"
    Verificar PriceTable_CotacaoValida("5,1234", v), "08e 4 casas validas"
    VerificarAprox v, 5.1234, "08f 5,1234 -> 5.1234"
    Verificar PriceTable_CotacaoValida(" 5 ", v), "08g inteiro com espacos valido"
    VerificarAprox v, 5#, "08h 5 -> 5"
    Verificar PriceTable_CotacaoValida("0,5", v), "08i menor que 1 valida"

    v = 99
    Verificar Not PriceTable_CotacaoValida("0", v), "08j 0 recusado"
    VerificarAprox v, 0#, "08k recusado zera outValor"
    Verificar Not PriceTable_CotacaoValida("-1", v), "08l -1 recusado"
    Verificar Not PriceTable_CotacaoValida("abc", v), "08m abc recusado"
    Verificar Not PriceTable_CotacaoValida("5,12345", v), "08n 5 casas decimais recusado"
    Verificar Not PriceTable_CotacaoValida("", v), "08o vazio recusado"
    Verificar Not PriceTable_CotacaoValida("0,0000", v), "08p zero com casas recusado"
    Verificar Not PriceTable_CotacaoValida("1.234,56", v), "08q separador de milhar recusado"
    Verificar Not PriceTable_CotacaoValida("5,", v), "08r separador sem decimais recusado"
    Verificar Not PriceTable_CotacaoValida(",5", v), "08s separador sem inteiro recusado"
    Verificar Not PriceTable_CotacaoValida("R$ 5,15", v), "08t simbolo de moeda recusado"

    VerificarIgual PriceTable_FormatarCotacao(5.15), "5,1500", "08u FormatarCotacao(5.15) = 5,1500"
    VerificarIgual PriceTable_FormatarCotacao(5), "5,0000", "08v inteiro com 4 casas"
    VerificarIgual PriceTable_FormatarCotacao(0.5), "0,5000", "08w menor que 1"
    VerificarIgual PriceTable_FormatarCotacao(1234.5678), "1234,5678", "08x sem separador de milhar"
    VerificarIgual PriceTable_FormatarCotacao(5.12345678), "5,1235", "08y arredonda para 4 casas"
End Sub

' ------------------------------------------------------------------------------
' Teste 9: PastaDoCaminho e MesmaPasta (RF-03)
' ------------------------------------------------------------------------------
Private Sub Test_09_Pastas()
    Dim pasta As String
    pasta = T_Raiz() & "\" & T_Parana() & "\1002 - Demais"

    VerificarIgual PriceTable_PastaDoCaminho(pasta & "\1002 - PR - DEMAIS - REV1.xlsm", "\"), pasta, "09a pasta do caminho"
    VerificarIgual PriceTable_PastaDoCaminho("Pasta1", "\"), "", "09b sem separador -> vazio"
    VerificarIgual PriceTable_PastaDoCaminho("", "\"), "", "09c caminho vazio -> vazio"

    Verificar PriceTable_MesmaPasta(pasta & "\1002 - PR - DEMAIS - REV1.xlsm", _
                                    UCase$(pasta) & "\1002 - PR - DEMAIS - REV2.xlsm", "\"), _
              "09d mesma pasta sem diferenciar maiusculas (nova revisao, RF-17)"
    Verificar Not PriceTable_MesmaPasta(pasta & "\1002 - PR - DEMAIS - REV3.xlsm", _
                                        T_Raiz() & "\" & T_Parana() & "\1004 - Curitiba\1004 - PR - CURITIBA E RM - REV1.xlsm", "\"), _
              "09e outra pasta (heranca, RF-14)"
    Verificar Not PriceTable_MesmaPasta("", pasta & "\x.xlsm", "\"), "09f origem vazia -> False"
    Verificar Not PriceTable_MesmaPasta("Pasta1", "Pasta1", "\"), "09g arquivos nunca salvos -> False"
End Sub

' ------------------------------------------------------------------------------
' Teste 10: OrdenarPorDataDesc (Safezone do Step 1)
' ------------------------------------------------------------------------------
Private Sub Test_10_OrdenarPorDataDesc()
    Dim lista As Variant
    Dim r As Variant
    Dim m() As Variant

    r = PriceTable_OrdenarPorDataDesc(Empty)
    Verificar IsEmpty(r), "10a lista vazia (Empty) -> Empty"

    ReDim m(1 To 3, 1 To 5)
    m(1, 1) = "C:\csv\a.csv": m(1, 2) = "A": m(1, 3) = "1002": m(1, 4) = CDate(DateSerial(2026, 11, 10) + TimeSerial(9, 0, 0)): m(1, 5) = "REV1"
    m(2, 1) = "C:\csv\b.csv": m(2, 2) = "B": m(2, 3) = "1002": m(2, 4) = CDate(DateSerial(2026, 11, 28) + TimeSerial(14, 30, 0)): m(2, 5) = "REV2"
    m(3, 1) = "C:\csv\c.csv": m(3, 2) = "C": m(3, 3) = "1002": m(3, 4) = CDate(DateSerial(2026, 11, 15) + TimeSerial(8, 0, 0)): m(3, 5) = "REV1"
    lista = m

    r = PriceTable_OrdenarPorDataDesc(lista)
    VerificarIgual LBound(r, 1) & "-" & UBound(r, 1) & "/" & LBound(r, 2) & "-" & UBound(r, 2), "1-3/1-5", "10b limites preservados"
    VerificarIgual r(1, 1), "C:\csv\b.csv", "10c mais recente primeiro (28/11)"
    VerificarIgual r(2, 1), "C:\csv\c.csv", "10d depois 15/11"
    VerificarIgual r(3, 1), "C:\csv\a.csv", "10e mais antiga por ultimo (10/11)"
    VerificarIgual r(1, 5), "REV2", "10f linha inteira acompanha a data"
    Verificar VarType(r(1, 4)) = vbDate, "10g data continua Date"
    VerificarIgual lista(1, 1), "C:\csv\a.csv", "10h entrada nao e alterada"

    ' Empate mantém a ordem de origem
    m(3, 4) = m(2, 4)
    r = PriceTable_OrdenarPorDataDesc(m)
    VerificarIgual r(1, 1) & "|" & r(2, 1), "C:\csv\b.csv|C:\csv\c.csv", "10i empate: ordem estavel"
End Sub

' ==============================================================================
' Ponto de entrada: interface (Steps 2 a 8)
' Roda no demonstrativo: precisa da CfPcfic, do mod_PriceTable_UiAdapter e dos
' formulários frmSalvarPrecificacao e frmSelecionarPrecificacao.
'   - Critério 2 (geometria), 3 (formatação), 4 (ocultar a coluna A),
'     5 (sem duplicar), 7 (integração ausente), 8 (performance),
'     12 e 13 (abertura do demonstrativo),
'     15 e 16 (formulário), 17 (cotação), 18 (campos da geração),
'     19 (DefinirIdentificacao), o estado do RF-03 e 20 (Salvar como e
'     Nova revisão).
'   - Os formulários são carregados sem Show: o teste muda os controles e
'     "clica" nos botões com CommandButton.Value = True.
'   - Os nomes cfg_*, a caixa e a coluna A são guardados antes e devolvidos no
'     fim, inclusive em erro.
' ==============================================================================
Public Sub RunPriceTableUiContractTests()
    Dim errNum As Long, errDesc As String, errSrc As String

    Zerar
    TstLog "--- AUDITORIA DE CONTRATOS DE INTERFACE (SPEC-010) ---"

    If AbaTeste() Is Nothing Then
        Verificar False, "00 tabela " & TABELA_PRECIFICACAO & " encontrada (rode no demonstrativo)"
        Resumo "EXECU" & ChrW(199) & ChrW(195) & "O INTERROMPIDA (SPEC-010 / interface)"
        Exit Sub
    End If
    If ThisWorkbook.ProtectStructure Then
        Verificar False, "00 estrutura da pasta de trabalho desprotegida (pre-requisito da gravacao)"
        Resumo "EXECU" & ChrW(199) & ChrW(195) & "O INTERROMPIDA (SPEC-010 / interface)"
        Exit Sub
    End If

    Call GuardarIdentificacao
    PriceTable_DefinirModoTeste True
    On Error GoTo Falha

    UiTest_11_DefinirIdentificacao
    UiTest_12_GeometriaEFormatacao
    UiTest_13_OcultarColunaA
    UiTest_14_AtualizarSemDuplicar
    UiTest_15_EstadoDaIdentificacao
    UiTest_16_LeituraDosNomes
    UiTest_17_IntegracaoAusente
    UiTest_18_FormSalvar
    UiTest_19_FormSelecionar
    UiTest_20_Performance
    UiTest_21_AoAbrirDemonstrativo
    UiTest_22_BarraDeStatus
    UiTest_23_BloqueioSalvarComo
    UiTest_24_PlanejarNovaRevisao
    UiTest_25_NovaRevisaoPontaAPonta

    On Error GoTo 0
    Call RestaurarIdentificacao
    Resumo "EXECU" & ChrW(199) & ChrW(195) & "O CONCLU" & ChrW(205) & "DA (SPEC-010 / interface)"
    Exit Sub

Falha:
    errNum = Err.Number: errDesc = Err.Description: errSrc = Err.Source
    Call RestaurarIdentificacao
    TstLog "![ERRO] " & errNum & ": " & errDesc
    TstFalhar errNum, errSrc, errDesc
End Sub

' ------------------------------------------------------------------------------
' Teste 11: PriceTable_DefinirIdentificacao (Critério 19, RF-18)
' ------------------------------------------------------------------------------
Private Sub UiTest_11_DefinirIdentificacao()
    Dim ok As Variant
    Dim esperado As String
    Dim txt As String

    Call LimparIdentificacao
    VerificarIgual PriceTable_EstadoIdentificacao(), ID_AUSENTE, "11a sem cfg_*: identificacao ausente"

    Verificar Not PriceTable_DefinirIdentificacao("TESTE", "999", "CIF"), "11b numero 999: False"
    VerificarIgual RefersToDe(NOME_CFG_NOME), AUSENTE, "11c numero 999: nada gravado"
    Verificar CaixaAtual() Is Nothing, "11d numero 999: caixa nao criada"
    Verificar Not PriceTable_DefinirIdentificacao("TESTE", "1002", "cif"), "11e frete fora de CIF/FOB: False"
    Verificar Not PriceTable_DefinirIdentificacao("   ", "1002", "CIF"), "11f nome vazio: False"
    Verificar Not PriceTable_DefinirIdentificacao("TESTE", "28001", "FOB", -1), "11g cotacao negativa: False"
    VerificarIgual RefersToDe(NOME_CFG_NOME), AUSENTE, "11h entradas invalidas: nada gravado"

    ok = Application.Run("'" & Replace(ThisWorkbook.Name, "'", "''") & "'!PriceTable_DefinirIdentificacao", _
                         "CURITIBA E RM", "1004", "CIF")
    Verificar CBool(ok), "11i Application.Run DefinirIdentificacao: True"
    VerificarIgual PriceTable_ObterNomeTabela(), "CURITIBA E RM", "11j cfg_NomeTabelaPrecos"
    VerificarIgual PriceTable_ObterNumeroTabela(), "1004", "11k cfg_NumeroTabelaPrecos"
    VerificarIgual PriceTable_ObterTipoFrete(), "CIF", "11l cfg_TipoFreteTabela"
    Verificar Not ThisWorkbook.Names(NOME_CFG_NOME).Visible, "11m nome definido oculto"
    If Len(ThisWorkbook.FullName) <= 250 Then
        VerificarIgual RefersToDe(NOME_CFG_ORIGEM), "=""" & Replace(ThisWorkbook.FullName, """", """""") & """", _
                       "11n cfg_OrigemIdentificacao = FullName"
    End If
    If Len(ThisWorkbook.Path) > 0 Then
        VerificarIgual PriceTable_EstadoIdentificacao(), ID_IDENTIFICADA, "11o estado: identificada"
    Else
        TstLog " [SKIP] 11o arquivo nunca salvo: estado identificado depende da pasta"
    End If

    Verificar Not CaixaAtual() Is Nothing, "11p caixa criada"
    VerificarIgual ContarCaixas(), 1, "11q uma unica caixa"
    txt = TextoCaixa()
    esperado = "CURITIBA E RM" & vbLf & "Tabela n" & ChrW(186) & " 1004 " & ChrW(183) & " PR " & ChrW(183) & " CIF"
    VerificarIgual Left$(txt, Len(esperado)), esperado, "11r texto da caixa (nome, numero, UF, frete)"
    VerificarIgual txt, PriceTable_TextoIdentificacao("CURITIBA E RM", "1004", "PR", "CIF", RevisaoAtual()), _
                   "11s texto da caixa com a revisao do arquivo atual"
    Verificar InStr(1, txt, "(confirme", vbTextCompare) = 0, "11t sem linha de confirmacao"
    VerificarIgual PriceTable_UltimaMensagem(), vbNullString, "11u nenhuma mensagem exibida"
End Sub

' ------------------------------------------------------------------------------
' Teste 12: geometria e formatação da caixa (Critérios 2 e 3)
' ------------------------------------------------------------------------------
Private Sub UiTest_12_GeometriaEFormatacao()
    Dim ws As Worksheet
    Dim shp As Shape

    Set ws = AbaTeste()
    ' A caixa e criada mesmo com a coluna A oculta (so a geometria depende dela)
    Call PriceTable_DefinirIdentificacao("TABELA GEOMETRIA", "1002", "CIF")
    If ws.Columns(1).Hidden Then
        TstLog " [SKIP] 12 coluna A oculta: geometria nao conferida"
    Else
        Set shp = CaixaAtual()
        Verificar Abs(shp.Left - ws.Range("A1").Left) <= 0.5, "12a Left = A1.Left"
        Verificar Abs(shp.Top - ws.Range("A1").Top) <= 0.5, "12b Top = A1.Top"
        Verificar Abs(shp.Width - ws.Range("A1").Width) <= 0.5, "12c Width = largura da coluna A"
        Verificar Abs(shp.Height - ws.Range("A1:A8").Height) <= 0.5, "12d Height = linhas 1 a 8"
    End If

    Set shp = CaixaAtual()
    With shp.TextFrame2.TextRange.Font
        VerificarIgual .Name, "Aptos", "12e fonte Aptos"
        VerificarIgual .Bold, msoTrue, "12f negrito"
        VerificarIgual .Size, 14, "12g tamanho 14"
        VerificarIgual .Fill.ForeColor.RGB, RGB(255, 255, 255), "12h fonte branca"
    End With
    VerificarIgual shp.TextFrame2.WordWrap, msoTrue, "12i quebra de texto"
    VerificarIgual shp.TextFrame2.AutoSize, msoAutoSizeNone, "12j sem redimensionar ao texto"
    VerificarIgual shp.Placement, xlMoveAndSize, "12k mover e dimensionar com celulas"
    VerificarIgual shp.Fill.ForeColor.RGB, RGB(20, 66, 114), "12l preenchimento ceruleo"
    VerificarIgual shp.Line.Visible, msoFalse, "12m sem contorno"
    VerificarIgual shp.TextFrame2.VerticalAnchor, msoAnchorMiddle, "12n centralizado na vertical"
    VerificarIgual shp.TextFrame2.TextRange.ParagraphFormat.Alignment, msoAlignCenter, "12o centralizado na horizontal"
    Verificar InStr(1, shp.OnAction, MACRO_EDITAR_IDENTIFICACAO, vbTextCompare) > 0, "12p OnAction = " & MACRO_EDITAR_IDENTIFICACAO
    Verificar shp.Locked, "12q forma bloqueada (Locked)"
    Verificar InStr(1, shp.AlternativeText, "1002", vbBinaryCompare) > 0, "12r AlternativeText com o numero"
End Sub

' ------------------------------------------------------------------------------
' Teste 13: ocultar e reexibir a coluna A (Critério 4)
' ------------------------------------------------------------------------------
Private Sub UiTest_13_OcultarColunaA()
    Dim ws As Worksheet
    Dim protecao As Variant
    Dim textoAntes As String

    Set ws = AbaTeste()
    If ws.Columns(1).Hidden Then
        TstLog " [SKIP] 13 coluna A ja estava oculta"
        Exit Sub
    End If

    Call PriceTable_DefinirIdentificacao("TABELA COLUNA", "1002", "FOB")
    textoAntes = TextoCaixa()

    protecao = PriceTable_DesprotegerAba(ws)
    ws.Columns(1).Hidden = True
    Verificar CaixaAtual().Width < 1, "13a coluna A oculta: caixa some (largura 0)"
    ws.Columns(1).Hidden = False
    Call PriceTable_RestaurarProtecaoAba(ws, protecao)
    Verificar Abs(CaixaAtual().Width - ws.Range("A1").Width) <= 0.5, "13b reexibida: largura da coluna A"
    Verificar Abs(CaixaAtual().Left - ws.Range("A1").Left) <= 0.5, "13c reexibida: mesma posicao"
    VerificarIgual TextoCaixa(), textoAntes, "13d reexibida: mesmo texto"

    ' Sincronizar com a coluna oculta e reexibir (pipeline 3.2)
    protecao = PriceTable_DesprotegerAba(ws)
    ws.Columns(1).Hidden = True
    Call PriceTable_RestaurarProtecaoAba(ws, protecao)
    Call PriceTable_DefinirIdentificacao("TABELA OCULTA", "1002", "CIF")
    protecao = PriceTable_DesprotegerAba(ws)
    ws.Columns(1).Hidden = False
    Call PriceTable_RestaurarProtecaoAba(ws, protecao)
    Verificar Abs(CaixaAtual().Width - ws.Range("A1").Width) <= 0.5, "13e sincronizada oculta: volta com a largura da coluna A"
    Verificar Abs(CaixaAtual().Height - ws.Range("A1:A8").Height) <= 0.5, "13f sincronizada oculta: altura das linhas 1 a 8"
End Sub

' ------------------------------------------------------------------------------
' Teste 14: atualizar três vezes sem duplicar (Critérios 5, 16 e 17)
' ------------------------------------------------------------------------------
Private Sub UiTest_14_AtualizarSemDuplicar()
    Dim txt As String
    Dim sepPartes As String
    Dim ws As Worksheet
    Dim protecao As Variant

    sepPartes = " " & ChrW(183) & " "

    Call PriceTable_DefinirIdentificacao("TABELA A", "1002", "FOB")
    Call PriceTable_SincronizarCaixaIdentificacao("TABELA A", "1002", "FOB")
    Call PriceTable_DefinirIdentificacao("TABELA B", "2005", "CIF")
    Call PriceTable_DefinirIdentificacao("TABELA C", "28001", "FOB", 5.15)
    VerificarIgual ContarCaixas(), 1, "14a uma unica caixa apos tres alteracoes"

    txt = TextoCaixa()
    VerificarIgual Left$(txt, 9), "TABELA C" & vbLf, "14b texto da ultima confirmacao"
    VerificarAprox PriceTable_ObterCotacaoDolar(), 5.15, "14c cotacao gravada"
    VerificarIgual RefersToDe(NOME_CFG_COTACAO), "=""5.15""", "14d cotacao em numero invariante"
    Verificar InStr(1, txt, "28001" & sepPartes & "EX" & sepPartes & "FOB" & sepPartes & "US$ 5,1500", vbBinaryCompare) > 0, _
              "14e caixa de Exportacoes com a cotacao (Criterio 17)"

    Call PriceTable_DefinirIdentificacao("TABELA C", "1002", "CIF", 5.15)
    txt = TextoCaixa()
    VerificarAprox PriceTable_ObterCotacaoDolar(), 0, "14f fora de Exportacoes a cotacao e descartada"
    Verificar InStr(1, txt, "US$", vbBinaryCompare) = 0, "14g caixa sem cotacao fora de Exportacoes"
    Verificar InStr(1, txt, "1002" & sepPartes & "PR" & sepPartes & "CIF", vbBinaryCompare) > 0, _
              "14h troca de FOB para CIF refletida na caixa (Criterio 16)"

    ' Caixa apagada pelo usuário é recriada (RF-07)
    Set ws = AbaTeste()
    protecao = PriceTable_DesprotegerAba(ws)
    CaixaAtual().Delete
    Call PriceTable_RestaurarProtecaoAba(ws, protecao)
    Call PriceTable_SincronizarCaixaIdentificacao("TABELA C", "1002", "CIF")
    VerificarIgual ContarCaixas(), 1, "14i caixa apagada e recriada"
End Sub

' ------------------------------------------------------------------------------
' Teste 15: estado da identificação (RF-03, RF-14, RF-17)
' ------------------------------------------------------------------------------
Private Sub UiTest_15_EstadoDaIdentificacao()
    Dim sep As String

    If Len(ThisWorkbook.Path) = 0 Then
        TstLog " [SKIP] 15 arquivo nunca salvo: o estado depende da pasta"
        Exit Sub
    End If
    sep = Application.PathSeparator

    Call PriceTable_DefinirIdentificacao("TABELA D", "1004", "CIF")
    VerificarIgual PriceTable_EstadoIdentificacao(), ID_IDENTIFICADA, "15a recem gravada: identificada"
    Verificar PriceTable_PrecificacaoIdentificada(), "15b PrecificacaoIdentificada = True"

    GravarCfg NOME_CFG_ORIGEM, ThisWorkbook.Path & sep & "1004 - PR - TABELA D - REV9.xlsm"
    VerificarIgual PriceTable_EstadoIdentificacao(), ID_IDENTIFICADA, "15c mesma pasta, outro arquivo: identificada (RF-17)"

    GravarCfg NOME_CFG_ORIGEM, ThisWorkbook.Path & sep & "outra pasta" & sep & ThisWorkbook.Name
    VerificarIgual PriceTable_EstadoIdentificacao(), ID_HERDADA, "15d outra pasta: herdada (RF-14)"
    Verificar Not PriceTable_PrecificacaoIdentificada(), "15e herdada nao conta como identificada"

    Call ApagarNome(NOME_CFG_ORIGEM)
    VerificarIgual PriceTable_EstadoIdentificacao(), ID_HERDADA, "15f sem origem gravada: herdada"

    GravarCfg NOME_CFG_ORIGEM, ThisWorkbook.FullName
    GravarCfg NOME_CFG_FRETE, "fob"
    VerificarIgual PriceTable_ObterTipoFrete(), vbNullString, "15g frete minusculo equivale a vazio"
    VerificarIgual PriceTable_EstadoIdentificacao(), ID_AUSENTE, "15h sem frete valido: ausente"

    GravarCfg NOME_CFG_FRETE, "FOB"
    Call ApagarNome(NOME_CFG_NUMERO)
    VerificarIgual PriceTable_EstadoIdentificacao(), ID_AUSENTE, "15i sem numero: ausente"
End Sub

' ------------------------------------------------------------------------------
' Teste 16: leitura e gravação dos nomes definidos (Input/Output Contract 01)
' ------------------------------------------------------------------------------
Private Sub UiTest_16_LeituraDosNomes()
    ThisWorkbook.Names.Add Name:=NOME_CFG_NOME, RefersTo:="=""AB""""C""", Visible:=False
    VerificarIgual PriceTable_ObterNomeTabela(), "AB""C", "16a aspas internas"
    ThisWorkbook.Names.Add Name:=NOME_CFG_NOME, RefersTo:="=""abc""&""def""", Visible:=False
    VerificarIgual PriceTable_ObterNomeTabela(), "abcdef", "16b texto em partes unidas por &"
    ThisWorkbook.Names.Add Name:=NOME_CFG_NOME, RefersTo:="=1+1", Visible:=False
    VerificarIgual PriceTable_ObterNomeTabela(), vbNullString, "16c formula que nao e texto: vazio"
    Call ApagarNome(NOME_CFG_NOME)
    VerificarIgual PriceTable_ObterNomeTabela(), vbNullString, "16d nome inexistente: vazio"

    GravarCfg NOME_CFG_COTACAO, "abc"
    VerificarAprox PriceTable_ObterCotacaoDolar(), 0, "16e cotacao nao numerica: 0"
    GravarCfg NOME_CFG_COTACAO, "-2"
    VerificarAprox PriceTable_ObterCotacaoDolar(), 0, "16f cotacao negativa: 0"
    GravarCfg NOME_CFG_COTACAO, "5.15"
    VerificarAprox PriceTable_ObterCotacaoDolar(), 5.15, "16g cotacao 5.15"

    Verificar PriceTable_DefinirIdentificacao("TAB ""X""", "1002", "CIF"), "16h nome com aspas aceito"
    VerificarIgual PriceTable_ObterNomeTabela(), "TAB ""X""", "16i nome com aspas lido de volta"
End Sub

' ------------------------------------------------------------------------------
' Teste 17: integração ausente (Critério 7; só a spec-008 pode faltar, a
' spec-011 é chamada diretamente e vai no mesmo projeto)
' ------------------------------------------------------------------------------
Private Sub UiTest_17_IntegracaoAusente()
    Dim ok As Boolean
    Dim r As Variant
    Dim n As String, nu As String, fr As String
    Dim co As Double

    Call PriceTable_DefinirIdentificacao("TABELA E", "1002", "CIF")
    PriceTable_DefinirModoTeste True

    r = PriceTable_ExecutarIntegracaoTeste("PriceTable_MacroInexistente_Teste010", "spec-008", ok)
    Verificar Not ok, "17a macro ausente: integracao nao concluida"
    Verificar IsEmpty(r), "17b macro ausente: retorno Empty"
    VerificarIgual PriceTable_UltimaMensagem(), _
                   "Esta etapa depende da spec-008, que ainda n" & ChrW(227) & "o est" & ChrW(225) & " instalada.", _
                   "17c mensagem do Criterio 7"
    VerificarIgual PriceTable_ObterNomeTabela(), "TABELA E", "17d identificacao mantida"
    VerificarIgual ContarCaixas(), 1, "17e caixa mantida"

    PriceTable_DefinirModoTeste True
    Call PriceTable_TentarRecuperarIdentificacao(n, nu, fr, co)
    VerificarIgual PriceTable_UltimaMensagem(), vbNullString, "17f recuperacao nunca mostra mensagem"
End Sub

' ------------------------------------------------------------------------------
' Teste 18: frmSalvarPrecificacao (Step 2, Critérios 15, 16 e 17)
' ------------------------------------------------------------------------------
Private Sub UiTest_18_FormSalvar()
    Dim frm As Object
    Dim der As Object
    Dim v As Variant
    Dim i As Long

    Set frm = NovoFormulario("frmSalvarPrecificacao")
    If frm Is Nothing Then Exit Sub

    ' Demonstrativo novo: vazio
    frm.Carregar vbNullString, vbNullString, vbNullString, Nothing, vbNullString
    Verificar Not Ctl(frm, "btnSalvar").Enabled, "18a vazio: Salvar desabilitado"
    VerificarIgual Ctl(frm, "cmbTipoFrete").ListIndex, -1, "18b frete sem selecao"
    VerificarIgual Ctl(frm, "cmbTipoFrete").Style, fmStyleDropDownList, "18c frete em lista fechada"
    VerificarIgual Ctl(frm, "txtNome").MaxLength, 60, "18d nome ate 60 caracteres"
    VerificarIgual Ctl(frm, "txtNumero").MaxLength, 5, "18e numero ate 5 caracteres"
    Verificar Not Ctl(frm, "txtCotacaoDolar").Visible, "18f cotacao oculta sem numero de Exportacoes"

    ' Nome e número válidos, sem frete (Critério 16)
    Set der = PriceTable_DerivarIdentificacao(T_Raiz() & "\" & T_Parana() & "\1002 - Demais Regi" & ChrW(245) & "es\1002 - PR - " & _
                                             T_DemaisRegioesMai() & " - REV1.xlsm", "\")
    frm.Carregar T_DemaisRegioesMai(), "1002", vbNullString, der, vbNullString
    Verificar Not Ctl(frm, "btnSalvar").Enabled, "18g nome e numero validos sem frete: Salvar desabilitado"
    VerificarIgual Ctl(frm, "lblEstadoUf").Caption, "Estado / UF: " & T_Parana() & " (PR)", "18h Estado / UF pela faixa"
    VerificarIgual Ctl(frm, "lblRevisao").Caption, "Revis" & ChrW(227) & "o: REV1", "18i revisao do arquivo"
    Verificar Not Ctl(frm, "lblAvisos").Visible, "18j sem avisos"
    Ctl(frm, "cmbTipoFrete").ListIndex = 1
    Verificar Ctl(frm, "btnSalvar").Enabled, "18k com FOB escolhido: Salvar habilitado"

    ' Faixas e avisos (Critério 15)
    Ctl(frm, "txtNumero").Text = "999"
    Verificar Not Ctl(frm, "btnSalvar").Enabled, "18l numero 999: Salvar desabilitado"
    Ctl(frm, "txtNumero").Text = "2005"
    Verificar Ctl(frm, "lblAvisos").Visible, "18m numero 2005 na pasta Parana: aviso visivel"
    Verificar InStr(1, Ctl(frm, "lblAvisos").Caption, "Santa Catarina", vbBinaryCompare) > 0, "18n aviso cita Santa Catarina"
    Verificar Ctl(frm, "btnSalvar").Enabled, "18o aviso nao bloqueia o Salvar"
    Ctl(frm, "txtNumero").Text = "10a02"
    VerificarIgual Ctl(frm, "txtNumero").Text, "1002", "18p numero so com digitos"

    ' Cotação do dólar (Critério 17)
    Ctl(frm, "txtNumero").Text = "28001"
    Verificar Ctl(frm, "txtCotacaoDolar").Visible, "18q 28001: campo Cotacao visivel"
    Verificar Not Ctl(frm, "btnSalvar").Enabled, "18r sem cotacao: Salvar desabilitado"
    i = 0
    For Each v In Array("0", "-1", "abc")
        i = i + 1
        Ctl(frm, "txtCotacaoDolar").Text = CStr(v)
        Verificar Not Ctl(frm, "btnSalvar").Enabled, "18s." & i & " cotacao """ & v & """ recusada"
    Next v
    Ctl(frm, "txtCotacaoDolar").Text = "5,15"
    Verificar Ctl(frm, "btnSalvar").Enabled, "18t cotacao 5,15 aceita"
    Ctl(frm, "txtNumero").Text = "1002"
    Verificar Not Ctl(frm, "txtCotacaoDolar").Visible, "18u numero 1002 esconde a cotacao"
    Unload frm

    ' Confirmar em Exportações (sem avisos, para não abrir a pergunta)
    Set frm = NovoFormulario("frmSalvarPrecificacao")
    frm.Carregar "TABELA EXPORT", "28001", "FOB", Nothing, vbNullString, 0
    Ctl(frm, "txtNome").Text = "  TABELA EXPORT  "
    Ctl(frm, "txtCotacaoDolar").Text = "5,15"
    Ctl(frm, "btnSalvar").Value = True
    Verificar frm.Confirmado, "18v Salvar: Confirmado"
    VerificarIgual frm.NomeTabela, "TABELA EXPORT", "18w nome sem espacos nas pontas"
    VerificarIgual frm.NumeroTabela, "28001", "18x numero"
    VerificarIgual frm.TipoFrete, "FOB", "18y frete"
    VerificarAprox frm.CotacaoDolar, 5.15, "18z cotacao 5.15"
    Unload frm

    ' Cotação sugerida e descarte fora de Exportações
    Set frm = NovoFormulario("frmSalvarPrecificacao")
    frm.Carregar "TABELA", "28001", "CIF", Nothing, vbNullString, 5.15
    VerificarIgual Ctl(frm, "txtCotacaoDolar").Text, "5,1500", "18aa cotacao sugerida formatada"
    Ctl(frm, "txtNumero").Text = "1002"
    Ctl(frm, "btnSalvar").Value = True
    Verificar frm.Confirmado, "18ab confirmado com 1002"
    VerificarAprox frm.CotacaoDolar, 0, "18ac fora de Exportacoes a cotacao enviada e 0"
    Unload frm

    ' Cancelar
    Set frm = NovoFormulario("frmSalvarPrecificacao")
    frm.Carregar "TABELA", "1002", "CIF", Nothing, vbNullString
    Ctl(frm, "btnCancelar").Value = True
    Verificar Not frm.Confirmado, "18ad Cancelar: Confirmado = False"
    Unload frm
End Sub

' ------------------------------------------------------------------------------
' Teste 19: frmSelecionarPrecificacao (Step 5, Critério 18)
' ------------------------------------------------------------------------------
Private Sub UiTest_19_FormSelecionar()
    Dim frm As Object
    Dim m As Variant

    Set frm = NovoFormulario("frmSelecionarPrecificacao")
    If frm Is Nothing Then Exit Sub

    ' Lista vazia
    frm.Carregar Empty, vbNullString, vbNullString
    VerificarIgual Ctl(frm, "lstPrecificacoes").ListCount, 0, "19a lista vazia"
    Verificar Ctl(frm, "lblVazio").Visible, "19b aviso de lista vazia visivel"
    VerificarIgual Ctl(frm, "lblVazio").Caption, "Nenhuma precifica" & ChrW(231) & ChrW(227) & "o salva.", "19c texto do aviso"
    Verificar Not Ctl(frm, "btnGerar").Enabled, "19d lista vazia: Gerar desabilitado"
    VerificarIgual Ctl(frm, "txtCondicaoPagamento").Text, "30 dias", "19e condicao inicial 30 dias"
    VerificarIgual Ctl(frm, "txtDataPublicacao").Text, Format$(Date, "dd\/mm\/yyyy"), "19f data inicial = hoje"
    VerificarIgual Ctl(frm, "txtCondicaoPagamento").MaxLength, 40, "19g condicao ate 40 caracteres"
    Unload frm

    ' Três itens fora de ordem; atual pré-selecionada
    m = ListaSintetica()
    Set frm = NovoFormulario("frmSelecionarPrecificacao")
    frm.Carregar m, "TABELA X", "1002"
    VerificarIgual Ctl(frm, "lstPrecificacoes").ListCount, 3, "19h tres itens"
    VerificarIgual Ctl(frm, "lstPrecificacoes").List(0, 0), "C:\csv\b.csv", "19i mais recente primeiro"
    VerificarIgual Ctl(frm, "lstPrecificacoes").List(2, 0), "C:\csv\a.csv", "19j mais antiga por ultimo"
    VerificarIgual Ctl(frm, "lstPrecificacoes").ListIndex, 0, "19k atual pre-selecionada (mais recente)"
    VerificarIgual Ctl(frm, "lstPrecificacoes").List(0, 4), "28/11/2026 14:30:00", "19l data e hora dd/mm/aaaa hh:mm:ss"
    VerificarIgual Ctl(frm, "lstPrecificacoes").List(0, 3), "REV2", "19m revisao"
    Verificar Ctl(frm, "btnGerar").Enabled, "19n item e data validos: Gerar habilitado"
    Ctl(frm, "txtDataPublicacao").Text = "31/02/2026"
    Verificar Not Ctl(frm, "btnGerar").Enabled, "19o data inexistente: Gerar desabilitado"
    Ctl(frm, "txtDataPublicacao").Text = "01/12/2026"
    Verificar Ctl(frm, "btnGerar").Enabled, "19p data valida: Gerar habilitado"
    Ctl(frm, "txtCondicaoPagamento").Text = "28 dias"
    Ctl(frm, "btnGerar").Value = True
    VerificarIgual frm.ArquivoEscolhido, "C:\csv\b.csv", "19q arquivo escolhido"
    VerificarIgual frm.CondicaoPagamento, "28 dias", "19r condicao 28 dias"
    VerificarIgual Format$(frm.DataPublicacao, "yyyy-mm-dd"), "2026-12-01", "19s data 01/12/2026"
    Unload frm

    ' Sem a precificação atual na lista; condição vazia volta a 30 dias
    Set frm = NovoFormulario("frmSelecionarPrecificacao")
    frm.Carregar m, "OUTRA TABELA", "9999"
    VerificarIgual Ctl(frm, "lstPrecificacoes").ListIndex, -1, "19t atual fora da lista: nada selecionado"
    Verificar Not Ctl(frm, "btnGerar").Enabled, "19u nada selecionado: Gerar desabilitado"
    Ctl(frm, "lstPrecificacoes").ListIndex = 2
    Ctl(frm, "txtCondicaoPagamento").Text = vbNullString
    Ctl(frm, "btnGerar").Value = True
    VerificarIgual frm.ArquivoEscolhido, "C:\csv\a.csv", "19v item escolhido pelo usuario"
    VerificarIgual frm.CondicaoPagamento, "30 dias", "19w condicao vazia volta a 30 dias"
    Unload frm

    ' Cancelar
    Set frm = NovoFormulario("frmSelecionarPrecificacao")
    frm.Carregar m, "TABELA X", "1002"
    Ctl(frm, "btnCancelar").Value = True
    VerificarIgual frm.ArquivoEscolhido, vbNullString, "19x Cancelar: nenhum arquivo"
    Unload frm
End Sub

' ------------------------------------------------------------------------------
' Teste 20: performance (Critério 8), com os formulários já compilados
' ------------------------------------------------------------------------------
Private Sub UiTest_20_Performance()
    Dim t0 As Double
    Dim dt As Double
    Dim frm As Object

    t0 = Timer
    Call PriceTable_SincronizarCaixaIdentificacao("TABELA P", "1002", "CIF")
    dt = Timer - t0
    Verificar dt < 0.2, "20a sincronizar a caixa < 0,2 s (" & Format$(dt, "0.000") & " s)"

    t0 = Timer
    Set frm = NovoFormulario("frmSalvarPrecificacao")
    If Not frm Is Nothing Then
        frm.Carregar "TABELA P", "1002", "CIF", Nothing, vbNullString
        dt = Timer - t0
        Unload frm
        Verificar dt < 0.5, "20b abrir frmSalvarPrecificacao < 0,5 s (" & Format$(dt, "0.000") & " s)"
    End If

    t0 = Timer
    Set frm = NovoFormulario("frmSelecionarPrecificacao")
    If Not frm Is Nothing Then
        frm.Carregar ListaSintetica(), "TABELA X", "1002"
        dt = Timer - t0
        Unload frm
        Verificar dt < 0.5, "20c abrir frmSelecionarPrecificacao < 0,5 s (" & Format$(dt, "0.000") & " s)"
    End If
End Sub

' ------------------------------------------------------------------------------
' Teste 21: PriceTable_AoAbrirDemonstrativo (Step 6, Critérios 12 e 13)
' Não abre formulário nem mensagem; a recuperação com o .csv (Critério 11)
' é manual.
' ------------------------------------------------------------------------------
Private Sub UiTest_21_AoAbrirDemonstrativo()
    Dim sep As String
    Dim origemOutra As String
    Dim n As String, nu As String, fr As String
    Dim co As Double
    Dim sUpd As Boolean, sEv As Boolean, sCalc As Long
    Dim comparaOrigem As Boolean

    If Len(ThisWorkbook.Path) = 0 Or LCase$(Left$(ThisWorkbook.Path, 4)) = "http" Then
        TstLog " [SKIP] 21 arquivo nunca salvo ou na nuvem: Workbook_Open nao age"
        Exit Sub
    End If
    sep = Application.PathSeparator
    comparaOrigem = (Len(ThisWorkbook.FullName) <= 250)
    sUpd = Application.ScreenUpdating: sEv = Application.EnableEvents: sCalc = Application.Calculation
    PriceTable_DefinirModoTeste True

    ' --- Critério 13: nova revisão na mesma pasta, em silêncio (RF-17) ---
    Call PriceTable_DefinirIdentificacao("TABELA R", "1002", "CIF")
    GravarCfg NOME_CFG_ORIGEM, ThisWorkbook.Path & sep & "1002 - PR - TABELA R - REV1.xlsm"
    Call ApagarCaixas
    PriceTable_AoAbrirDemonstrativo
    VerificarIgual PriceTable_EstadoIdentificacao(), ID_IDENTIFICADA, "21a nova revisao: identificada"
    If comparaOrigem Then
        VerificarIgual RefersToDe(NOME_CFG_ORIGEM), "=""" & Replace(ThisWorkbook.FullName, """", """""") & """", _
                       "21b origem atualizada para o arquivo atual"
    End If
    Verificar Not CaixaAtual() Is Nothing, "21c caixa recriada na abertura"
    VerificarIgual TextoCaixa(), PriceTable_TextoIdentificacao("TABELA R", "1002", "PR", "CIF", RevisaoAtual()), _
                   "21d caixa com a revisao do arquivo atual"
    Verificar InStr(1, TextoCaixa(), "(confirme", vbTextCompare) = 0, "21e sem linha de confirmacao"
    VerificarIgual PriceTable_UltimaMensagem(), vbNullString, "21f nenhuma mensagem exibida"

    PriceTable_AoAbrirDemonstrativo
    VerificarIgual ContarCaixas(), 1, "21g abrir de novo: uma unica caixa"
    VerificarIgual PriceTable_EstadoIdentificacao(), ID_IDENTIFICADA, "21h abrir de novo: continua identificada"

    ' --- Critério 12: cópia para a pasta de outra tabela (RF-14) ---
    origemOutra = ThisWorkbook.Path & sep & "outra pasta" & sep & ThisWorkbook.Name
    GravarCfg NOME_CFG_ORIGEM, origemOutra
    PriceTable_AoAbrirDemonstrativo
    VerificarIgual PriceTable_EstadoIdentificacao(), ID_HERDADA, "21i outra pasta: herdada"
    Verificar InStr(1, TextoCaixa(), "(confirme a identifica" & ChrW(231) & ChrW(227) & "o)", vbTextCompare) > 0, _
              "21j caixa com a linha (confirme a identificacao)"
    VerificarIgual TextoCaixa(), PriceTable_TextoIdentificacao("TABELA R", "1002", "PR", "CIF", RevisaoAtual(), True), _
                   "21k texto da caixa herdada"
    VerificarIgual RefersToDe(NOME_CFG_ORIGEM), "=""" & Replace(origemOutra, """", """""") & """", _
                   "21l origem mantida ate o usuario confirmar"
    VerificarIgual ContarCaixas(), 1, "21m herdada: uma unica caixa"
    VerificarIgual PriceTable_UltimaMensagem(), vbNullString, "21n nenhuma mensagem exibida"

    ' Depois da confirmação (mesma gravação do formulário): linha some, origem = arquivo atual
    Call PriceTable_DefinirIdentificacao("TABELA R", "1002", "CIF")
    VerificarIgual PriceTable_EstadoIdentificacao(), ID_IDENTIFICADA, "21o confirmada: identificada"
    Verificar InStr(1, TextoCaixa(), "(confirme", vbTextCompare) = 0, "21p confirmada: linha de confirmacao some"

    ' --- Sem identificação: nada é criado e nada falha ---
    Call LimparIdentificacao
    If PriceTable_TentarRecuperarIdentificacao(n, nu, fr, co) Then
        TstLog " [SKIP] 21 ha .csv salvo deste demonstrativo: recuperacao testada a mao (Criterio 11)"
    Else
        PriceTable_AoAbrirDemonstrativo
        VerificarIgual PriceTable_EstadoIdentificacao(), ID_AUSENTE, "21q sem identificacao nem .csv: continua ausente"
        VerificarIgual RefersToDe(NOME_CFG_NOME), AUSENTE, "21r nada gravado"
        Verificar CaixaAtual() Is Nothing, "21s nenhuma caixa criada"
        VerificarIgual PriceTable_UltimaMensagem(), vbNullString, "21t nenhuma mensagem exibida"
    End If

    ' Identificação parcial (só o nome): a recuperação não roda e nada muda
    GravarCfg NOME_CFG_NOME, "PARCIAL"
    PriceTable_AoAbrirDemonstrativo
    VerificarIgual PriceTable_ObterNomeTabela(), "PARCIAL", "21u parcial: nome mantido"
    VerificarIgual PriceTable_ObterNumeroTabela(), vbNullString, "21v parcial: numero continua vazio"
    Verificar CaixaAtual() Is Nothing, "21w parcial: nenhuma caixa criada"

    ' Estado do Excel (Critério 9)
    Verificar Application.ScreenUpdating = sUpd And Application.EnableEvents = sEv And Application.Calculation = sCalc, _
              "21x ScreenUpdating, EnableEvents e Calculation restaurados"
End Sub

' ------------------------------------------------------------------------------
' Teste 22: barra de status e fechamento (RF-13, Step 6)
' ------------------------------------------------------------------------------
Private Sub UiTest_22_BarraDeStatus()
    Dim antes As Variant
    Dim tinhaBarraExcel As Boolean

    antes = Application.StatusBar
    tinhaBarraExcel = BarraPertenceAoExcel()

    ' Sem mensagem propria pendente, limpar e fechar nao tocam na barra
    Application.StatusBar = "teste spec-010"
    PriceTable_LimparBarraDeStatus
    VerificarIgual CStr(Application.StatusBar), "teste spec-010", "22a barra de outro processo preservada"
    PriceTable_AoFecharDemonstrativo
    VerificarIgual CStr(Application.StatusBar), "teste spec-010", "22b AoFechar sem temporizador: nao toca na barra"

    Application.StatusBar = False
    PriceTable_AoFecharDemonstrativo
    ' No Windows StatusBar = False (Boolean); no macOS volta como texto.
    Verificar BarraPertenceAoExcel(), "22c AoFechar com a barra vazia: barra continua com o Excel"

    If tinhaBarraExcel Then
        Application.StatusBar = False
    Else
        Application.StatusBar = CStr(antes)
    End If
End Sub

' ------------------------------------------------------------------------------
' Teste 23: bloqueio do "Salvar como" (Critério 20, RF-19)
'   O evento Workbook_BeforeSave só chama PriceTable_AntesDeSalvar; o menu
'   "Salvar como" de verdade fica no roteiro manual.
' ------------------------------------------------------------------------------
Private Sub UiTest_23_BloqueioSalvarComo()
    Dim cancelar As Boolean

    PriceTable_DefinirModoTeste True
    cancelar = False
    PriceTable_AntesDeSalvar True, cancelar
    Verificar cancelar, "23a Salvar como (SaveAsUI = True) cancelado"
    Verificar InStr(1, PriceTable_UltimaMensagem(), "use o Nano Cores Engine", vbTextCompare) > 0 And _
              InStr(1, PriceTable_UltimaMensagem(), "Nova revis" & ChrW(227) & "o", vbTextCompare) > 0, _
              "23b aviso do RF-19"

    PriceTable_DefinirModoTeste True
    cancelar = False
    PriceTable_AntesDeSalvar False, cancelar
    Verificar Not cancelar, "23c Ctrl+S (SaveAsUI = False) continua livre"
    VerificarIgual PriceTable_UltimaMensagem(), vbNullString, "23d Ctrl+S sem aviso"

    cancelar = True
    PriceTable_AntesDeSalvar False, cancelar
    Verificar cancelar, "23e Cancel ja ligado por outra rotina e mantido"
End Sub

' ------------------------------------------------------------------------------
' Teste 24: nome da próxima revisão (Critério 20, parte sem disco)
' ------------------------------------------------------------------------------
Private Sub UiTest_24_PlanejarNovaRevisao()
    Dim nomes As Collection
    Dim novo As String
    Dim base As String

    base = "1002 - PR - " & T_DemaisRegioesMai() & " - REV"
    Set nomes = New Collection
    nomes.Add base & "1.xlsm"
    nomes.Add base & "2.xlsm"
    nomes.Add base & "10.xlsm"
    nomes.Add "Outro arquivo.xlsm"

    VerificarIgual PriceTable_PlanejarNovaRevisao(base & "2.xlsm", nomes, novo), NR_OK, "24a REV2 numa pasta com REV1, REV2 e REV10: ok"
    VerificarIgual novo, base & "11.xlsm", "24b proxima revisao = REV11"

    VerificarIgual PriceTable_PlanejarNovaRevisao(base & "2.xlsm", New Collection, novo), NR_OK, "24c lista vazia: ok"
    VerificarIgual novo, base & "3.xlsm", "24d o proprio arquivo conta: REV3"

    VerificarIgual PriceTable_PlanejarNovaRevisao("Demonstrativo de precificacao.xlsm", nomes, novo), NR_FORA_DO_PADRAO, _
                   "24e arquivo fora do padrao"
    VerificarIgual novo, vbNullString, "24f fora do padrao: nenhum nome"
    VerificarIgual PriceTable_PlanejarNovaRevisao("1002 - PR - X.xlsm", nomes, novo), NR_FORA_DO_PADRAO, _
                   "24g sem o bloco REVn: fora do padrao"
End Sub

' ------------------------------------------------------------------------------
' Teste 25: Nova revisão de ponta a ponta (Critério 20, RF-19 e RF-17)
'   Numa pasta tmp_test_novarevisao ao lado deste arquivo: uma cópia deste
'   demonstrativo salva como "1002 - PR - TESTE NR - REV2.xlsm", identificada
'   na própria pasta, e arquivos vazios REV1 e REV10. A cópia é aberta (sem
'   eventos) e PriceTable_NovaRevisao roda DENTRO dela (Application.Run
'   qualificado), em modo de teste. Depois, uma cópia fora do padrão. Tudo é
'   fechado sem salvar e a pasta é apagada no fim, inclusive em erro.
'   Este arquivo não é salvo nem renomeado.
' ------------------------------------------------------------------------------
Private Sub UiTest_25_NovaRevisaoPontaAPonta()
    Dim sep As String
    Dim pasta As String
    Dim prefixo As String
    Dim caminhoRev2 As String
    Dim caminhoRev11 As String
    Dim caminhoSolto As String
    Dim wb As Workbook
    Dim qual As String
    Dim msg As String
    Dim eventos As Boolean
    Dim seguranca As Long
    Dim antes As Long
    Dim errNum As Long, errDesc As String, errSrc As String

    If Len(ThisWorkbook.Path) = 0 Or LCase$(Left$(ThisWorkbook.Path, 4)) = "http" Then
        TstLog " [SKIP] 25 arquivo nunca salvo ou na nuvem: sem pasta para as copias"
        Exit Sub
    End If

    sep = Application.PathSeparator
    pasta = ThisWorkbook.Path & sep & "tmp_test_novarevisao"
    prefixo = "1002 - PR - TESTE NR - REV"
    caminhoRev2 = pasta & sep & prefixo & "2.xlsm"
    caminhoRev11 = pasta & sep & prefixo & "11.xlsm"
    caminhoSolto = pasta & sep & "Demonstrativo teste NR.xlsm"

    eventos = Application.EnableEvents
    seguranca = Application.AutomationSecurity
    On Error GoTo Falha

    Call ApagarPastaNovaRevisao(pasta)
    MkDir pasta
    Call CriarArquivoVazio(pasta & sep & prefixo & "1.xlsm")
    Call CriarArquivoVazio(pasta & sep & prefixo & "10.xlsm")

    ' Cópia identificada na própria pasta (RF-17 vale para o arquivo novo)
    Call PriceTable_DefinirIdentificacao("TESTE NR", "1002", "CIF")
    GravarCfg NOME_CFG_ORIGEM, caminhoRev2
    ThisWorkbook.SaveCopyAs caminhoRev2
    ThisWorkbook.SaveCopyAs caminhoSolto

    ' --- Arquivo no padrão: cria a REV11 ---
    Application.EnableEvents = False
    Application.AutomationSecurity = 1                       ' msoAutomationSecurityLow: macros da cópia ligadas
    Set wb = Workbooks.Open(Filename:=caminhoRev2, UpdateLinks:=0)
    qual = "'" & Replace(wb.Name, "'", "''") & "'!"
    Application.Run qual & "PriceTable_DefinirModoTeste", True
    Application.Run qual & "PriceTable_NovaRevisao"

    VerificarIgual wb.Name, prefixo & "11.xlsm", "25a copia agora e a REV11 (REV1, REV2 e REV10 na pasta)"
    Verificar Util_ArquivoExiste(caminhoRev11), "25b REV11 gravada na mesma pasta"
    Verificar Util_ArquivoExiste(caminhoRev2), "25c REV2 continua na pasta"
    qual = "'" & Replace(wb.Name, "'", "''") & "'!"
    msg = CStr(Application.Run(qual & "PriceTable_UltimaMensagem"))
    Verificar InStr(1, msg, prefixo & "11.xlsm", vbTextCompare) > 0, "25d mensagem de revisao criada"
    VerificarIgual Application.Run(qual & "PriceTable_EstadoIdentificacao"), ID_IDENTIFICADA, _
                   "25e REV11 identificada sem formulario (RF-17)"
    VerificarIgual wb.Names(NOME_CFG_ORIGEM).RefersTo, "=""" & Replace(caminhoRev11, """", """""") & """", _
                   "25f origem aponta para a REV11"
    Verificar wb.Saved, "25g REV11 gravada ja identificada (nada pendente)"
    wb.Close SaveChanges:=False
    Set wb = Nothing

    ' --- Arquivo fora do padrão: avisa e não cria nada ---
    antes = ContarXlsm(pasta)
    Set wb = Workbooks.Open(Filename:=caminhoSolto, UpdateLinks:=0)
    qual = "'" & Replace(wb.Name, "'", "''") & "'!"
    Application.Run qual & "PriceTable_DefinirModoTeste", True
    Application.Run qual & "PriceTable_NovaRevisao"
    msg = CStr(Application.Run(qual & "PriceTable_UltimaMensagem"))
    Verificar InStr(1, msg, "n" & ChrW(227) & "o segue o padr" & ChrW(227) & "o", vbTextCompare) > 0, _
              "25h fora do padrao: aviso do RF-19"
    VerificarIgual ContarXlsm(pasta), antes, "25i fora do padrao: nenhum arquivo criado"
    VerificarIgual wb.Name, "Demonstrativo teste NR.xlsm", "25j fora do padrao: arquivo nao renomeado"
    wb.Close SaveChanges:=False
    Set wb = Nothing

    Application.AutomationSecurity = seguranca
    Application.EnableEvents = eventos
    Call ApagarPastaNovaRevisao(pasta)
    Verificar Len(Dir$(pasta, vbDirectory)) = 0, "25k pasta temporaria apagada"
    Exit Sub

Falha:
    errNum = Err.Number: errDesc = Err.Description: errSrc = Err.Source
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    Application.AutomationSecurity = seguranca
    Application.EnableEvents = eventos
    Call ApagarPastaNovaRevisao(pasta)
    On Error GoTo 0
    Err.Raise errNum, errSrc, errDesc
End Sub

' Arquivo de 0 bytes (só o nome importa para a lista da pasta).
Private Sub CriarArquivoVazio(ByVal caminho As String)
    Dim f As Integer
    f = FreeFile
    Open caminho For Output As #f
    Close #f
End Sub

Private Function ContarXlsm(ByVal pasta As String) As Long
    Dim nomeArq As String
    nomeArq = Dir$(pasta & Application.PathSeparator & "*.xlsm")
    Do While Len(nomeArq) > 0
        ContarXlsm = ContarXlsm + 1
        nomeArq = Dir$()
    Loop
End Function

' Apaga os arquivos e a pasta tmp_test_novarevisao. Nunca gera erro.
Private Sub ApagarPastaNovaRevisao(ByVal pasta As String)
    Dim nomeArq As String
    Dim nomes As New Collection
    Dim item As Variant

    On Error Resume Next
    If Len(Dir$(pasta, vbDirectory)) = 0 Then Exit Sub
    nomeArq = Dir$(pasta & Application.PathSeparator & "*.*")
    Do While Len(nomeArq) > 0
        nomes.Add nomeArq
        nomeArq = Dir$()
    Loop
    For Each item In nomes
        Kill pasta & Application.PathSeparator & CStr(item)
    Next item
    RmDir pasta
    On Error GoTo 0
End Sub

' ------------------------------------------------------------------------------
' Auxiliares dos testes de interface
' ------------------------------------------------------------------------------
' Barra de status com o Excel (Application.StatusBar = False). No Windows a
' leitura devolve False (Boolean); no macOS devolve texto: "FALSE", vazio ou o
' False convertido no idioma do Excel (ex.: "Falso"). Nao usa CStr(False) como
' unico criterio.
Private Function BarraPertenceAoExcel() As Boolean
    Dim sb As Variant
    sb = Application.StatusBar
    If VarType(sb) = vbBoolean Then
        BarraPertenceAoExcel = (sb = False)
    ElseIf VarType(sb) = vbString Then
        BarraPertenceAoExcel = (UCase$(sb) = "FALSE" Or Len(sb) = 0 Or StrComp(sb, CStr(False), vbTextCompare) = 0)
    End If
End Function

Private Function AbaTeste() As Worksheet
    Dim lista As New clsListState
    If lista.Init() Then Set AbaTeste = lista.Planilha
End Function

Private Function CaixaAtual() As Shape
    Dim ws As Worksheet
    Set ws = AbaTeste()
    If ws Is Nothing Then Exit Function
    On Error Resume Next
    Set CaixaAtual = ws.Shapes(FORMA_IDENTIFICACAO)
    On Error GoTo 0
End Function

Private Function ContarCaixas() As Long
    Dim shp As Shape
    For Each shp In AbaTeste().Shapes
        If shp.Name = FORMA_IDENTIFICACAO Then ContarCaixas = ContarCaixas + 1
    Next shp
End Function

' Texto da caixa com as quebras de linha normalizadas para vbLf.
Private Function TextoCaixa() As String
    Dim t As String
    If CaixaAtual() Is Nothing Then Exit Function
    t = CaixaAtual().TextFrame2.TextRange.Text
    t = Replace(t, vbCrLf, vbLf)
    t = Replace(t, vbCr, vbLf)
    t = Replace(t, Chr$(11), vbLf)
    TextoCaixa = t
End Function

Private Function RevisaoAtual() As String
    RevisaoAtual = CStr(PriceTable_DerivarIdentificacao(ThisWorkbook.FullName, Application.PathSeparator)("revisao"))
End Function

Private Function NovoFormulario(ByVal nomeForm As String) As Object
    On Error Resume Next
    Set NovoFormulario = VBA.UserForms.Add(nomeForm)
    On Error GoTo 0
    If NovoFormulario Is Nothing Then Verificar False, "formulario " & nomeForm & " instalado no projeto"
End Function

Private Function Ctl(ByVal frm As Object, ByVal nomeControle As String) As Object
    Set Ctl = frm.Controls(nomeControle)
End Function

' Integration Contract 02: três precificações fora de ordem de data.
Private Function ListaSintetica() As Variant
    Dim m(1 To 3, 1 To 5) As Variant
    m(1, 1) = "C:\csv\a.csv": m(1, 2) = "TABELA X": m(1, 3) = "1002"
    m(1, 4) = DateSerial(2026, 11, 10) + TimeSerial(9, 0, 0): m(1, 5) = "REV1"
    m(2, 1) = "C:\csv\b.csv": m(2, 2) = "TABELA X": m(2, 3) = "1002"
    m(2, 4) = DateSerial(2026, 11, 28) + TimeSerial(14, 30, 0): m(2, 5) = "REV2"
    m(3, 1) = "C:\csv\c.csv": m(3, 2) = "OUTRA": m(3, 3) = "1004"
    m(3, 4) = DateSerial(2026, 11, 15) + TimeSerial(8, 15, 0): m(3, 5) = vbNullString
    ListaSintetica = m
End Function

Private Function NomesCfg() As Variant
    NomesCfg = Array(NOME_CFG_NOME, NOME_CFG_NUMERO, NOME_CFG_FRETE, NOME_CFG_ORIGEM, NOME_CFG_COTACAO)
End Function

' RefersTo de um nome definido, ou AUSENTE.
Private Function RefersToDe(ByVal nomeDefinido As String) As String
    Dim nm As Name
    On Error Resume Next
    Set nm = ThisWorkbook.Names(nomeDefinido)
    On Error GoTo 0
    If nm Is Nothing Then
        RefersToDe = AUSENTE
    Else
        RefersToDe = nm.RefersTo
    End If
End Function

Private Sub GravarCfg(ByVal nomeDefinido As String, ByVal valor As String)
    ThisWorkbook.Names.Add Name:=nomeDefinido, RefersTo:="=""" & Replace(valor, """", """""") & """", Visible:=False
End Sub

Private Sub ApagarNome(ByVal nomeDefinido As String)
    On Error Resume Next
    ThisWorkbook.Names(nomeDefinido).Delete
    On Error GoTo 0
End Sub

Private Sub ApagarCaixas()
    Dim ws As Worksheet
    Dim protecao As Variant
    Dim i As Long

    Set ws = AbaTeste()
    If ws Is Nothing Then Exit Sub
    protecao = PriceTable_DesprotegerAba(ws)
    For i = ws.Shapes.Count To 1 Step -1
        If ws.Shapes(i).Name = FORMA_IDENTIFICACAO Then ws.Shapes(i).Delete
    Next i
    Call PriceTable_RestaurarProtecaoAba(ws, protecao)
End Sub

Private Sub LimparIdentificacao()
    Dim nomes As Variant
    Dim i As Long
    nomes = NomesCfg()
    For i = LBound(nomes) To UBound(nomes)
        Call ApagarNome(CStr(nomes(i)))
    Next i
    Call ApagarCaixas
End Sub

Private Sub GuardarIdentificacao()
    Dim nomes As Variant
    Dim i As Long

    nomes = NomesCfg()
    For i = LBound(nomes) To UBound(nomes)
        m_CfgGuardados(i) = RefersToDe(CStr(nomes(i)))
    Next i
    m_TinhaCaixa = Not (CaixaAtual() Is Nothing)
    m_ColunaAOculta = AbaTeste().Columns(1).Hidden
End Sub

' Devolve nomes, caixa, coluna A e modo de teste ao estado de antes. Nunca gera erro.
Private Sub RestaurarIdentificacao()
    Dim nomes As Variant
    Dim i As Long
    Dim ws As Worksheet
    Dim protecao As Variant

    On Error Resume Next
    For i = VBA.UserForms.Count - 1 To 0 Step -1
        If VBA.UserForms(i).Name = "frmSalvarPrecificacao" Or VBA.UserForms(i).Name = "frmSelecionarPrecificacao" Then
            Unload VBA.UserForms(i)
        End If
    Next i

    nomes = NomesCfg()
    For i = LBound(nomes) To UBound(nomes)
        Call ApagarNome(CStr(nomes(i)))
        If m_CfgGuardados(i) <> AUSENTE And Len(m_CfgGuardados(i)) > 0 Then
            ThisWorkbook.Names.Add Name:=CStr(nomes(i)), RefersTo:=m_CfgGuardados(i), Visible:=False
        End If
    Next i

    Set ws = AbaTeste()
    If ws.Columns(1).Hidden <> m_ColunaAOculta Then
        protecao = PriceTable_DesprotegerAba(ws)
        ws.Columns(1).Hidden = m_ColunaAOculta
        Call PriceTable_RestaurarProtecaoAba(ws, protecao)
    End If

    If m_TinhaCaixa Then
        Call PriceTable_SincronizarCaixaIdentificacao(PriceTable_ObterNomeTabela(), PriceTable_ObterNumeroTabela(), _
                                                      PriceTable_ObterTipoFrete(), _
                                                      (PriceTable_EstadoIdentificacao() = ID_HERDADA))
    Else
        Call ApagarCaixas
    End If

    PriceTable_DefinirModoTeste False
    On Error GoTo 0
End Sub
