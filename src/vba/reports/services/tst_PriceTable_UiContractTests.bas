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
'     Os testes de interface (Critérios 2 a 7, 12, 13, 16 e o restante dos
'     Critérios 15 e 17 a 20) entram neste módulo junto com o adapter e os
'     formulários (Steps 2 a 9).
' Execução: Editor VBA > Janela Imediata (Ctrl+G) >
'             RunPriceTablePureContractTests
' Observação: os auxiliares de asserção são Private (não colidem com os de
'             outros módulos de teste).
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
        Debug.Print " [PASS] " & nomeTeste
    Else
        m_Falhou = m_Falhou + 1
        Debug.Print "![FAIL] " & nomeTeste
    End If
End Sub

Private Sub VerificarIgual(ByVal obtido As Variant, ByVal esperado As Variant, ByVal nomeTeste As String)
    m_Total = m_Total + 1
    If IsEmpty(obtido) And IsEmpty(esperado) Then
        m_Passou = m_Passou + 1
        Debug.Print " [PASS] " & nomeTeste
    ElseIf IsEmpty(obtido) Or IsEmpty(esperado) Then
        m_Falhou = m_Falhou + 1
        Debug.Print "![FAIL] " & nomeTeste & " | Esperado: [" & esperado & "] obtido: [" & obtido & "]"
    ElseIf CStr(obtido) = CStr(esperado) Then
        m_Passou = m_Passou + 1
        Debug.Print " [PASS] " & nomeTeste
    Else
        m_Falhou = m_Falhou + 1
        Debug.Print "![FAIL] " & nomeTeste & " | Esperado: [" & esperado & "] obtido: [" & obtido & "]"
    End If
End Sub

Private Sub VerificarAprox(ByVal obtido As Double, ByVal esperado As Double, ByVal nomeTeste As String)
    m_Total = m_Total + 1
    If Abs(obtido - esperado) <= 0.0000001 Then
        m_Passou = m_Passou + 1
        Debug.Print " [PASS] " & nomeTeste
    Else
        m_Falhou = m_Falhou + 1
        Debug.Print "![FAIL] " & nomeTeste & " | Esperado ~[" & esperado & "] obtido: [" & obtido & "]"
    End If
End Sub

Private Sub Resumo(ByVal titulo As String)
    Debug.Print "=========================================================="
    Debug.Print titulo & ": " & m_Total & " asser" & ChrW(231) & ChrW(245) & "es | Aprovadas: " & m_Passou & " | Falhas: " & m_Falhou
    Debug.Print "=========================================================="
    If m_Falhou > 0 Then
        Err.Raise vbObjectError + 999, "tst_PriceTable_UiContractTests", _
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
    Debug.Print "--- AUDITORIA DE CONTRATOS PUROS (SPEC-010) ---"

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
