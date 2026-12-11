Attribute VB_Name = "tst_PriceTable_AdapterTests"
' ==============================================================================
' Módulo de Testes: tst_PriceTable_AdapterTests              [spec-011]
' Finalidade: Auditoria do lote 3 da spec-011 (Steps 5 e 6), conforme a skill
'             code-spec-validator: o adapter mod_PriceTable_PersistAdapter e as
'             rotinas puras novas do mod_PriceTable_CsvService.
'   Os contratos são chamados diretamente, como a spec-010 faz: um erro levantado
'   dentro de uma macro chamada por Application.Run não volta para quem chamou.
'   Nada toca em base ou pasta de produção: o adapter é redirecionado, pelo gancho
'   PriceTable_PersistenciaAmbienteTeste, para uma pasta temporária
'   (%TEMP%\nc_spec011e_<data>, apagada no fim) e para bases criadas ali por
'   Catalogo_CriarBase. A CfPcfic é substituída por tabelas sintéticas, em abas
'   tmp_test_s011_n deste arquivo (apagadas no fim; a aba ativa volta como estava).
'   Cobertura:
'     01 rotinas puras: PriceTable_MontarListaOrdenada, PriceTable_BuscarUltima-
'        DoDemonstrativo (Critério 12, parte pura) e a ordenação
'     02 validações 1101, 1102, 1103, 1105 e 1106 e o estado do Excel (Critério 11)
'     03 salvamento normal: Critérios 1, 2, 3, 5, 6, 6B e 9, linha do catálogo
'     04 Exportações: Critério 6C
'     05 layout de 2027: Critérios 6D e 6E (regime, vigência, município e colunas)
'     06 catálogo indisponível: Critério 7 (RF-07 e RF-08)
'     07 listagem: Critério 8 (RF-09 e RF-10)
'     08 recuperação da identificação: Critério 12 (RF-12)
'     09 macros Setup_* e sincronização (RF-08)
'     10 a CfPcfic real deste arquivo, só para informar (nunca falha por conteúdo)
'     11 desempenho: Critério 10
'   Exige o Excel do Windows (ADODB.Stream e o provedor Microsoft.ACE.OLEDB.12.0);
'   sem eles, o que depende deles aparece como [SKIP]. Sem poder criar abas
'   (estrutura protegida), só os testes com tabela sintética são pulados.
' Execução: Editor VBA > Janela Imediata (Ctrl+G) >
'             RunPriceTableAdapterContractTests
' Observação: os auxiliares de asserção são Private (não colidem com os de
'             outros módulos de teste).
' Encoding: strings funcionais em ASCII; acentos via ChrW (encoding-rules).
' ==============================================================================

Option Explicit

Private Const PREFIXO_ABA As String = "tmp_test_s011_"
Private Const CENTINELA_CUSTO As String = "777.77"

Private m_Total As Long
Private m_Passou As Long
Private m_Falhou As Long

Private m_Sep As String
Private m_Pasta As String            ' pasta temporária da execução
Private m_TemAdo As Boolean          ' ADODB.Stream (gravação e leitura do .csv)
Private m_TemAce As Boolean          ' provedor ACE (catálogo)
Private m_PodeCriarAbas As Boolean   ' estrutura do arquivo desprotegida
Private m_ContAbas As Long
Private m_UltimaDescricao As String

Private m_SU As Boolean              ' estado base do Excel durante os testes
Private m_EV As Boolean
Private m_Calc As Long
Private m_Cursor As Long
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

Private Sub VerificarIgual(ByVal obtido As Variant, ByVal esperado As Variant, ByVal nomeTeste As String)
    m_Total = m_Total + 1
    If IsEmpty(obtido) And IsEmpty(esperado) Then
        m_Passou = m_Passou + 1
        TstLog " [PASS] " & nomeTeste
    ElseIf IsEmpty(obtido) Or IsEmpty(esperado) Then
        m_Falhou = m_Falhou + 1
        TstLog "![FAIL] " & nomeTeste & " | Esperado: [" & TextoDe(esperado) & "] obtido: [" & TextoDe(obtido) & "]"
    ElseIf TextoDe(obtido) = TextoDe(esperado) Then
        m_Passou = m_Passou + 1
        TstLog " [PASS] " & nomeTeste
    Else
        m_Falhou = m_Falhou + 1
        TstLog "![FAIL] " & nomeTeste & " | Esperado: [" & TextoDe(esperado) & "] obtido: [" & TextoDe(obtido) & "]"
    End If
End Sub

' Números comparados pelo valor (Double), com tolerância.
Private Sub VerificarAprox(ByVal obtido As Variant, ByVal esperado As Double, ByVal nomeTeste As String)
    Dim ok As Boolean

    If Not IsEmpty(obtido) Then
        If IsNumeric(obtido) And Not IsNull(obtido) Then ok = (Abs(CDbl(obtido) - esperado) < 0.0000001)
    End If
    m_Total = m_Total + 1
    If ok Then
        m_Passou = m_Passou + 1
        TstLog " [PASS] " & nomeTeste
    Else
        m_Falhou = m_Falhou + 1
        TstLog "![FAIL] " & nomeTeste & " | Esperado ~[" & TextoDe(esperado) & "] obtido: [" & TextoDe(obtido) & "]"
    End If
End Sub

Private Sub VerificarVazio(ByVal obtido As Variant, ByVal nomeTeste As String)
    Verificar IsEmpty(obtido), nomeTeste & " (Empty)"
End Sub

' Datas comparadas pelo valor (até meio segundo), sem CStr regional.
Private Sub VerificarMomento(ByVal obtido As Variant, ByVal esperado As Date, ByVal nomeTeste As String)
    Dim ok As Boolean

    If VarType(obtido) = vbDate Then ok = (Abs(CDbl(obtido) - CDbl(esperado)) < 0.5 / 86400#)
    m_Total = m_Total + 1
    If ok Then
        m_Passou = m_Passou + 1
        TstLog " [PASS] " & nomeTeste
    Else
        m_Falhou = m_Falhou + 1
        TstLog "![FAIL] " & nomeTeste & " | Esperado: [" & PriceTable_TextoInvariante(esperado) & "] obtido: [" & _
               PriceTable_TextoInvariante(obtido) & "]"
    End If
End Sub

Private Sub Resumo(ByVal titulo As String)
    TstLog "=========================================================="
    TstLog titulo & ": " & m_Total & " asser" & ChrW(231) & ChrW(245) & "es | Aprovadas: " & m_Passou & " | Falhas: " & m_Falhou
    TstLog "=========================================================="
    If m_Falhou > 0 Then
        TstFalhar vbObjectError + 999, "tst_PriceTable_AdapterTests", _
                  "Uma ou mais assercoes contratuais da SPEC-011 (adapter) falharam."
    End If
End Sub

Private Sub Pular(ByVal descricao As String, ByVal motivo As String)
    TstLog " [SKIP] " & descricao & ": " & motivo
End Sub

' Texto de qualquer valor, sem depender da região (CStr de Boolean e Date muda com ela).
Private Function TextoDe(ByVal v As Variant) As String
    TextoDe = PriceTable_TextoInvariante(v)
End Function

' ==============================================================================
' Ponto de entrada
' ==============================================================================
Public Sub RunPriceTableAdapterContractTests()
    Dim errNum As Long, errDesc As String

    Zerar
    m_Sep = Application.PathSeparator
    TstLog "--- AUDITORIA DE CONTRATOS (SPEC-011 / lote 3: adapter e contratos p" & ChrW(250) & "blicos) ---"

    On Error GoTo Falha
    CapturarBase
    RemoverAbasDeTeste
    CriarPastaDeTeste
    m_TemAdo = AdoStreamDisponivel()
    m_TemAce = m_TemAdo And AceDisponivel()
    m_PodeCriarAbas = Not ThisWorkbook.ProtectStructure
    TstLog " [INFO] ADODB.Stream: " & IIf(m_TemAdo, "dispon" & ChrW(237) & "vel", "ausente") & " | provedor ACE: " & _
           IIf(m_TemAce, "dispon" & ChrW(237) & "vel", "ausente") & " | criar abas: " & IIf(m_PodeCriarAbas, "sim", "n" & ChrW(227) & "o")

    Test_01_RotinasPuras
    Test_02_Validacoes
    Test_03_SalvarNormal
    Test_04_Exportacao
    Test_05_Layout2027
    Test_06_CatalogoIndisponivel
    Test_07_Listagem
    Test_08_Recuperacao
    Test_09_Setup
    Test_10_TabelaReal
    Test_11_Desempenho

Fim:
    On Error Resume Next
    PriceTable_PersistenciaAmbienteTeste Nothing
    RemoverAbasDeTeste
    LimparPastaDeTeste
    RestaurarBase
    On Error GoTo 0
    Resumo "EXECU" & ChrW(199) & ChrW(195) & "O CONCLU" & ChrW(205) & "DA (SPEC-011 / lote 3)"
    Exit Sub

Falha:
    errNum = Err.Number: errDesc = Err.Description
    Verificar False, "Erro inesperado no teste (" & errNum & "): " & errDesc
    Resume Fim
End Sub

' ==============================================================================
' Teste 01: rotinas puras do mod_PriceTable_CsvService
' ==============================================================================
Private Sub Test_01_RotinasPuras()
    Dim itens As Collection
    Dim m As Variant
    Dim pastaCsv As String
    Dim r As Variant
    Dim cam1 As String, cam2 As String, cam3 As String, camX As String
    Dim t0 As Double

    ' --- PriceTable_MontarListaOrdenada (não depende de disco) ---
    VerificarVazio PriceTable_MontarListaOrdenada(Nothing), "01a Nothing"
    Set itens = New Collection
    VerificarVazio PriceTable_MontarListaOrdenada(itens), "01b Collection vazia"
    itens.Add "texto"
    itens.Add Array("c", "n", "1")
    itens.Add Array("c", "n", "1", "nao e data")
    VerificarVazio PriceTable_MontarListaOrdenada(itens), "01c itens inv" & ChrW(225) & "lidos s" & ChrW(227) & "o ignorados"

    Set itens = New Collection
    itens.Add Array("C:\x\A_1_2026-11-25_143207.csv", "A", "1", Momento(2026, 11, 25, 14, 32, 7), "REV1")
    itens.Add Array("C:\x\B_1_2026-11-26_090000.csv", "B", "1", Momento(2026, 11, 26, 9, 0, 0), "REV2")
    itens.Add Array("C:\x\C_1_2026-11-25_160000.csv", "C", "1", Momento(2026, 11, 25, 16, 0, 0))     ' sem revisão (4 posições)
    itens.Add "lixo no meio"
    m = PriceTable_MontarListaOrdenada(itens)
    VerificarIgual UBound(m, 1), 3, "01d tr" & ChrW(234) & "s itens v" & ChrW(225) & "lidos (o inv" & ChrW(225) & "lido some)"
    VerificarIgual LBound(m, 1), 1, "01e linhas de 1 a n"
    VerificarIgual UBound(m, 2), 5, "01f cinco colunas"
    VerificarIgual m(1, 2), "B", "01g mais recente primeiro"
    VerificarIgual m(2, 2), "C", "01h depois o das 16:00"
    VerificarIgual m(3, 2), "A", "01i mais antigo por " & ChrW(250) & "ltimo"
    VerificarIgual m(1, 1), "C:\x\B_1_2026-11-26_090000.csv", "01j coluna 1: caminho completo"
    VerificarIgual m(1, 3), "1", "01k coluna 3: n" & ChrW(250) & "mero"
    VerificarMomento m(1, 4), Momento(2026, 11, 26, 9, 0, 0), "01l coluna 4: data e hora (Date)"
    VerificarIgual m(1, 5), "REV2", "01m coluna 5: revis" & ChrW(227) & "o"
    VerificarIgual m(2, 5), "", "01n item sem revis" & ChrW(227) & "o: texto vazio"

    ' mesmo segundo: o sufixo -2 é o mais novo; empate total mantém a ordem de entrada
    Set itens = New Collection
    itens.Add Array("C:\x\T_1_2026-11-25_143207.csv", "T", "1", Momento(2026, 11, 25, 14, 32, 7), "a")
    itens.Add Array("C:\x\T_1_2026-11-25_143207-2.csv", "T", "1", Momento(2026, 11, 25, 14, 32, 7), "b")
    itens.Add Array("C:\x\T_1_2026-11-25_143207-3.csv", "T", "1", Momento(2026, 11, 25, 14, 32, 7), "c")
    itens.Add Array("C:\y\Z_1_2026-11-25_143207.csv", "Z", "1", Momento(2026, 11, 25, 14, 32, 7), "d")
    m = PriceTable_MontarListaOrdenada(itens)
    VerificarIgual m(1, 5), "c", "01o -3 antes de -2"
    VerificarIgual m(2, 5), "b", "01p -2 antes do sem sufixo"
    VerificarIgual m(3, 5), "a", "01q sem sufixo: ordem de entrada no empate"
    VerificarIgual m(4, 5), "d", "01r empate total: ordem de entrada (est" & ChrW(225) & "vel)"

    ' --- PriceTable_BuscarUltimaDoDemonstrativo (só a pasta, sem catálogo) ---
    VerificarVazio PriceTable_BuscarUltimaDoDemonstrativo(m_Pasta & m_Sep & "nao_existe", m_Sep, "Exemplo01.xlsm"), "01s pasta ausente"
    If Not m_TemAdo Then
        Pular "01 BuscarUltimaDoDemonstrativo com arquivos", "ADODB.Stream indispon" & ChrW(237) & "vel (s" & ChrW(243) & " Windows)."
        Exit Sub
    End If

    pastaCsv = m_Pasta & m_Sep & "pura" & m_Sep & CSV_PASTA
    PriceTable_GarantirPasta m_Pasta & m_Sep & "pura"
    PriceTable_GarantirPasta pastaCsv
    VerificarVazio PriceTable_BuscarUltimaDoDemonstrativo(pastaCsv, m_Sep, "Exemplo01.xlsm"), "01t pasta sem arquivos"

    cam1 = GravarCsvValido(pastaCsv, "TABELA ANTIGA", "1002", Momento(2026, 11, 20, 10, 0, 0), "REV1", "Exemplo01.xlsm", "CIF", 0)
    cam2 = GravarCsvValido(pastaCsv, "TABELA NOVA", "28001", Momento(2026, 11, 22, 9, 0, 0), "REV1", "Exemplo01.xlsm", "FOB", 5.15)
    cam3 = GravarCsvValido(pastaCsv, "TABELA OUTRA", "1003", Momento(2026, 11, 25, 8, 0, 0), "REV1", "Exemplo02.xlsm", "CIF", 0)
    camX = pastaCsv & m_Sep & "LIXO_9_2026-12-01_000000.csv"            ' nome válido, conteúdo inválido, o mais novo de todos
    PriceTable_GravarTextoUtf8 camX, "isto nao e um instantaneo"

    r = PriceTable_BuscarUltimaDoDemonstrativo(pastaCsv, m_Sep, "Exemplo01.xlsm")
    Verificar IsArray(r), "01u devolve um Array"
    If IsArray(r) Then
        VerificarIgual UBound(r) - LBound(r) + 1, 5, "01v cinco posi" & ChrW(231) & ChrW(245) & "es"
        VerificarIgual r(0), "TABELA NOVA", "01w nome (#nome_tabela): o mais recente do Exemplo01, mesmo com um mais novo do Exemplo02"
        VerificarIgual r(1), "28001", "01x n" & ChrW(250) & "mero (#numero_tabela)"
        VerificarIgual r(2), cam2, "01y caminho completo"
        VerificarIgual r(3), "FOB", "01z tipo de frete"
        VerificarAprox r(4), 5.15, "01aa cota" & ChrW(231) & ChrW(227) & "o do d" & ChrW(243) & "lar"
        VerificarIgual VarType(r(4)), vbDouble, "01ab cota" & ChrW(231) & ChrW(227) & "o como Double"
    End If
    r = PriceTable_BuscarUltimaDoDemonstrativo(pastaCsv, m_Sep, "EXEMPLO01.XLSM")
    Verificar IsArray(r), "01ac sem diferenciar mai" & ChrW(250) & "sculas"
    r = PriceTable_BuscarUltimaDoDemonstrativo(pastaCsv & m_Sep, m_Sep, "Exemplo02.xlsm")
    If IsArray(r) Then VerificarIgual r(0), "TABELA OUTRA", "01ad Exemplo02 (pasta com separador no fim)" Else Verificar False, "01ad Exemplo02 encontrado"
    VerificarVazio PriceTable_BuscarUltimaDoDemonstrativo(pastaCsv, m_Sep, "Exemplo03.xlsm"), "01ae demonstrativo sem .csv"
    VerificarVazio PriceTable_BuscarUltimaDoDemonstrativo(pastaCsv, m_Sep, ""), "01af nome vazio"
    VerificarVazio PriceTable_BuscarUltimaDoDemonstrativo("", m_Sep, "Exemplo01.xlsm"), "01ag pasta vazia"

    ' arquivo sem o metadado de cotação: 0
    Kill cam2
    r = PriceTable_BuscarUltimaDoDemonstrativo(pastaCsv, m_Sep, "Exemplo01.xlsm")
    If IsArray(r) Then
        VerificarIgual r(0), "TABELA ANTIGA", "01ah sem o mais novo, vale o anterior"
        VerificarAprox r(4), 0, "01ai sem cota" & ChrW(231) & ChrW(227) & "o: 0"
    Else
        Verificar False, "01ah o anterior foi encontrado"
    End If
End Sub

' ==============================================================================
' Teste 02: validações e estado do Excel (Critério 11)
' ==============================================================================
Private Sub Test_02_Validacoes()
    Dim pasta As String
    Dim amb As Object
    Dim tabela As Object
    Dim antes As String
    Dim e As Long

    If Not m_TemAdo Then Pular "02 validacoes", "ADODB.Stream indispon" & ChrW(237) & "vel (s" & ChrW(243) & " Windows).": Exit Sub

    pasta = m_Pasta & m_Sep & "valida"
    MkDir pasta
    Set amb = NovoAmbiente(pasta, "1002 - PR - TABELA TESTE - REV1.xlsm", CaminhoTemp("nao_existe.xlsx"))

    ' 1103: sem pasta (o demonstrativo nunca foi salvo) e em endereço http, antes de qualquer outra validação
    PriceTable_PersistenciaAmbienteTeste NovoAmbiente(vbNullString, "x.xlsm", vbNullString)
    antes = EstadoExcel()
    VerificarIgual ErroDe("PriceTable_SalvarInstantaneo", "", "", ""), vbObjectError + 1103, "02a Salvar sem pasta: 1103 (antes do 1105)"
    Verificar InStr(1, m_UltimaDescricao, "pasta local ou de rede", vbTextCompare) > 0, "02b mensagem do 1103"
    VerificarIgual EstadoExcel(), antes, "02c estado do Excel restaurado depois do erro"
    VerificarIgual ErroDe("PriceTable_ListarPrecificacoes"), vbObjectError + 1103, "02d Listar sem pasta: 1103"
    VerificarIgual EstadoExcel(), antes, "02e estado restaurado (Listar)"
    VerificarVazio Rodar("PriceTable_RecuperarIdentificacao"), "02f Recuperar sem pasta: Empty, sem erro"
    PriceTable_PersistenciaAmbienteTeste NovoAmbiente("https://exemplo.sharepoint.com/x", "x.xlsm", vbNullString)
    VerificarIgual ErroDe("PriceTable_SalvarInstantaneo", "T", "1002", "CIF"), vbObjectError + 1103, "02g Salvar em endere" & ChrW(231) & "o http: 1103"
    VerificarIgual ErroDe("PriceTable_ListarPrecificacoes"), vbObjectError + 1103, "02h Listar em endere" & ChrW(231) & "o http: 1103"
    VerificarVazio Rodar("PriceTable_RecuperarIdentificacao"), "02i Recuperar em endere" & ChrW(231) & "o http: Empty"

    ' 1105: identificação inválida
    PriceTable_PersistenciaAmbienteTeste amb
    VerificarIgual ErroDe("PriceTable_SalvarInstantaneo", "", "1002", "CIF"), vbObjectError + 1105, "02j nome vazio: 1105"
    VerificarIgual ErroDe("PriceTable_SalvarInstantaneo", "   ", "1002", "CIF"), vbObjectError + 1105, "02k nome s" & ChrW(243) & " com espa" & ChrW(231) & "os: 1105"
    VerificarIgual ErroDe("PriceTable_SalvarInstantaneo", "T", "", "CIF"), vbObjectError + 1105, "02l n" & ChrW(250) & "mero vazio: 1105"
    VerificarIgual ErroDe("PriceTable_SalvarInstantaneo", "T", "1002", ""), vbObjectError + 1105, "02m frete vazio: 1105 (Crit" & ChrW(233) & "rio 6B)"
    VerificarIgual ErroDe("PriceTable_SalvarInstantaneo", "T", "1002", "XYZ"), vbObjectError + 1105, "02n frete que n" & ChrW(227) & "o " & ChrW(233) & " CIF nem FOB: 1105"
    VerificarIgual EstadoExcel(), antes, "02o estado restaurado depois do 1105"

    ' 1106: Exportações sem cotação
    VerificarIgual ErroDe("PriceTable_SalvarInstantaneo", "T", "28001", "FOB", 0), vbObjectError + 1106, "02p Exporta" & ChrW(231) & ChrW(245) & "es com cota" & ChrW(231) & ChrW(227) & "o 0: 1106 (Crit" & ChrW(233) & "rio 6C)"
    Verificar InStr(1, m_UltimaDescricao, "cota", vbTextCompare) > 0, "02q mensagem do 1106 fala da cota" & ChrW(231) & ChrW(227) & "o"
    VerificarIgual ErroDe("PriceTable_SalvarInstantaneo", "T", "28001", "FOB"), vbObjectError + 1106, "02r Exporta" & ChrW(231) & ChrW(245) & "es sem o 4" & ChrW(186) & " argumento: 1106"
    VerificarIgual ErroDe("PriceTable_SalvarInstantaneo", "T", "28999", "FOB", -2), vbObjectError + 1106, "02s cota" & ChrW(231) & ChrW(227) & "o negativa: 1106"
    VerificarIgual EstadoExcel(), antes, "02t estado restaurado depois do 1106"
    Verificar Not PastaExisteT(pasta & m_Sep & CSV_PASTA), "02u nenhuma valida" & ChrW(231) & ChrW(227) & "o criou a pasta .csv"

    If Not m_PodeCriarAbas Then Pular "02 1101 e 1102", "estrutura do arquivo protegida: n" & ChrW(227) & "o d" & ChrW(225) & " para criar a tabela sint" & ChrW(233) & "tica.": Exit Sub

    ' 1101: nenhuma linha com código
    Set tabela = ConstruirTabela("tmp_cf_vazia", 1, "vazia")
    PriceTable_PersistenciaAmbienteTeste amb, tabela
    VerificarIgual ErroDe("PriceTable_SalvarInstantaneo", "T", "1002", "CIF"), vbObjectError + 1101, "02v tabela sem nenhuma linha com C" & ChrW(243) & "digo: 1101"
    Verificar InStr(1, m_UltimaDescricao, "produtos", vbTextCompare) > 0, "02w mensagem do 1101"
    VerificarIgual EstadoExcel(), antes, "02x estado restaurado depois do 1101"
    Verificar Not PastaExisteT(pasta & m_Sep & CSV_PASTA), "02y 1101 antes de criar a pasta .csv"

    ' 1102: coluna obrigatória ausente, informando a coluna
    Set tabela = ConstruirTabela("tmp_cf_sem_pfc", 1, "fixture", Col_PrecoFinalCaixa())
    PriceTable_PersistenciaAmbienteTeste amb, tabela
    VerificarIgual ErroDe("PriceTable_SalvarInstantaneo", "T", "1002", "CIF"), vbObjectError + 1102, "02z tabela sem a coluna Pre" & ChrW(231) & "o Final Caixa: 1102"
    Verificar InStr(1, m_UltimaDescricao, Col_PrecoFinalCaixa(), vbTextCompare) > 0, "02aa a mensagem informa a coluna"
    VerificarIgual EstadoExcel(), antes, "02ab estado restaurado depois do 1102"
    Set tabela = ConstruirTabela("tmp_cf_sem_ipi", 1, "fixture", Col_IPI())
    PriceTable_PersistenciaAmbienteTeste amb, tabela
    VerificarIgual ErroDe("PriceTable_SalvarInstantaneo", "T", "1002", "CIF"), vbObjectError + 1102, "02ac tabela sem a coluna IPI: 1102"
    Verificar InStr(1, m_UltimaDescricao, Col_IPI(), vbTextCompare) > 0, "02ad a mensagem informa IPI"
    Verificar Not PastaExisteT(pasta & m_Sep & CSV_PASTA), "02ae nenhuma falha de coluna criou a pasta .csv"
    PriceTable_PersistenciaAmbienteTeste Nothing
End Sub

' ==============================================================================
' Teste 03: salvamento normal (Critérios 1, 2, 3, 5, 6, 6B, 9 e a linha do catálogo)
' ==============================================================================
Private Sub Test_03_SalvarNormal()
    Dim pasta As String, pastaCsv As String, base As String
    Dim amb As Object
    Dim tabela As Object
    Dim antes As String
    Dim caminho As String, caminho2 As String
    Dim nome As String, numero As String
    Dim momentoArq As Date, m2 As Date
    Dim meta As Object
    Dim regs As Variant
    Dim n As Long
    Dim texto As String
    Dim reg As Object
    Dim i As Long
    Dim vistos As Object
    Dim c As Variant
    Dim paths(1 To 3) As String

    If Not m_TemAdo Then Pular "03 salvar", "ADODB.Stream indispon" & ChrW(237) & "vel (s" & ChrW(243) & " Windows).": Exit Sub
    If Not m_PodeCriarAbas Then Pular "03 salvar", "estrutura do arquivo protegida: n" & ChrW(227) & "o d" & ChrW(225) & " para criar a tabela sint" & ChrW(233) & "tica.": Exit Sub

    pasta = m_Pasta & m_Sep & "1002 - TABELA TESTE"
    pastaCsv = pasta & m_Sep & CSV_PASTA
    MkDir pasta
    base = CaminhoTemp("base_salvar.xlsx")
    If m_TemAce Then
        Catalogo_CriarBase base
    Else
        base = CaminhoTemp("sem_ace.xlsx")
    End If
    Set amb = NovoAmbiente(pasta, "1002 - PR - TABELA TESTE - REV1.xlsm", base)
    Set tabela = ConstruirTabela("tmp_cf_fixture", 1, "fixture")
    PriceTable_PersistenciaAmbienteTeste amb, tabela
    antes = EstadoExcel()

    ' --- Critério 1: pasta .csv criada sob demanda (chamada de 3 argumentos, como na spec-010 antiga) ---
    Verificar Not PastaExisteT(pastaCsv), "03a a pasta .csv n" & ChrW(227) & "o existe antes do primeiro salvamento"
    caminho = CStr(Rodar("PriceTable_SalvarInstantaneo", "TABELA TESTE", "1002", "FOB"))
    Verificar PastaExisteT(pastaCsv), "03b o primeiro salvamento criou a pasta .csv"
    VerificarIgual Left$(caminho, Len(pastaCsv) + 1), pastaCsv & m_Sep, "03c o caminho devolvido est" & ChrW(225) & " na pasta .csv do demonstrativo"
    Verificar ArquivoExisteT(caminho), "03d o arquivo existe"
    VerificarIgual EstadoExcel(), antes, "03e estado do Excel restaurado"
    If m_TemAce Then
        VerificarIgual PriceTable_PersistenciaMensagem(), "", "03f nenhum aviso quando o cat" & ChrW(225) & "logo funciona"
        VerificarIgual PriceTable_PersistenciaTentativas(), 1, "03g uma tentativa no cat" & ChrW(225) & "logo"
    End If

    Verificar PriceTable_DecomporNomeArquivo(NomeDoArquivo(caminho), nome, numero, momentoArq), "03h o nome segue o padr" & ChrW(227) & "o do RF-03"
    VerificarIgual nome, "TABELA TESTE", "03i nome no arquivo"
    VerificarIgual numero, "1002", "03j n" & ChrW(250) & "mero no arquivo"

    ' --- Critério 9: ida e volta pelo leitor da spec-008 ---
    n = PriceTable_LerCsv(caminho, meta, regs)
    VerificarIgual n, 3, "03k PriceTable_LerCsv: 3 registros (a linha sem C" & ChrW(243) & "digo fica de fora)"
    VerificarIgual meta("registros"), "3", "03l #registros = 3 (Crit" & ChrW(233) & "rio 5)"
    VerificarAprox Val(meta("checksum_preco_final_caixa")), 225.5, "03m checksum = soma dos pre" & ChrW(231) & "os finais por caixa (Crit" & ChrW(233) & "rio 4)"

    ' --- metadados (RF-04) ---
    VerificarIgual meta("versao"), "1", "03n #versao 1"
    VerificarIgual meta("nome_tabela"), "TABELA TESTE", "03o #nome_tabela"
    VerificarIgual meta("numero_tabela"), "1002", "03p #numero_tabela"
    VerificarIgual meta("tipo_frete"), "FOB", "03q #tipo_frete (Crit" & ChrW(233) & "rio 6B)"
    Verificar PriceTable_LerMomentoInvariante(CStr(meta("salvo_em")), m2), "03r #salvo_em no formato yyyy-mm-dd hh:nn:ss"
    Verificar Abs(CDbl(m2) - CDbl(momentoArq)) < 0.5 / 86400#, "03s #salvo_em coincide com a data e hora do nome (Now capturado uma vez)"
    Verificar Len(CStr(meta("usuario"))) > 0, "03t #usuario preenchido"
    VerificarIgual meta("uf_tabela"), "PR", "03u #uf_tabela pela faixa do n" & ChrW(250) & "mero"
    VerificarIgual meta("estado_tabela"), T_Parana(), "03v #estado_tabela"
    VerificarIgual meta("demonstrativo"), "1002 - PR - TABELA TESTE - REV1.xlsm", "03w #demonstrativo"
    VerificarIgual meta("revisao"), "REV1", "03x #revisao derivada do nome do arquivo"
    VerificarIgual meta("uf_destino"), UfDestinoReal(), "03y #uf_destino = AreaCartoes!E9"
    VerificarIgual meta("pacote_custos"), PacoteReal(), "03z #pacote_custos = pacote ativo"
    VerificarIgual meta("cotacao_dolar"), "", "03aa #cotacao_dolar vazio fora de Exporta" & ChrW(231) & ChrW(245) & "es"
    VerificarIgual meta("regime"), "", "03ab #regime vazio"
    VerificarIgual meta("data_vigencia"), "", "03ac #data_vigencia vazia"

    ' --- Critério 3: fidelidade dos preços e dos demais campos ---
    If IsArray(regs) Then
        VerificarIgual regs(1, 1), "NC0101", "03ad registro 1: c" & ChrW(243) & "digo"
        VerificarIgual regs(1, 2), "Detergente 500 ml", "03ae registro 1: descri" & ChrW(231) & ChrW(227) & "o"
        VerificarIgual regs(1, 6), "07891234567895", "03af c" & ChrW(243) & "digo de barras com zero " & ChrW(224) & " esquerda"
        VerificarAprox regs(1, 4), 12, "03ag qtd_padrao"
        VerificarAprox regs(1, 5), 6.2, "03ah peso_kg"
        VerificarAprox regs(1, 7), 0.05, "03ai ipi (layout 1)"
        VerificarAprox regs(1, 8), 0, "03aj icms_st"
        VerificarAprox regs(1, 9), 98.4, "03ak pre" & ChrW(231) & "o base caixa"
        VerificarAprox regs(1, 10), 8.2, "03al pre" & ChrW(231) & "o base unit" & ChrW(225) & "rio"
        VerificarAprox regs(1, 11), 112.75, "03am pre" & ChrW(231) & "o final caixa: Round(112,754; 2)"
        VerificarAprox regs(1, 12), 9.4, "03an pre" & ChrW(231) & "o final unit" & ChrW(225) & "rio"
        VerificarAprox regs(2, 12), 18.79, "03ao pre" & ChrW(231) & "o final unit" & ChrW(225) & "rio: Round(18,786; 2)"
        VerificarVazio regs(1, 13), "03ap posi" & ChrW(231) & ChrW(227) & "o 13 (cbs) no layout 1"
        VerificarVazio regs(1, 14), "03aq posi" & ChrW(231) & ChrW(227) & "o 14 (ibs) no layout 1"
        VerificarIgual regs(3, 1), "NC0103", "03ar registro 3: c" & ChrW(243) & "digo"
        VerificarIgual regs(3, 2), "Sabao " & Chr$(34) & "Especial" & Chr$(34) & "; extra", "03as descri" & ChrW(231) & ChrW(227) & "o com aspas e ponto e v" & ChrW(237) & "rgula"
        VerificarVazio regs(3, 4), "03at qtd_padrao vazia n" & ChrW(227) & "o vira 0"
        VerificarVazio regs(3, 7), "03au ipi n" & ChrW(227) & "o num" & ChrW(233) & "rico n" & ChrW(227) & "o vira 0"
        VerificarVazio regs(3, 9), "03av pre" & ChrW(231) & "o vazio n" & ChrW(227) & "o vira 0"
        VerificarVazio regs(3, 11), "03aw pre" & ChrW(231) & "o final vazio n" & ChrW(227) & "o vira 0"
        VerificarVazio regs(3, 12), "03ax pre" & ChrW(231) & "o em texto n" & ChrW(227) & "o vira 0"
    Else
        Verificar False, "03ad registros lidos"
    End If

    ' --- Critério 6: sigilo comercial ---
    texto = LerArquivoTexto(caminho)
    Verificar InStr(1, texto, CENTINELA_CUSTO, vbBinaryCompare) = 0, "03ay o custo n" & ChrW(227) & "o est" & ChrW(225) & " no .csv"
    Verificar InStr(1, texto, "0.0123", vbBinaryCompare) = 0 And InStr(1, texto, "0.0456", vbBinaryCompare) = 0 And _
              InStr(1, texto, "0.0789", vbBinaryCompare) = 0 And InStr(1, texto, "0.0321", vbBinaryCompare) = 0, _
              "03az frete, acordo, comiss" & ChrW(227) & "o e outros n" & ChrW(227) & "o est" & ChrW(227) & "o no .csv"
    Verificar InStr(1, texto, "0.3456", vbBinaryCompare) = 0, "03ba a margem bruta n" & ChrW(227) & "o est" & ChrW(225) & " no .csv"
    Verificar CabecalhoSemColunasSigilosas(texto), "03bb o cabe" & ChrW(231) & "alho n" & ChrW(227) & "o tem custo, frete, acordo, comiss" & ChrW(227) & "o, outros nem margem"

    ' --- linha do catálogo ---
    If m_TemAce Then
        VerificarIgual ContarLinhas(base), 1, "03bc uma linha no cat" & ChrW(225) & "logo"
        Set reg = LinhaDoCatalogo(base, caminho)
        If reg Is Nothing Then
            Verificar False, "03bd linha do cat" & ChrW(225) & "logo encontrada pelo caminho"
        Else
            VerificarIgual Util_Texto(reg("nome_tabela")), "TABELA TESTE", "03bd cat" & ChrW(225) & "logo: nome_tabela"
            VerificarIgual Util_Texto(reg("numero_tabela")), "1002", "03be cat" & ChrW(225) & "logo: numero_tabela"
            VerificarIgual Util_Texto(reg("qtd_produtos")), "3", "03bf cat" & ChrW(225) & "logo: qtd_produtos = #registros (Crit" & ChrW(233) & "rio 5)"
            VerificarAprox Val(Util_Texto(reg("checksum_preco_final_caixa"))), 225.5, "03bg cat" & ChrW(225) & "logo: checksum"
            VerificarIgual Util_Texto(reg("versao_layout")), "1", "03bh cat" & ChrW(225) & "logo: versao_layout"
            VerificarIgual Util_Texto(reg("uf_tabela")), "PR", "03bi cat" & ChrW(225) & "logo: uf_tabela"
            VerificarIgual Util_Texto(reg("estado_tabela")), T_Parana(), "03bj cat" & ChrW(225) & "logo: estado_tabela"
            VerificarIgual Util_Texto(reg("revisao")), "REV1", "03bk cat" & ChrW(225) & "logo: revisao"
            VerificarIgual Util_Texto(reg("tipo_frete")), "FOB", "03bl cat" & ChrW(225) & "logo: tipo_frete (Crit" & ChrW(233) & "rio 6B)"
            VerificarIgual Util_Texto(reg("regime")), "", "03bm cat" & ChrW(225) & "logo: regime vazio"
            VerificarIgual Util_Texto(reg("cotacao_dolar")), "", "03bn cat" & ChrW(225) & "logo: cotacao_dolar vazia"
            VerificarIgual Util_Texto(reg("pasta_csv")), pastaCsv, "03bo cat" & ChrW(225) & "logo: pasta_csv"
            VerificarIgual Util_Texto(reg("pasta_demonstrativo")), pasta, "03bp cat" & ChrW(225) & "logo: pasta_demonstrativo"
            VerificarIgual Util_Texto(reg("arquivo_csv")), NomeDoArquivo(caminho), "03bq cat" & ChrW(225) & "logo: arquivo_csv"
            VerificarIgual Util_Texto(reg("id_precificacao")), Left$(NomeDoArquivo(caminho), Len(NomeDoArquivo(caminho)) - 4), "03br cat" & ChrW(225) & "logo: id_precificacao"
            VerificarIgual Util_Texto(reg("salvo_em")), CStr(meta("salvo_em")), "03bs cat" & ChrW(225) & "logo: salvo_em igual ao do .csv"
            VerificarIgual Util_Texto(reg("demonstrativo")), "1002 - PR - TABELA TESTE - REV1.xlsm", "03bt cat" & ChrW(225) & "logo: demonstrativo"
        End If
    End If

    ' --- Critério 2: nenhum arquivo é sobrescrito, com ou sem o mesmo segundo ---
    Set vistos = CreateObject("Scripting.Dictionary")
    vistos.CompareMode = vbTextCompare
    vistos(caminho) = True
    For i = 1 To 3
        paths(i) = CStr(Rodar("PriceTable_SalvarInstantaneo", "TABELA TESTE", "1002", "FOB"))
        If vistos.Exists(paths(i)) Then Verificar False, "03bu salvamento " & i & ": caminho repetido " & paths(i)
        vistos(paths(i)) = True
    Next i
    VerificarIgual vistos.Count, 4, "03bv quatro salvamentos, quatro caminhos distintos"
    n = 0
    For Each c In vistos.Keys
        If ArquivoExisteT(CStr(c)) Then n = n + 1
    Next c
    VerificarIgual n, 4, "03bw os quatro arquivos existem (nenhum foi sobrescrito)"
    For i = 1 To 3
        If InStr(1, paths(i), "-2.csv", vbTextCompare) > 0 Or InStr(1, paths(i), "-3.csv", vbTextCompare) > 0 Then
            TstLog " [INFO] houve salvamento no mesmo segundo: " & NomeDoArquivo(paths(i))
        End If
    Next i
    If m_TemAce Then VerificarIgual ContarLinhas(base), 4, "03bx os quatro est" & ChrW(227) & "o no cat" & ChrW(225) & "logo, sem duplicar"

    ' --- nome com / : e _ (Critério 2) e frete com espaço (Critério 6B) ---
    caminho2 = CStr(Rodar("PriceTable_SalvarInstantaneo", "TABELA D/A: B_C", "1002", "CIF ", 5.15))
    Verificar ArquivoExisteT(caminho2), "03by nome com / : e _ gera arquivo v" & ChrW(225) & "lido"
    Verificar PriceTable_DecomporNomeArquivo(NomeDoArquivo(caminho2), nome, numero, momentoArq), "03bz o nome sanitizado ainda segue o padr" & ChrW(227) & "o"
    VerificarIgual nome, "TABELA D-A- B-C", "03ca / : e _ viram -"
    n = PriceTable_LerCsv(caminho2, meta, regs)
    VerificarIgual meta("nome_tabela"), "TABELA D/A: B_C", "03cb #nome_tabela guarda o nome original"
    VerificarIgual meta("tipo_frete"), "CIF", "03cc ""CIF "" com espa" & ChrW(231) & "o " & ChrW(233) & " aceito como CIF (Crit" & ChrW(233) & "rio 6B)"
    VerificarIgual meta("cotacao_dolar"), "", "03cd cota" & ChrW(231) & ChrW(227) & "o ignorada fora de Exporta" & ChrW(231) & ChrW(245) & "es (Crit" & ChrW(233) & "rio 6C)"

    ' --- Código de Barras é opcional na CfPcfic ---
    Set tabela = ConstruirTabela("tmp_cf_sem_barras", 1, "fixture", Col_CodigoBarras())
    PriceTable_PersistenciaAmbienteTeste amb, tabela
    caminho2 = CStr(Rodar("PriceTable_SalvarInstantaneo", "SEM BARRAS", "1002", "CIF"))
    n = PriceTable_LerCsv(caminho2, meta, regs)
    VerificarIgual n, 3, "03ce sem a coluna C" & ChrW(243) & "digo de Barras o salvamento funciona"
    If IsArray(regs) Then VerificarIgual Len(CStr(regs(1, 6))), 0, "03cf c" & ChrW(243) & "digo de barras vazio"
    PriceTable_PersistenciaAmbienteTeste Nothing
End Sub

' ==============================================================================
' Teste 04: Exportações (Critério 6C)
' ==============================================================================
Private Sub Test_04_Exportacao()
    Dim pasta As String, base As String
    Dim amb As Object
    Dim tabela As Object
    Dim caminho As String
    Dim meta As Object
    Dim regs As Variant
    Dim reg As Object
    Dim r As Variant

    If Not m_TemAdo Then Pular "04 exportacao", "ADODB.Stream indispon" & ChrW(237) & "vel (s" & ChrW(243) & " Windows).": Exit Sub
    If Not m_PodeCriarAbas Then Pular "04 exportacao", "estrutura do arquivo protegida.": Exit Sub

    pasta = m_Pasta & m_Sep & "28001 - EXPORTACAO"
    MkDir pasta
    base = CaminhoTemp("base_exportacao.xlsx")
    If m_TemAce Then
        Catalogo_CriarBase base
    Else
        base = CaminhoTemp("sem_ace.xlsx")
    End If
    Set amb = NovoAmbiente(pasta, "28001 - EX - EXPORTACAO AMERICA - REV1.xlsm", base)
    Set tabela = ConstruirTabela("tmp_cf_export", 1, "fixture")
    PriceTable_PersistenciaAmbienteTeste amb, tabela

    caminho = CStr(Rodar("PriceTable_SalvarInstantaneo", "EXPORTA" & ChrW(199) & ChrW(195) & "O AM" & ChrW(201) & "RICA", "28001", "FOB", 5.15))
    Call PriceTable_LerCsv(caminho, meta, regs)
    VerificarIgual meta("cotacao_dolar"), "5.15", "04a #cotacao_dolar;5.15 no .csv"
    VerificarIgual meta("uf_tabela"), "EX", "04b #uf_tabela EX"
    VerificarIgual meta("tipo_frete"), "FOB", "04c #tipo_frete FOB"
    VerificarIgual meta("nome_tabela"), "EXPORTA" & ChrW(199) & ChrW(195) & "O AM" & ChrW(201) & "RICA", "04d nome com acentos preservado (UTF-8)"
    If m_TemAce Then
        Set reg = LinhaDoCatalogo(base, caminho)
        If reg Is Nothing Then
            Verificar False, "04e linha do cat" & ChrW(225) & "logo"
        Else
            VerificarIgual Util_Texto(reg("cotacao_dolar")), "5.15", "04e cat" & ChrW(225) & "logo: cotacao_dolar = 5.15"
            VerificarIgual Util_Texto(reg("uf_tabela")), "EX", "04f cat" & ChrW(225) & "logo: uf_tabela EX"
        End If
    End If

    r = Rodar("PriceTable_RecuperarIdentificacao")
    If IsArray(r) Then
        VerificarIgual r(1), "28001", "04g recupera o n" & ChrW(250) & "mero"
        VerificarIgual r(3), "FOB", "04h recupera o frete (4" & ChrW(170) & " posi" & ChrW(231) & ChrW(227) & "o)"
        VerificarAprox r(4), 5.15, "04i recupera a cota" & ChrW(231) & ChrW(227) & "o na 5" & ChrW(170) & " posi" & ChrW(231) & ChrW(227) & "o (Crit" & ChrW(233) & "rio 6C)"
    Else
        Verificar False, "04g identifica" & ChrW(231) & ChrW(227) & "o recuperada"
    End If
    PriceTable_PersistenciaAmbienteTeste Nothing
End Sub

' ==============================================================================
' Teste 05: layout de 2027 (Critérios 6D e 6E)
' ==============================================================================
Private Sub Test_05_Layout2027()
    Dim pasta As String, base As String
    Dim amb As Object
    Dim tabela As Object
    Dim caminho As String
    Dim meta As Object
    Dim regs As Variant
    Dim reg As Object
    Dim n As Long
    Dim texto As String
    Dim cab As String
    Dim colunas As Variant

    If Not m_TemAdo Then Pular "05 layout 2027", "ADODB.Stream indispon" & ChrW(237) & "vel (s" & ChrW(243) & " Windows).": Exit Sub
    If Not m_PodeCriarAbas Then Pular "05 layout 2027", "estrutura do arquivo protegida.": Exit Sub

    pasta = m_Pasta & m_Sep & "1002 - TABELA 2027"
    MkDir pasta
    base = CaminhoTemp("base_2027.xlsx")
    If m_TemAce Then
        Catalogo_CriarBase base
    Else
        base = CaminhoTemp("sem_ace.xlsx")
    End If
    Set amb = NovoAmbiente(pasta, "1002 - PR - TABELA 2027 - REV1.xlsm", base)
    colunas = Array("CBS/IBS", Nome2027Sem1(), Nome2027Sem2())
    amb("regime") = "RTC_2027"
    amb("vigencia") = DateSerial(2027, 1, 1)
    amb("municipio") = 4106902#
    amb("colunas2027") = colunas
    Set tabela = ConstruirTabela("tmp_cf_2027", 2, "fixture")
    PriceTable_PersistenciaAmbienteTeste amb, tabela

    caminho = CStr(Rodar("PriceTable_SalvarInstantaneo", "TABELA 2027", "1002", "CIF"))
    n = PriceTable_LerCsv(caminho, meta, regs)
    VerificarIgual n, 3, "05a 3 registros no layout 2"
    VerificarIgual meta("versao"), "2", "05b #versao;2"
    VerificarIgual meta("regime"), "RTC_2027", "05c #regime;RTC_2027"
    VerificarIgual meta("data_vigencia"), "2027-01-01", "05d #data_vigencia;2027-01-01 (Date)"
    VerificarIgual meta("municipio_ibge"), "4106902", "05e #municipio_ibge;4106902 (n" & ChrW(250) & "mero)"
    texto = LerArquivoTexto(caminho)
    Verificar InStr(1, texto, "#versao;2", vbBinaryCompare) > 0, "05f o arquivo traz #versao;2"
    cab = LinhaDeCabecalho(texto)
    Verificar InStr(1, ";" & cab & ";", ";ipi;cbs_ibs;icms_st;", vbBinaryCompare) > 0, "05g colunas ipi e cbs_ibs (Crit" & ChrW(233) & "rio 6E)"
    Verificar InStr(1, ";" & cab & ";", ";cbs;", vbBinaryCompare) = 0 And InStr(1, ";" & cab & ";", ";ibs;", vbBinaryCompare) = 0, "05h sem as colunas cbs e ibs separadas"
    Verificar InStr(1, cab, "preco_nf_caixa;preco_nf_unitario", vbBinaryCompare) > 0 And InStr(1, cab, "preco_sem_cbs_ibs", vbBinaryCompare) = 0, "05i colunas preco_nf_*"
    Verificar InStr(1, ";" & cab & ";", ";preco_base_caixa;", vbBinaryCompare) = 0, "05j sem preco_base_caixa"
    If IsArray(regs) Then
        VerificarAprox regs(1, 7), 0.05, "05k posi" & ChrW(231) & ChrW(227) & "o 7 = ipi no layout 2"
        VerificarAprox regs(1, 13), 0.087921, "05l posi" & ChrW(231) & ChrW(227) & "o 13 = cbs_ibs"
        VerificarVazio regs(1, 14), "05m posi" & ChrW(231) & ChrW(227) & "o 14 (reservada)"
        VerificarAprox regs(1, 9), 1316.23, "05n posi" & ChrW(231) & ChrW(227) & "o 9 = pre" & ChrW(231) & "o NF caixa"
        VerificarAprox regs(1, 10), 109.69, "05o posi" & ChrW(231) & ChrW(227) & "o 10 = pre" & ChrW(231) & "o NF unit" & ChrW(225) & "rio"
        VerificarAprox regs(1, 11), 112.75, "05p pre" & ChrW(231) & "o final caixa"
        VerificarAprox regs(2, 12), 18.79, "05q pre" & ChrW(231) & "o final unit" & ChrW(225) & "rio"
        VerificarVazio regs(3, 13), "05r cbs_ibs vazio n" & ChrW(227) & "o vira 0"
        VerificarVazio regs(3, 7), "05r2 ipi ""n/d"" vira vazio"
    Else
        Verificar False, "05k registros lidos"
    End If
    Verificar InStr(1, texto, CENTINELA_CUSTO, vbBinaryCompare) = 0, "05s o custo n" & ChrW(227) & "o est" & ChrW(225) & " no .csv de 2027"
    If m_TemAce Then
        Set reg = LinhaDoCatalogo(base, caminho)
        If reg Is Nothing Then
            Verificar False, "05t linha do cat" & ChrW(225) & "logo"
        Else
            VerificarIgual Util_Texto(reg("versao_layout")), "2", "05t cat" & ChrW(225) & "logo: versao_layout = 2"
            VerificarIgual Util_Texto(reg("regime")), "RTC_2027", "05u cat" & ChrW(225) & "logo: regime = RTC_2027"
        End If
    End If

    ' vigência em outros formatos
    amb("vigencia") = "2027-04-01"
    caminho = CStr(Rodar("PriceTable_SalvarInstantaneo", "TABELA 2027", "1002", "CIF"))
    Call PriceTable_LerCsv(caminho, meta, regs)
    VerificarIgual meta("data_vigencia"), "2027-04-01", "05v vig" & ChrW(234) & "ncia em texto yyyy-mm-dd"
    amb("vigencia") = CDbl(DateSerial(2027, 7, 1))
    caminho = CStr(Rodar("PriceTable_SalvarInstantaneo", "TABELA 2027", "1002", "CIF"))
    Call PriceTable_LerCsv(caminho, meta, regs)
    VerificarIgual meta("data_vigencia"), "2027-07-01", "05w vig" & ChrW(234) & "ncia como serial do Excel"
    amb("vigencia") = "isto nao e data"
    amb("municipio") = ""
    caminho = CStr(Rodar("PriceTable_SalvarInstantaneo", "TABELA 2027", "1002", "CIF"))
    Call PriceTable_LerCsv(caminho, meta, regs)
    VerificarIgual meta("data_vigencia"), "", "05x vig" & ChrW(234) & "ncia inv" & ChrW(225) & "lida fica vazia, sem erro"
    VerificarIgual meta("municipio_ibge"), "", "05y munic" & ChrW(237) & "pio vazio (maior al" & ChrW(237) & "quota da UF)"
    amb("vigencia") = Empty
    caminho = CStr(Rodar("PriceTable_SalvarInstantaneo", "TABELA 2027", "1002", "CIF"))
    Call PriceTable_LerCsv(caminho, meta, regs)
    VerificarIgual meta("data_vigencia"), "", "05z vig" & ChrW(234) & "ncia vazia fica vazia"

    ' regime LEGADO_PIS_COFINS: layout 1
    amb("regime") = "LEGADO_PIS_COFINS"
    Set tabela = ConstruirTabela("tmp_cf_legado", 1, "fixture")
    PriceTable_PersistenciaAmbienteTeste amb, tabela
    caminho = CStr(Rodar("PriceTable_SalvarInstantaneo", "TABELA LEGADO", "1002", "CIF"))
    Call PriceTable_LerCsv(caminho, meta, regs)
    VerificarIgual meta("versao"), "1", "05aa LEGADO_PIS_COFINS: layout da vers" & ChrW(227) & "o 1"
    VerificarIgual meta("regime"), "LEGADO_PIS_COFINS", "05ab o regime " & ChrW(233) & " gravado como veio"

    ' 2027 sem as colunas do schema (sem override): 1102
    amb.Remove "colunas2027"
    amb("regime") = "RTC_2027"
    Set tabela = ConstruirTabela("tmp_cf_2027b", 2, "fixture")
    PriceTable_PersistenciaAmbienteTeste amb, tabela
    ' Sem o gancho das colunas, o adapter chama Col_CBSIBS, Col_PrecoNFCaixa e Col_PrecoNFUnitario por
    ' Application.Run: no arquivo de 2026 elas nao existem (1102); no de 2027 existem e o salvamento funciona.
    If Schema2027Existe() Then
        VerificarIgual ErroDe("PriceTable_SalvarInstantaneo", "T", "1002", "CIF"), 0, "05ac arquivo de 2027 (schema presente): salva sem erro"
    Else
        VerificarIgual ErroDe("PriceTable_SalvarInstantaneo", "T", "1002", "CIF"), vbObjectError + 1102, "05ac regime 2027 sem as colunas do schema de 2027: 1102"
    End If
    PriceTable_PersistenciaAmbienteTeste Nothing
End Sub

' ==============================================================================
' Teste 06: catálogo indisponível (Critério 7, RF-07 e RF-08)
' ==============================================================================
Private Sub Test_06_CatalogoIndisponivel()
    Dim pasta As String, pastaCsv As String, base As String
    Dim amb As Object
    Dim tabela As Object
    Dim caminho As String
    Dim t0 As Double, dur As Double
    Dim m As Variant
    Dim antes As String

    If Not m_TemAdo Then Pular "06 catalogo indisponivel", "ADODB.Stream indispon" & ChrW(237) & "vel (s" & ChrW(243) & " Windows).": Exit Sub
    If Not m_PodeCriarAbas Then Pular "06 catalogo indisponivel", "estrutura do arquivo protegida.": Exit Sub

    pasta = m_Pasta & m_Sep & "1002 - TABELA PENDENTE"
    pastaCsv = pasta & m_Sep & CSV_PASTA
    MkDir pasta
    base = CaminhoTemp("base_renomeada.xlsx")                         ' ainda não existe: indisponível
    Set amb = NovoAmbiente(pasta, "1002 - PR - TABELA PENDENTE - REV1.xlsm", base)
    Set tabela = ConstruirTabela("tmp_cf_pendente", 1, "fixture")
    PriceTable_PersistenciaAmbienteTeste amb, tabela
    antes = EstadoExcel()

    t0 = Timer
    caminho = CStr(Rodar("PriceTable_SalvarInstantaneo", "TABELA PENDENTE", "1002", "CIF"))
    dur = Decorrido(t0)
    TstLog " [PERF] salvar com o cat" & ChrW(225) & "logo indispon" & ChrW(237) & "vel (3 tentativas): " & Format$(dur, "0.00") & " s"
    Verificar ArquivoExisteT(caminho), "06a o .csv foi gravado mesmo sem o cat" & ChrW(225) & "logo"
    VerificarIgual Left$(caminho, Len(pastaCsv) + 1), pastaCsv & m_Sep, "06b o caminho foi devolvido normalmente, sem erro"
    VerificarIgual PriceTable_PersistenciaTentativas(), 3, "06c tr" & ChrW(234) & "s tentativas antes de desistir (RF-07)"
    Verificar dur >= 1#, "06d esperas entre as tentativas (Application.Wait de 1 s, duas vezes; pelo menos 1 s no total)"
    Verificar dur < 10#, "06e e n" & ChrW(227) & "o mais do que o necess" & ChrW(225) & "rio"
    VerificarIgual PriceTable_PersistenciaMensagem(), MsgRf07(), "06f o aviso do RF-07, com o texto da spec"
    VerificarIgual EstadoExcel(), antes, "06g estado do Excel restaurado"
    Verificar Not ArquivoExisteT(base), "06h a base n" & ChrW(227) & "o foi criada pelo salvamento (nunca cria a base)"

    ' a base volta: a próxima listagem registra o pendente, sem duplicar
    If Not m_TemAce Then Pular "06 sincronizacao", "provedor ACE indispon" & ChrW(237) & "vel.": Exit Sub
    Catalogo_CriarBase base
    VerificarIgual ContarLinhas(base), 0, "06i base restaurada, ainda vazia"
    m = Rodar("PriceTable_ListarPrecificacoes")
    VerificarIgual ContarLinhas(base), 1, "06j a listagem registrou o arquivo pendente (RF-08)"
    If IsArray(m) Then
        VerificarIgual UBound(m, 1), 1, "06k a listagem traz o arquivo"
        VerificarIgual m(1, 1), caminho, "06l caminho completo"
    Else
        Verificar False, "06k a listagem traz o arquivo"
    End If
    m = Rodar("PriceTable_ListarPrecificacoes")
    VerificarIgual ContarLinhas(base), 1, "06m segunda listagem: sem duplicar"
    VerificarIgual Rodar("PriceTable_SincronizarCatalogo"), 0, "06n sincronizar de novo n" & ChrW(227) & "o inclui nada"
    PriceTable_PersistenciaAmbienteTeste Nothing
End Sub

' ==============================================================================
' Teste 07: listagem (Critério 8, RF-09 e RF-10)
' ==============================================================================
Private Sub Test_07_Listagem()
    Dim pasta As String, pastaCsv As String, base As String, baseFora As String
    Dim amb As Object
    Dim cA As String, cB As String, cC As String
    Dim meta As Object
    Dim conn As Object
    Dim m As Variant
    Dim apagado As String
    Dim antes As String

    If Not m_TemAdo Then Pular "07 listagem", "ADODB.Stream indispon" & ChrW(237) & "vel (s" & ChrW(243) & " Windows).": Exit Sub

    pasta = m_Pasta & m_Sep & "1002 - TABELA LISTA"
    pastaCsv = pasta & m_Sep & CSV_PASTA
    MkDir pasta
    PriceTable_GarantirPasta pastaCsv
    base = CaminhoTemp("base_lista.xlsx")
    baseFora = CaminhoTemp("base_fora_do_ar.xlsx")
    Set amb = NovoAmbiente(pasta, "1002 - PR - TABELA LISTA - REV1.xlsm", baseFora)
    PriceTable_PersistenciaAmbienteTeste amb
    antes = EstadoExcel()

    ' sem arquivos: Empty
    VerificarVazio Rodar("PriceTable_ListarPrecificacoes"), "07a pasta .csv vazia: Empty"
    PriceTable_PersistenciaAmbienteTeste NovoAmbiente(m_Pasta & m_Sep & "sem_csv", "x.xlsm", baseFora)
    VerificarVazio Rodar("PriceTable_ListarPrecificacoes"), "07b sem pasta .csv: Empty, sem erro"
    PriceTable_PersistenciaAmbienteTeste amb

    ' três válidos (dois da REV1 e um da REV2), um lixo.csv e um registro cujo arquivo foi apagado
    cA = GravarCsvValido(pastaCsv, "TABELA LISTA", "1002", Momento(2026, 11, 25, 14, 32, 7), "REV1", "1002 - PR - TABELA LISTA - REV1.xlsm", "CIF", 0)
    cB = GravarCsvValido(pastaCsv, "TABELA LISTA", "1002", Momento(2026, 11, 25, 16, 0, 0), "REV1", "1002 - PR - TABELA LISTA - REV1.xlsm", "CIF", 0)
    cC = GravarCsvValido(pastaCsv, "TABELA LISTA", "1002", Momento(2026, 11, 26, 9, 0, 0), "REV2", "1002 - PR - TABELA LISTA - REV2.xlsm", "CIF", 0)
    PriceTable_GravarTextoUtf8 pastaCsv & m_Sep & "lixo.csv", "isto nao e um instantaneo"

    If m_TemAce Then
        Catalogo_CriarBase base
        apagado = pastaCsv & m_Sep & "TABELA LISTA_1002_2026-11-27_100000.csv"            ' nunca existiu em disco
        Set meta = MetaSintetica("1")
        meta("nome_tabela") = "TABELA LISTA"
        meta("salvo_em") = "2026-11-27 10:00:00"
        meta("registros") = "2"
        meta("checksum_preco_final_caixa") = "225.5"
        Set conn = Ado_AbrirConexaoExcelEscrita(base)
        Catalogo_Inserir conn, meta, pasta, pastaCsv, apagado
        Ado_FecharConexao conn
        amb("base") = base
        PriceTable_PersistenciaAmbienteTeste amb
        VerificarIgual ContarLinhas(base), 1, "07d o cat" & ChrW(225) & "logo come" & ChrW(231) & "a s" & ChrW(243) & " com o registro do arquivo apagado"

        m = Rodar("PriceTable_ListarPrecificacoes")
        ConferirListaDeTres m, cA, cB, cC, "07e (cat" & ChrW(225) & "logo)"
        VerificarIgual ContarLinhas(base), 4, "07f a sincroniza" & ChrW(231) & ChrW(227) & "o registrou os 3 v" & ChrW(225) & "lidos; o registro do arquivo apagado continua l" & ChrW(225)
        VerificarIgual EstadoExcel(), antes, "07g estado do Excel restaurado"

        m = Rodar("PriceTable_ListarPrecificacoes")
        ConferirListaDeTres m, cA, cB, cC, "07h (segunda chamada)"
        VerificarIgual ContarLinhas(base), 4, "07i segunda chamada: sem duplicar"
    Else
        Pular "07 listagem pelo cat" & ChrW(225) & "logo", "provedor ACE indispon" & ChrW(237) & "vel."
    End If

    ' catálogo indisponível: os mesmos três, pela varredura da pasta
    amb("base") = baseFora
    PriceTable_PersistenciaAmbienteTeste amb
    m = Rodar("PriceTable_ListarPrecificacoes")
    ConferirListaDeTres m, cA, cB, cC, "07j (cat" & ChrW(225) & "logo indispon" & ChrW(237) & "vel: varredura da pasta)"
    VerificarIgual EstadoExcel(), antes, "07k estado do Excel restaurado"
    PriceTable_PersistenciaAmbienteTeste Nothing
End Sub

' Confere a matriz do Critério 8: exatamente os três válidos, do mais novo para o mais antigo.
Private Sub ConferirListaDeTres(ByVal m As Variant, ByVal cA As String, ByVal cB As String, ByVal cC As String, ByVal rotulo As String)
    If Not IsArray(m) Then
        Verificar False, rotulo & " a listagem devolve uma matriz"
        Exit Sub
    End If
    VerificarIgual UBound(m, 1) - LBound(m, 1) + 1, 3, rotulo & " exatamente os tr" & ChrW(234) & "s v" & ChrW(225) & "lidos"
    VerificarIgual UBound(m, 2) - LBound(m, 2) + 1, 5, rotulo & " cinco colunas"
    If UBound(m, 1) < 3 Then Exit Sub
    VerificarIgual m(1, 1), cC, rotulo & " 1" & ChrW(186) & ": a REV2, a mais recente"
    VerificarIgual m(2, 1), cB, rotulo & " 2" & ChrW(186) & ": REV1 das 16:00"
    VerificarIgual m(3, 1), cA, rotulo & " 3" & ChrW(186) & ": REV1 das 14:32:07"
    VerificarIgual m(1, 2), "TABELA LISTA", rotulo & " nome da tabela"
    VerificarIgual m(1, 3), "1002", rotulo & " n" & ChrW(250) & "mero"
    VerificarMomento m(1, 4), Momento(2026, 11, 26, 9, 0, 0), rotulo & " data e hora (Date)"
    VerificarMomento m(3, 4), Momento(2026, 11, 25, 14, 32, 7), rotulo & " data e hora do mais antigo"
    VerificarIgual m(1, 5), "REV2", rotulo & " revis" & ChrW(227) & "o do que a REV2 salvou"
    VerificarIgual m(2, 5), "REV1", rotulo & " revis" & ChrW(227) & "o do 2" & ChrW(186)
    VerificarIgual m(3, 5), "REV1", rotulo & " revis" & ChrW(227) & "o do 3" & ChrW(186)
End Sub

' ==============================================================================
' Teste 08: recuperação da identificação (Critério 12, RF-12)
' ==============================================================================
Private Sub Test_08_Recuperacao()
    Dim pasta As String, pastaCsv As String
    Dim amb As Object
    Dim c2 As String
    Dim r As Variant
    Dim i As Long
    Dim t0 As Double, dur As Double

    If Not m_TemAdo Then Pular "08 recuperacao", "ADODB.Stream indispon" & ChrW(237) & "vel (s" & ChrW(243) & " Windows).": Exit Sub

    pasta = m_Pasta & m_Sep & "recupera"
    pastaCsv = pasta & m_Sep & CSV_PASTA
    MkDir pasta
    Set amb = NovoAmbiente(pasta, "Exemplo01.xlsm", CaminhoTemp("fora_do_ar.xlsx"))      ' base indisponível: não deve importar
    PriceTable_PersistenciaAmbienteTeste amb

    VerificarVazio Rodar("PriceTable_RecuperarIdentificacao"), "08a sem pasta .csv: Empty, sem erro"
    PriceTable_GarantirPasta pastaCsv
    VerificarVazio Rodar("PriceTable_RecuperarIdentificacao"), "08b pasta .csv vazia: Empty"

    Call GravarCsvValido(pastaCsv, "TABELA ANTIGA", "1002", Momento(2026, 11, 20, 10, 0, 0), "REV1", "Exemplo01.xlsm", "CIF", 0)
    c2 = GravarCsvValido(pastaCsv, "TABELA NOVA", "1002", Momento(2026, 11, 22, 9, 0, 0), "REV1", "Exemplo01.xlsm", "FOB", 0)
    Call GravarCsvValido(pastaCsv, "TABELA DO OUTRO", "1003", Momento(2026, 11, 25, 8, 0, 0), "REV1", "Exemplo02.xlsm", "CIF", 0)

    r = Rodar("PriceTable_RecuperarIdentificacao")
    If IsArray(r) Then
        VerificarIgual UBound(r) - LBound(r) + 1, 5, "08c Array de 5 posi" & ChrW(231) & ChrW(245) & "es"
        VerificarIgual r(0), "TABELA NOVA", "08d Exemplo01 recupera o .csv mais recente dele, mesmo com um mais novo do Exemplo02 (Crit" & ChrW(233) & "rio 12)"
        VerificarIgual r(1), "1002", "08e n" & ChrW(250) & "mero"
        VerificarIgual r(2), c2, "08f caminho do .csv"
        VerificarIgual r(3), "FOB", "08g tipo de frete"
        VerificarAprox r(4), 0, "08h cota" & ChrW(231) & ChrW(227) & "o 0 quando o arquivo n" & ChrW(227) & "o tem o metadado"
    Else
        Verificar False, "08c identifica" & ChrW(231) & ChrW(227) & "o recuperada"
    End If

    amb("demonstrativo") = "Exemplo02.xlsm"
    r = Rodar("PriceTable_RecuperarIdentificacao")
    If IsArray(r) Then VerificarIgual r(0), "TABELA DO OUTRO", "08i Exemplo02 recupera o dele" Else Verificar False, "08i Exemplo02 recuperado"
    amb("demonstrativo") = "Exemplo03.xlsm"
    VerificarVazio Rodar("PriceTable_RecuperarIdentificacao"), "08j demonstrativo sem .csv: Empty"

    ' nunca grava: a pasta continua com os mesmos 3 arquivos
    VerificarIgual ContarArquivos(pastaCsv, "*.csv"), 3, "08k a recupera" & ChrW(231) & ChrW(227) & "o n" & ChrW(227) & "o grava nada"

    ' Critério 12: 200 arquivos, menos de 0,5 s
    pasta = m_Pasta & m_Sep & "recupera200"
    pastaCsv = pasta & m_Sep & CSV_PASTA
    MkDir pasta
    PriceTable_GarantirPasta pastaCsv
    For i = 1 To 200
        If i <= 100 Then
            Call GravarCsvValido(pastaCsv, "TABELA B", "1003", Momento(2026, 12, 1, 8, 0, 0) + TimeSerial(0, 0, i), "REV1", "Exemplo02.xlsm", "CIF", 0)
        Else
            Call GravarCsvValido(pastaCsv, "TABELA A", "1002", Momento(2026, 11, 1, 8, 0, 0) + TimeSerial(0, 0, i), "REV1", "Exemplo01.xlsm", "CIF", 0)
        End If
    Next i
    amb("pasta") = pasta
    amb("demonstrativo") = "Exemplo01.xlsm"
    PriceTable_PersistenciaAmbienteTeste amb
    ' 1ª chamada: primeira leitura dos arquivos recém-gravados (o Windows, e em
    ' geral o antivírus, examinam cada arquivo na primeira abertura). Só informa.
    t0 = Timer
    r = Rodar("PriceTable_RecuperarIdentificacao")
    dur = Decorrido(t0)
    TstLog " [PERF] recuperar a identifica" & ChrW(231) & ChrW(227) & "o com 200 arquivos (100 mais novos de outro demonstrativo), 1" & ChrW(170) & " leitura dos arquivos rec" & ChrW(233) & "m-gravados: " & Format$(dur, "0.000") & " s"
    If IsArray(r) Then VerificarIgual r(0), "TABELA A", "08m com 200 arquivos acha o do Exemplo01" Else Verificar False, "08m com 200 arquivos acha o do Exemplo01"

    ' 2ª chamada: arquivos já lidos uma vez, como na abertura real do
    ' demonstrativo (os .csv foram gravados bem antes). Vale para o Critério 12.
    t0 = Timer
    r = Rodar("PriceTable_RecuperarIdentificacao")
    dur = Decorrido(t0)
    TstLog " [PERF] recuperar a identifica" & ChrW(231) & ChrW(227) & "o com 200 arquivos, 2" & ChrW(170) & " chamada (arquivos j" & ChrW(225) & " lidos): " & Format$(dur, "0.000") & " s"
    If IsArray(r) Then VerificarIgual r(0), "TABELA A", "08o a 2" & ChrW(170) & " chamada devolve o mesmo" Else Verificar False, "08o a 2" & ChrW(170) & " chamada devolve o mesmo"
    Verificar dur < 0.5, "08n menos de 0,5 s com 200 arquivos j" & ChrW(225) & " lidos uma vez (Crit" & ChrW(233) & "rio 12)"
    PriceTable_PersistenciaAmbienteTeste Nothing
End Sub

' ==============================================================================
' Teste 09: macros Setup_* e sincronização (RF-08)
' ==============================================================================
Private Sub Test_09_Setup()
    Dim pasta As String, pastaCsv As String, base As String
    Dim amb As Object
    Dim n As Variant
    Dim tam1 As Long
    Dim colunas As Variant

    If Not m_TemAdo Then Pular "09 setup", "ADODB.Stream indispon" & ChrW(237) & "vel (s" & ChrW(243) & " Windows).": Exit Sub

    pasta = m_Pasta & m_Sep & "1002 - TABELA SETUP"
    pastaCsv = pasta & m_Sep & CSV_PASTA
    MkDir pasta
    PriceTable_GarantirPasta pastaCsv
    Call GravarCsvValido(pastaCsv, "TABELA SETUP", "1002", Momento(2026, 11, 25, 14, 32, 7), "REV1", "1002 - PR - TABELA SETUP - REV1.xlsm", "CIF", 0)
    base = CaminhoTemp("setup_base.xlsx")
    Set amb = NovoAmbiente(pasta, "1002 - PR - TABELA SETUP - REV1.xlsm", base)
    PriceTable_PersistenciaAmbienteTeste amb

    ' base ausente: sincronizar nunca dispara erro
    VerificarIgual Rodar("PriceTable_SincronizarCatalogo"), 0, "09a base ausente: 0 registros, sem erro"
    RodarSub "Setup_SincronizarCatalogoPrecificacoes"
    Verificar InStr(1, PriceTable_PersistenciaMensagem(), "N" & ChrW(227) & "o foi poss" & ChrW(237) & "vel sincronizar", vbTextCompare) > 0, "09b a macro de implanta" & ChrW(231) & ChrW(227) & "o mostra o motivo da falha"
    Verificar Not ArquivoExisteT(base), "09c sincronizar n" & ChrW(227) & "o cria a base"

    If Not m_TemAce Then Pular "09 criar base e sincronizar", "provedor ACE indispon" & ChrW(237) & "vel.": Exit Sub

    ' Setup_CriarBaseTabelasPrecos
    RodarSub "Setup_CriarBaseTabelasPrecos"
    Verificar ArquivoExisteT(base), "09d a macro criou a base"
    Verificar InStr(1, PriceTable_PersistenciaMensagem(), "criada", vbTextCompare) > 0, "09e mensagem de base criada"
    Verificar TemAba(base, CAT_ABA), "09f aba Precificacoes_Salvas"
    colunas = ColunasDaAba(base, CAT_ABA)
    VerificarIgual Join(colunas, ","), Join(Catalogo_Colunas(), ","), "09g as 21 colunas, na ordem do Output Contract 02"
    VerificarIgual ContarLinhas(base), 0, "09h base nova vazia"
    tam1 = FileLen(base)
    RodarSub "Setup_CriarBaseTabelasPrecos"
    Verificar InStr(1, PriceTable_PersistenciaMensagem(), "j" & ChrW(225) & " existe", vbTextCompare) > 0, "09i base existente: avisa e n" & ChrW(227) & "o altera"
    VerificarIgual FileLen(base), tam1, "09j o arquivo n" & ChrW(227) & "o mudou"

    amb("base") = m_Pasta & m_Sep & "pasta_que_nao_existe" & m_Sep & "base.xlsx"
    RodarSub "Setup_CriarBaseTabelasPrecos"
    Verificar InStr(1, PriceTable_PersistenciaMensagem(), "N" & ChrW(227) & "o foi poss" & ChrW(237) & "vel criar", vbTextCompare) > 0, "09k pasta inexistente: mensagem de falha, sem erro"
    amb("base") = base

    ' Setup_SincronizarCatalogoPrecificacoes
    RodarSub "Setup_SincronizarCatalogoPrecificacoes"
    Verificar InStr(1, PriceTable_PersistenciaMensagem(), "1 registro(s)", vbTextCompare) > 0, "09l a macro informa 1 registro inclu" & ChrW(237) & "do"
    VerificarIgual ContarLinhas(base), 1, "09m o .csv foi registrado"
    RodarSub "Setup_SincronizarCatalogoPrecificacoes"
    Verificar InStr(1, PriceTable_PersistenciaMensagem(), "0 registro(s)", vbTextCompare) > 0, "09n segunda vez: 0 registros"
    VerificarIgual ContarLinhas(base), 1, "09o sem duplicar"
    n = Rodar("PriceTable_SincronizarCatalogo")
    VerificarIgual VarType(n), vbLong, "09p PriceTable_SincronizarCatalogo devolve Long"
    VerificarIgual n, 0, "09q nada a incluir"
    PriceTable_PersistenciaAmbienteTeste Nothing
End Sub

' ==============================================================================
' Teste 10: a CfPcfic real deste arquivo (informativo)
' ==============================================================================
Private Sub Test_10_TabelaReal()
    Dim pasta As String, base As String
    Dim amb As Object
    Dim caminho As String
    Dim meta As Object
    Dim regs As Variant
    Dim n As Long
    Dim esperado As Long
    Dim somaEsperada As Double
    Dim errNum As Long, errDesc As String

    If Not m_TemAdo Then Pular "10 tabela real", "ADODB.Stream indispon" & ChrW(237) & "vel (s" & ChrW(243) & " Windows).": Exit Sub

    pasta = m_Pasta & m_Sep & "1002 - TABELA REAL"
    MkDir pasta
    base = CaminhoTemp("base_real.xlsx")
    If m_TemAce Then Catalogo_CriarBase base
    Set amb = NovoAmbiente(pasta, "1002 - PR - TABELA REAL - REV1.xlsm", base)
    ' Sem tabela sintética e sem o regime forçado: o adapter usa a CfPcfic e o regime reais deste arquivo
    ' (2026: layout 1; 2027: layout 2, com as colunas que o Setup_Preparar2027 criou).
    amb.Remove "regime"
    PriceTable_PersistenciaAmbienteTeste amb

    On Error Resume Next
    caminho = CStr(Rodar("PriceTable_SalvarInstantaneo", "TABELA REAL", "1002", "CIF"))
    errNum = Err.Number: errDesc = Err.Description
    Err.Clear
    On Error GoTo 0

    If errNum <> 0 Then
        TstLog " [WARN] 10 CfPcfic real: o salvamento falhou (" & errNum & "): " & errDesc
        TstLog " [WARN] 10 isso depende do conte" & ChrW(250) & "do deste arquivo (tabela vazia ou colunas diferentes); confira se " & ChrW(233) & " esperado."
        PriceTable_PersistenciaAmbienteTeste Nothing
        Exit Sub
    End If

    n = PriceTable_LerCsv(caminho, meta, regs)
    ContarCodigosReais esperado, somaEsperada
    TstLog " [INFO] 10 CfPcfic real: " & n & " registro(s) salvos | regime """ & CStr(meta("regime")) & """ | #versao " & CStr(meta("versao"))
    VerificarIgual n, esperado, "10a a quantidade de registros = linhas da CfPcfic com C" & ChrW(243) & "digo"
    VerificarAprox Val(meta("checksum_preco_final_caixa")), Round(somaEsperada, 2), "10b o checksum = soma dos pre" & ChrW(231) & "os finais por caixa da CfPcfic"
    PriceTable_PersistenciaAmbienteTeste Nothing
End Sub

' ==============================================================================
' Teste 11: desempenho (Critério 10)
' ==============================================================================
Private Sub Test_11_Desempenho()
    Dim pasta As String, pastaCsv As String, base As String
    Dim amb As Object
    Dim tabela As Object
    Dim caminho As String
    Dim t0 As Double, dur As Double
    Dim meta As Object
    Dim regs As Variant
    Dim i As Long
    Dim m As Variant
    Dim n As Long

    If Not m_TemAdo Then Pular "11 desempenho", "ADODB.Stream indispon" & ChrW(237) & "vel (s" & ChrW(243) & " Windows).": Exit Sub

    ' 2.000 linhas na CfPcfic
    If m_PodeCriarAbas Then
        pasta = m_Pasta & m_Sep & "1002 - TABELA PERF"
        MkDir pasta
        base = CaminhoTemp("base_perf.xlsx")
        If m_TemAce Then
            Catalogo_CriarBase base
        Else
            base = CaminhoTemp("sem_ace.xlsx")
        End If
        Set amb = NovoAmbiente(pasta, "1002 - PR - TABELA PERF - REV1.xlsm", base)
        Set tabela = ConstruirTabela("tmp_cf_grande", 1, "grande", vbNullString, 2000)
        PriceTable_PersistenciaAmbienteTeste amb, tabela

        t0 = Timer
        caminho = CStr(Rodar("PriceTable_SalvarInstantaneo", "TABELA PERF", "1002", "CIF"))
        dur = Decorrido(t0)
        TstLog " [PERF] salvar 2.000 linhas (.csv e cat" & ChrW(225) & "logo): " & Format$(dur, "0.000") & " s"
        Verificar dur < 2.5, "11a salvar 2.000 linhas em menos de 2,5 s (1,0 s do .csv mais 1,5 s do cat" & ChrW(225) & "logo; Crit" & ChrW(233) & "rio 10)"
        n = PriceTable_LerCsv(caminho, meta, regs)
        VerificarIgual n, 2000, "11b o .csv tem as 2.000 linhas"
        PriceTable_PersistenciaAmbienteTeste Nothing
    Else
        Pular "11 salvar 2.000 linhas", "estrutura do arquivo protegida."
    End If

    ' 200 precificações salvas
    pasta = m_Pasta & m_Sep & "1002 - TABELA PERF2"
    pastaCsv = pasta & m_Sep & CSV_PASTA
    MkDir pasta
    PriceTable_GarantirPasta pastaCsv
    For i = 1 To 200
        Call GravarCsvValido(pastaCsv, "TABELA PERF2", "1002", Momento(2026, 11, 1, 8, 0, 0) + TimeSerial(0, 0, i), "REV1", "1002 - PR - TABELA PERF2 - REV1.xlsm", "CIF", 0)
    Next i
    If m_TemAce Then
        base = CaminhoTemp("base_perf2.xlsx")
        Catalogo_CriarBase base
        Set amb = NovoAmbiente(pasta, "1002 - PR - TABELA PERF2 - REV1.xlsm", base)
        PriceTable_PersistenciaAmbienteTeste amb
        t0 = Timer
        m = Rodar("PriceTable_ListarPrecificacoes")
        dur = Decorrido(t0)
        TstLog " [PERF] primeira listagem (registra 200 pendentes): " & Format$(dur, "0.000") & " s"
        VerificarIgual ContarLinhas(base), 200, "11c os 200 foram registrados na primeira listagem"
        t0 = Timer
        m = Rodar("PriceTable_ListarPrecificacoes")
        dur = Decorrido(t0)
        TstLog " [PERF] listar 200 precifica" & ChrW(231) & ChrW(245) & "es (cat" & ChrW(225) & "logo): " & Format$(dur, "0.000") & " s"
        If IsArray(m) Then VerificarIgual UBound(m, 1), 200, "11d 200 linhas na matriz" Else Verificar False, "11d 200 linhas na matriz"
        Verificar dur < 1#, "11e listar 200 precifica" & ChrW(231) & ChrW(245) & "es em menos de 1,0 s (Crit" & ChrW(233) & "rio 10)"
    Else
        Pular "11 listar 200 pelo cat" & ChrW(225) & "logo", "provedor ACE indispon" & ChrW(237) & "vel."
        Set amb = NovoAmbiente(pasta, "1002 - PR - TABELA PERF2 - REV1.xlsm", CaminhoTemp("sem_ace.xlsx"))
        PriceTable_PersistenciaAmbienteTeste amb
    End If

    amb("base") = CaminhoTemp("fora_do_ar_perf.xlsx")
    PriceTable_PersistenciaAmbienteTeste amb
    t0 = Timer
    m = Rodar("PriceTable_ListarPrecificacoes")
    dur = Decorrido(t0)
    TstLog " [PERF] listar 200 precifica" & ChrW(231) & ChrW(245) & "es (s" & ChrW(243) & " pela varredura da pasta): " & Format$(dur, "0.000") & " s"
    If IsArray(m) Then VerificarIgual UBound(m, 1), 200, "11f varredura: 200 linhas" Else Verificar False, "11f varredura: 200 linhas"
    PriceTable_PersistenciaAmbienteTeste Nothing
End Sub

' ==============================================================================
' Fixtures sintéticos
' ==============================================================================
Private Function T_Parana() As String
    T_Parana = "Paran" & ChrW(225)
End Function

Private Function T_SaoPaulo() As String
    T_SaoPaulo = "S" & ChrW(227) & "o Paulo"
End Function

Private Function Nome2027Sem1() As String
    Nome2027Sem1 = "Pre" & ChrW(231) & "o NF Caixa"
End Function

Private Function Nome2027Sem2() As String
    Nome2027Sem2 = "Pre" & ChrW(231) & "o NF Unit" & ChrW(225) & "rio"
End Function

' True se este arquivo e o de 2027 (as funcoes de schema de 2027 existem).
Private Function Schema2027Existe() As Boolean
    Dim v As Variant

    On Error Resume Next
    v = Application.Run("'" & Replace(ThisWorkbook.Name, "'", "''") & "'!Col_CBSIBS")
    Schema2027Existe = (Err.Number = 0)
    Err.Clear
    On Error GoTo 0
End Function

Private Function Momento(ByVal ano As Long, ByVal mes As Long, ByVal dia As Long, _
                         ByVal hh As Long, ByVal mi As Long, ByVal ss As Long) As Date
    Momento = DateSerial(ano, mes, dia) + TimeSerial(hh, mi, ss)
End Function

' Texto do aviso do RF-07, como na spec.
Private Function MsgRf07() As String
    MsgRf07 = "A precifica" & ChrW(231) & ChrW(227) & "o foi salva, mas n" & ChrW(227) & "o foi registrada no cat" & ChrW(225) & _
              "logo central. Ela ser" & ChrW(225) & " registrada na pr" & ChrW(243) & "xima sincroniza" & ChrW(231) & ChrW(227) & "o."
End Function

' Redirecionamentos do adapter. Regime, vigência e município vazios, para o
' resultado não depender do que o arquivo de teste tiver (2026 ou 2027).
Private Function NovoAmbiente(ByVal pasta As String, ByVal demonstrativo As String, ByVal base As String) As Object
    Dim d As Object

    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbTextCompare
    d("pasta") = pasta
    d("demonstrativo") = demonstrativo
    d("base") = base
    d("regime") = vbNullString
    d("vigencia") = vbNullString
    d("municipio") = vbNullString
    Set NovoAmbiente = d
End Function

' Metadados do Output Contract 01, sem #registros e checksum.
Private Function MetaSintetica(ByVal versao As String) As Object
    Dim d As Object

    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbTextCompare
    d("versao") = versao
    d("nome_tabela") = "TABELA TESTE"
    d("numero_tabela") = "1002"
    d("tipo_frete") = "CIF"
    d("salvo_em") = "2026-11-25 14:32:07"
    d("usuario") = "icaro"
    d("uf_tabela") = "PR"
    d("estado_tabela") = T_Parana()
    d("demonstrativo") = "1002 - PR - TABELA TESTE - REV1.xlsm"
    d("revisao") = "REV1"
    d("uf_destino") = T_SaoPaulo()
    d("pacote_custos") = "Custo_MM_90D_20261120_0930"
    d("cotacao_dolar") = vbNullString
    d("regime") = vbNullString
    d("data_vigencia") = vbNullString
    Set MetaSintetica = d
End Function

' Grava um .csv válido (2 linhas) na pasta e devolve o caminho completo.
Private Function GravarCsvValido(ByVal pastaCsv As String, ByVal nome As String, ByVal numero As String, _
                                 ByVal quando As Date, ByVal revisao As String, ByVal demonstrativo As String, _
                                 ByVal frete As String, ByVal cotacao As Double) As String
    Dim meta As Object
    Dim m() As Variant
    Dim lin As Variant
    Dim caminhoArq As String

    Set meta = MetaSintetica("1")
    meta("nome_tabela") = nome
    meta("numero_tabela") = numero
    meta("salvo_em") = PriceTable_TextoInvariante(quando)
    meta("revisao") = revisao
    meta("demonstrativo") = demonstrativo
    meta("tipo_frete") = frete
    If cotacao > 0 Then meta("cotacao_dolar") = PriceTable_TextoInvariante(cotacao)

    ReDim m(1 To 2, 1 To 14)
    m(1, 1) = "NC0101": m(1, 2) = "Item 1": m(1, 11) = 112.75
    m(2, 1) = "NC0102": m(2, 2) = "Item 2": m(2, 11) = 112.75
    lin = m

    caminhoArq = pastaCsv & m_Sep & PriceTable_MontarNomeArquivo(nome, numero, quando)
    PriceTable_GravarTextoUtf8 caminhoArq, PriceTable_SerializarCsv(meta, lin, 2)
    GravarCsvValido = caminhoArq
End Function

' Chaves das colunas da CfPcfic sintética, em ordem embaralhada (o adapter acha
' as colunas pelo nome, não pela posição).
Private Function ChavesDaTabela(ByVal layout As Long) As Variant
    If layout = 2 Then
        ChavesDaTabela = Array("descricao", "codigo", "grupo", "qtd", "peso", "barras", "custo", "frete", "acordo", "comissao", _
                               "outros", "icms", "cbsibs", "ipi", "icmsst", "sem1", "sem2", "margem", "pfc", "pfu")
    Else
        ChavesDaTabela = Array("descricao", "codigo", "grupo", "qtd", "peso", "barras", "custo", "frete", "acordo", "comissao", _
                               "outros", "icms", "piscofins", "ipi", "icmsst", "base1", "base2", "margem", "pfc", "pfu")
    End If
End Function

' Nome do cabeçalho de cada chave (os mesmos nomes de mod_PricingSchema).
Private Function NomeDaChave(ByVal chave As String) As String
    Select Case chave
        Case "codigo":    NomeDaChave = Col_Codigo()
        Case "descricao": NomeDaChave = Col_Descricao()
        Case "grupo":     NomeDaChave = Col_Grupo()
        Case "qtd":       NomeDaChave = Col_QtdPadrao()
        Case "peso":      NomeDaChave = Col_PesoKg()
        Case "barras":    NomeDaChave = Col_CodigoBarras()
        Case "custo":     NomeDaChave = Col_Custo()
        Case "frete":     NomeDaChave = Col_Frete()
        Case "acordo":    NomeDaChave = Col_Acordo()
        Case "comissao":  NomeDaChave = Col_Comissao()
        Case "outros":    NomeDaChave = Col_Outros()
        Case "icms":      NomeDaChave = Col_ICMS()
        Case "piscofins": NomeDaChave = Col_PisCofins()
        Case "ipi":       NomeDaChave = Col_IPI()
        Case "icmsst":    NomeDaChave = Col_ICMSST()
        Case "base1":     NomeDaChave = Col_PrecoBaseCaixa()
        Case "base2":     NomeDaChave = Col_PrecoBaseUnitario()
        Case "margem":    NomeDaChave = Col_MargemBruta()
        Case "pfc":       NomeDaChave = Col_PrecoFinalCaixa()
        Case "pfu":       NomeDaChave = Col_PrecoFinalUnitario()
        Case "cbsibs":    NomeDaChave = "CBS/IBS"
        Case "sem1":      NomeDaChave = Nome2027Sem1()
        Case "sem2":      NomeDaChave = Nome2027Sem2()
    End Select
End Function

' Valores de uma linha da CfPcfic sintética (chave -> valor). Colunas de custo,
' frete, acordo, comissão, outros e margem levam valores-sentinela, que nunca
' podem aparecer no .csv (Critério 6).
Private Function LinhaSintetica(ByVal modo As String, ByVal i As Long) As Object
    Dim d As Object

    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbTextCompare
    d("custo") = 777.77
    d("frete") = 0.0123
    d("acordo") = 0.0456
    d("comissao") = 0.0789
    d("outros") = 0.0321
    d("margem") = 0.3456
    d("icms") = 0.12
    d("piscofins") = 0.0925

    Select Case modo
        Case "grande"
            d("codigo") = "NC" & Format$(i, "00000")
            d("descricao") = "Item sint" & ChrW(233) & "tico " & CStr(i)
            d("grupo") = "Grupo " & CStr(i Mod 10)
            d("qtd") = 12#
            d("peso") = 1.5
            d("barras") = "0789" & Format$(i, "000000000")
            d("ipi") = 0.05
            d("icmsst") = 0#
            d("base1") = 100# + i / 100#
            d("base2") = 10#
            d("pfc") = 112.754 + i / 1000#
            d("pfu") = 9.4
            d("cbsibs") = 0.087921
            d("sem1") = 1316.23
            d("sem2") = 109.69
        Case "vazia"
            d("descricao") = "SEM CODIGO " & CStr(i)
            d("pfc") = 999.99
        Case Else
            Select Case i
                Case 1
                    d("codigo") = "NC0101": d("descricao") = "Detergente 500 ml": d("grupo") = "Limpeza"
                    d("qtd") = 12#: d("peso") = 6.2: d("barras") = "07891234567895"
                    d("ipi") = 0.05: d("icmsst") = 0#: d("base1") = 98.4: d("base2") = 8.2
                    d("pfc") = 112.754: d("pfu") = 9.4
                    d("cbsibs") = 0.087921: d("sem1") = 1316.23: d("sem2") = 109.69
                Case 2
                    d("codigo") = "NC0102": d("descricao") = "Detergente 1 L": d("grupo") = "Limpeza"
                    d("qtd") = 6#: d("peso") = 6.3: d("barras") = "07891234567896"
                    d("ipi") = 0.05: d("icmsst") = 0#: d("base1") = 98.4: d("base2") = 16.4
                    d("pfc") = 112.75: d("pfu") = 18.786
                    d("cbsibs") = 0.087921: d("sem1") = 1316.23: d("sem2") = 219.38
                Case 3
                    d("descricao") = "LINHA SEM CODIGO": d("pfc") = 999.99: d("pfu") = 99.99     ' ignorada
                Case Else
                    d("codigo") = "NC0103": d("descricao") = "Sabao " & Chr$(34) & "Especial" & Chr$(34) & "; extra"
                    d("ipi") = "n/d": d("icmsst") = 0#
                    d("pfu") = "texto"                                                          ' não numérico: vira vazio
            End Select
    End Select
    Set LinhaSintetica = d
End Function

' ==============================================================================
' Tabelas sintéticas (abas tmp_test_s011_n, apagadas no fim)
' ==============================================================================

' ListObject com a CfPcfic sintética. modo: "fixture" (3 linhas com código e 1
' sem), "vazia" (2 linhas sem código) ou "grande" (nGrande linhas).
' omitir: nome da coluna a deixar de fora. layout 2 traz CBS/IBS e as colunas
' "Preço NF Caixa" e "Preço NF Unitário", além do IPI (que no layout 2 vai ao .csv).
Private Function ConstruirTabela(ByVal nomeLo As String, ByVal layout As Long, ByVal modo As String, _
                                 Optional ByVal omitir As String = vbNullString, Optional ByVal nGrande As Long = 0) As Object
    Dim ws As Worksheet
    Dim chaves As Variant
    Dim usados() As String
    Dim nCols As Long, nLin As Long
    Dim arr() As Variant
    Dim d As Object
    Dim i As Long, j As Long
    Dim colBarras As Long
    Dim rng As Range
    Dim lo As ListObject

    chaves = ChavesDaTabela(layout)
    ReDim usados(1 To UBound(chaves) - LBound(chaves) + 1)
    For i = LBound(chaves) To UBound(chaves)
        If StrComp(NomeDaChave(CStr(chaves(i))), omitir, vbTextCompare) <> 0 Or Len(omitir) = 0 Then
            nCols = nCols + 1
            usados(nCols) = CStr(chaves(i))
        End If
    Next i

    Select Case modo
        Case "grande": nLin = nGrande
        Case "vazia": nLin = 2
        Case Else: nLin = 4
    End Select

    ReDim arr(1 To nLin + 1, 1 To nCols)
    For j = 1 To nCols
        arr(1, j) = NomeDaChave(usados(j))
        If usados(j) = "barras" Then colBarras = j
    Next j
    For i = 1 To nLin
        Set d = LinhaSintetica(modo, i)
        For j = 1 To nCols
            If d.Exists(usados(j)) Then arr(i + 1, j) = d(usados(j))
        Next j
    Next i

    ModoRapido True
    Set ws = CriarAba()
    Set rng = ws.Range(ws.Cells(1, 1), ws.Cells(nLin + 1, nCols))
    If colBarras > 0 Then ws.Range(ws.Cells(1, colBarras), ws.Cells(nLin + 1, colBarras)).NumberFormat = "@"
    rng.Value2 = arr
    Set lo = ws.ListObjects.Add(xlSrcRange, rng, , xlYes)
    lo.Name = nomeLo
    ModoRapido False
    Set ConstruirTabela = lo
End Function

Private Function CriarAba() As Worksheet
    Dim ws As Worksheet

    m_ContAbas = m_ContAbas + 1
    Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    ws.Name = PREFIXO_ABA & CStr(m_ContAbas)
    Set CriarAba = ws
End Function

' Apaga as abas de teste (as desta execução e as que uma execução interrompida deixou).
Private Sub RemoverAbasDeTeste()
    Dim nomes As New Collection
    Dim ws As Worksheet
    Dim n As Variant

    On Error Resume Next
    For Each ws In ThisWorkbook.Worksheets
        If Left$(ws.Name, Len(PREFIXO_ABA)) = PREFIXO_ABA Then nomes.Add ws.Name
    Next ws
    If nomes.Count > 0 Then
        Application.DisplayAlerts = False
        For Each n In nomes
            ThisWorkbook.Worksheets(CStr(n)).Delete
        Next n
        Application.DisplayAlerts = True
    End If
    Err.Clear
    On Error GoTo 0
End Sub

' Durante a construção das abas, sem tela nem eventos; volta ao estado base.
Private Sub ModoRapido(ByVal ligado As Boolean)
    If ligado Then
        Application.ScreenUpdating = False
        Application.EnableEvents = False
    Else
        Application.ScreenUpdating = m_SU
        Application.EnableEvents = m_EV
    End If
End Sub

' Estado do Excel e aba ativa antes dos testes (as asserções de estado partem daqui).
Private Sub CapturarBase()
    m_SU = Application.ScreenUpdating
    m_EV = Application.EnableEvents
    m_Calc = Application.Calculation
    m_Cursor = Application.Cursor
    Set m_AbaAtiva = ActiveSheet
End Sub

Private Sub RestaurarBase()
    Application.ScreenUpdating = m_SU
    Application.EnableEvents = m_EV
    If Application.Calculation <> m_Calc Then Application.Calculation = m_Calc
    Application.Cursor = m_Cursor
    If Not m_AbaAtiva Is Nothing Then m_AbaAtiva.Activate
End Sub

' Estado do Excel como texto (números, sem depender de CStr de Boolean).
Private Function EstadoExcel() As String
    EstadoExcel = CStr(CLng(Application.ScreenUpdating)) & "|" & CStr(CLng(Application.EnableEvents)) & "|" & _
                  CStr(Application.Calculation) & "|" & CStr(Application.Cursor)
End Function

' ==============================================================================
' Chamadas diretas aos contratos (como a spec-010 faz) e erros
' ==============================================================================
Private Function Rodar(ByVal macro As String, ParamArray args() As Variant) As Variant
    Dim a As Variant

    a = args
    Rodar = RodarArgs(macro, a)
End Function

' Despacho pelo nome do contrato; os erros sobem para quem chamou.
Private Function RodarArgs(ByVal macro As String, ByVal args As Variant) As Variant
    Dim n As Long
    Dim b As Long

    n = UBound(args) - LBound(args) + 1
    b = LBound(args)
    Select Case macro
        Case "PriceTable_SalvarInstantaneo"
            If n = 3 Then
                RodarArgs = PriceTable_SalvarInstantaneo(CStr(args(b)), CStr(args(b + 1)), CStr(args(b + 2)))
            ElseIf n = 4 Then
                RodarArgs = PriceTable_SalvarInstantaneo(CStr(args(b)), CStr(args(b + 1)), CStr(args(b + 2)), CDbl(args(b + 3)))
            Else
                Err.Raise 5, "RodarArgs", "Numero de argumentos nao suportado: " & n
            End If
        Case "PriceTable_ListarPrecificacoes"
            RodarArgs = PriceTable_ListarPrecificacoes()
        Case "PriceTable_RecuperarIdentificacao"
            RodarArgs = PriceTable_RecuperarIdentificacao()
        Case "PriceTable_SincronizarCatalogo"
            RodarArgs = PriceTable_SincronizarCatalogo()
        Case Else
            Err.Raise 5, "RodarArgs", "Contrato nao previsto: " & macro
    End Select
End Function

' Macro Sub (sem retorno), chamada direto como o botão do painel chamaria.
Private Sub RodarSub(ByVal macro As String)
    Select Case macro
        Case "Setup_SincronizarCatalogoPrecificacoes"
            Call Setup_SincronizarCatalogoPrecificacoes
        Case "Setup_CriarBaseTabelasPrecos"
            Call Setup_CriarBaseTabelasPrecos
        Case Else
            Err.Raise 5, "RodarSub", "Macro nao prevista: " & macro
    End Select
End Sub

' Número do erro da chamada (0 = sem erro); a descrição fica em m_UltimaDescricao.
Private Function ErroDe(ByVal macro As String, ParamArray args() As Variant) As Long
    Dim a As Variant

    a = args
    On Error Resume Next
    Call RodarArgs(macro, a)
    ErroDe = Err.Number
    m_UltimaDescricao = Err.Description
    Err.Clear
    On Error GoTo 0
End Function

' ==============================================================================
' Leituras para conferência
' ==============================================================================

' Estado de destino real (AreaCartoes!E9), como o adapter lê.
Private Function UfDestinoReal() As String
    Dim v As Variant

    On Error Resume Next
    v = ThisWorkbook.Worksheets(ABA_PARAMETROS).Range(CELULA_UF).Value2
    On Error GoTo 0
    UfDestinoReal = Trim$(Util_Texto(v))
End Function

Private Function PacoteReal() As String
    On Error Resume Next
    PacoteReal = Trim$(ObterPacoteCustosAtivo())
    On Error GoTo 0
End Function

' Linhas com Código e soma dos Preços Finais por caixa (arredondados) da CfPcfic real.
Private Sub ContarCodigosReais(ByRef outQtd As Long, ByRef outSoma As Double)
    Dim ws As Worksheet
    Dim lo As ListObject
    Dim v As Variant
    Dim cCod As Long, cPfc As Long
    Dim i As Long

    outQtd = 0: outSoma = 0
    On Error Resume Next
    For Each ws In ThisWorkbook.Worksheets
        Set lo = ws.ListObjects(TABELA_PRECIFICACAO)
        If Not lo Is Nothing Then Exit For
    Next ws
    If lo Is Nothing Then Exit Sub
    If lo.DataBodyRange Is Nothing Then Exit Sub
    cCod = lo.ListColumns(Col_Codigo()).Index
    cPfc = lo.ListColumns(Col_PrecoFinalCaixa()).Index
    v = lo.DataBodyRange.Value2
    For i = 1 To UBound(v, 1)
        If Len(Trim$(Util_Texto(v(i, cCod)))) > 0 Then
            outQtd = outQtd + 1
            If VarType(v(i, cPfc)) = vbDouble Then outSoma = outSoma + Round(CDbl(v(i, cPfc)), 2)
        End If
    Next i
    On Error GoTo 0
End Sub

' Texto de um arquivo UTF-8 (sem o BOM).
Private Function LerArquivoTexto(ByVal caminho As String) As String
    Dim stm As Object

    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 2
    stm.Charset = "utf-8"
    stm.Open
    stm.LoadFromFile caminho
    LerArquivoTexto = CStr(stm.ReadText(-1))
    stm.Close
End Function

' Primeira linha que não é metadado (o cabeçalho das colunas).
Private Function LinhaDeCabecalho(ByVal texto As String) As String
    Dim linhas() As String
    Dim i As Long

    linhas = Split(texto, vbCrLf)
    For i = LBound(linhas) To UBound(linhas)
        If Len(linhas(i)) > 0 Then
            If Left$(linhas(i), 1) <> "#" Then
                LinhaDeCabecalho = linhas(i)
                Exit Function
            End If
        End If
    Next i
End Function

' True se nenhuma coluna do cabeçalho é de custo, frete, acordo, comissão, outros ou margem.
Private Function CabecalhoSemColunasSigilosas(ByVal texto As String) As Boolean
    Dim campos() As String
    Dim i As Long
    Dim c As String

    campos = Split(LinhaDeCabecalho(texto), ";")
    If UBound(campos) < 1 Then Exit Function
    For i = LBound(campos) To UBound(campos)
        c = LCase$(campos(i))
        If c Like "custo*" Or c = "frete" Or c Like "acordo*" Or c Like "comiss*" Or c Like "outros*" Or c Like "margem*" Then Exit Function
    Next i
    CabecalhoSemColunasSigilosas = True
End Function

' ==============================================================================
' Auxiliares de base (ADO direto, só para conferir o que o adapter gravou)
' ==============================================================================
Private Function AdoStreamDisponivel() As Boolean
    Dim stm As Object

    On Error Resume Next
    Set stm = CreateObject("ADODB.Stream")
    AdoStreamDisponivel = (Err.Number = 0 And Not stm Is Nothing)
    Err.Clear
    On Error GoTo 0
End Function

Private Function AceDisponivel() As Boolean
    Dim conn As Object
    Dim sonda As String

    sonda = CaminhoTemp("sonda_ace.xlsx")
    On Error Resume Next
    Set conn = Ado_AbrirConexaoExcelEscrita(sonda)
    AceDisponivel = (Err.Number = 0)
    Err.Clear
    Ado_FecharConexao conn
    If ArquivoExisteT(sonda) Then Kill sonda
    Err.Clear
    On Error GoTo 0
End Function

Private Function ContarLinhas(ByVal base As String) As Long
    Dim conn As Object
    Dim regs As Collection
    Dim reg As Object

    Set conn = Ado_AbrirConexaoExcel(base)
    Set regs = Ado_ConsultarRegistros(conn, "SELECT COUNT(*) AS [n] FROM " & Ado_Aba(CAT_ABA))
    Ado_FecharConexao conn
    If regs.Count = 0 Then Exit Function
    Set reg = regs(1)
    ContarLinhas = CLng(reg("n"))
End Function

Private Function LinhaDoCatalogo(ByVal base As String, ByVal caminhoCsv As String) As Object
    Dim conn As Object
    Dim regs As Collection

    Set conn = Ado_AbrirConexaoExcel(base)
    Set regs = Ado_ConsultarRegistros(conn, "SELECT * FROM " & Ado_Aba(CAT_ABA) & " WHERE [caminho_csv] = ?", Array(caminhoCsv))
    Ado_FecharConexao conn
    If regs.Count > 0 Then Set LinhaDoCatalogo = regs(1)
End Function

' Nomes das colunas da aba, na ordem do arquivo.
Private Function ColunasDaAba(ByVal base As String, ByVal aba As String) As Variant
    Dim conn As Object
    Dim rs As Object
    Dim nomes() As String
    Dim i As Long

    Set conn = Ado_AbrirConexaoExcel(base)
    Set rs = conn.Execute("SELECT * FROM " & Ado_Aba(aba))
    ReDim nomes(0 To rs.Fields.Count - 1)
    For i = 0 To rs.Fields.Count - 1
        nomes(i) = rs.Fields(i).Name
    Next i
    rs.Close
    Ado_FecharConexao conn
    ColunasDaAba = nomes
End Function

Private Function TemAba(ByVal base As String, ByVal aba As String) As Boolean
    Dim conn As Object
    Dim a As Variant

    Set conn = Ado_AbrirConexaoExcel(base)
    For Each a In Ado_ListarAbas(conn)
        If StrComp(CStr(a), aba, vbTextCompare) = 0 Then TemAba = True
    Next a
    Ado_FecharConexao conn
End Function

' ==============================================================================
' Pasta temporária, arquivos e tempo
' ==============================================================================
Private Function Decorrido(ByVal t0 As Double) As Double
    Decorrido = Timer - t0
    If Decorrido < 0 Then Decorrido = Decorrido + 86400#
End Function

Private Function PastaBaseTemporaria() As String
    Dim p As String

    p = Environ$("TEMP")
    If Len(p) = 0 Then p = Environ$("TMPDIR")
    If Len(p) = 0 Then p = ThisWorkbook.Path
    If Right$(p, 1) = m_Sep Then p = Left$(p, Len(p) - 1)
    PastaBaseTemporaria = p
End Function

Private Sub CriarPastaDeTeste()
    m_Pasta = PastaBaseTemporaria() & m_Sep & "nc_spec011e_" & Format$(Now, "yyyymmddhhnnss")
    MkDir m_Pasta
End Sub

Private Function CaminhoTemp(ByVal nome As String) As String
    CaminhoTemp = m_Pasta & m_Sep & nome
End Function

Private Function NomeDoArquivo(ByVal caminhoCompleto As String) As String
    Dim p As Long

    p = InStrRev(caminhoCompleto, m_Sep)
    NomeDoArquivo = Mid$(caminhoCompleto, p + 1)
End Function

Private Function ArquivoExisteT(ByVal p As String) As Boolean
    Dim atrib As Long

    On Error Resume Next
    atrib = GetAttr(p)
    If Err.Number = 0 Then ArquivoExisteT = ((atrib And vbDirectory) = 0)
    Err.Clear
End Function

Private Function PastaExisteT(ByVal p As String) As Boolean
    Dim atrib As Long

    On Error Resume Next
    atrib = GetAttr(p)
    If Err.Number = 0 Then PastaExisteT = ((atrib And vbDirectory) <> 0)
    Err.Clear
End Function

' Quantos arquivos da pasta combinam com o padrão.
Private Function ContarArquivos(ByVal pasta As String, ByVal padrao As String) As Long
    Dim nome As String
    Dim n As Long

    On Error Resume Next
    nome = Dir(pasta & m_Sep & padrao)
    Do While Len(nome) > 0
        n = n + 1
        nome = Dir
    Loop
    On Error GoTo 0
    ContarArquivos = n
End Function

' Apaga a pasta e tudo dentro dela (coleta os nomes antes de apagar).
Private Sub ApagarPasta(ByVal pasta As String)
    Dim arquivos As New Collection
    Dim subpastas As New Collection
    Dim nome As String
    Dim item As Variant

    On Error Resume Next
    nome = Dir(pasta & m_Sep & "*", vbNormal Or vbHidden Or vbSystem Or vbDirectory)
    Do While Len(nome) > 0
        If nome <> "." And nome <> ".." Then
            If (GetAttr(pasta & m_Sep & nome) And vbDirectory) = vbDirectory Then
                subpastas.Add pasta & m_Sep & nome
            Else
                arquivos.Add pasta & m_Sep & nome
            End If
        End If
        nome = Dir
    Loop
    For Each item In arquivos
        SetAttr CStr(item), vbNormal
        Kill CStr(item)
    Next item
    For Each item In subpastas
        ApagarPasta CStr(item)
    Next item
    RmDir pasta
    Err.Clear
    On Error GoTo 0
End Sub

Private Sub LimparPastaDeTeste()
    If Len(m_Pasta) = 0 Then Exit Sub
    ApagarPasta m_Pasta
    m_Pasta = vbNullString
End Sub
