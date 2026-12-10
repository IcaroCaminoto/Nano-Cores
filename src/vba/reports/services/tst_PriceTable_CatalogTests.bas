Attribute VB_Name = "tst_PriceTable_CatalogTests"
' ==============================================================================
' Módulo de Testes: tst_PriceTable_CatalogTests              [spec-011]
' Finalidade: Auditoria do lote 2 da spec-011 (Steps 3 e 4), conforme a skill
'             code-spec-validator:
'   - mod_Config: DB_FILE_TABELAS_PRECOS;
'   - mod_AdoExcel: Ado_AbrirConexaoExcelEscrita e Ado_Executar com valor que
'       contém apóstrofo (Safezone do Step 3);
'   - mod_PriceTable_CsvService: texto invariante (PriceTable_TextoInvariante e
'       PriceTable_LerMomentoInvariante);
'   - mod_PriceTable_CatalogRepo: criação da base (21 colunas de texto),
'       inclusão sem duplicar, consulta por pasta, registro dos pendentes
'       (duas execuções: inclui na primeira e nada na segunda), base ausente
'       nunca criada, conexão sempre fechada e desempenho (Critério 10, parte
'       do catálogo).
'   As bases são criadas numa pasta temporária (%TEMP%\nc_spec011c_<data>), por
'   Catalogo_CriarBase, e apagadas no fim. A fixture mock_Cerulean_DB_TabelasPrecos.xlsx
'   (gen_mock_tabelas_precos.py), se encontrada, é copiada para lá e testada
'   também; sem ela, só esse teste aparece como [SKIP].
'   Exige o Excel do Windows com o provedor Microsoft.ACE.OLEDB.12.0; sem ele,
'   tudo o que usa ADO aparece como [SKIP].
' Execução: Editor VBA > Janela Imediata (Ctrl+G) >
'             RunPriceTableCatalogContractTests
'             RunPriceTableCatalogContractTests "C:\caminho\mock_Cerulean_DB_TabelasPrecos.xlsx"
' Encoding: strings funcionais em ASCII; acentos via ChrW (encoding-rules).
' ==============================================================================

Option Explicit

Private Const FIXTURE_CATALOGO As String = "mock_Cerulean_DB_TabelasPrecos.xlsx"
Private Const PASTA_FIXTURE As String = "C:\SINTETICO\1002 - TABELA TESTE\.csv"
Private Const ARQUIVO_FIXTURE_1 As String = "TABELA D'AGUA_1002_2026-11-25_143207.csv"
Private Const LINHAS_FIXTURE As Long = 2

Private m_Total As Long
Private m_Passou As Long
Private m_Falhou As Long

Private m_Sep As String
Private m_Pasta As String            ' pasta temporária da execução
Private m_TemAce As Boolean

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
        TstFalhar vbObjectError + 999, "tst_PriceTable_CatalogTests", _
                  "Uma ou mais assercoes contratuais da SPEC-011 (catalogo) falharam."
    End If
End Sub

Private Sub PularSemAce(ByVal descricao As String)
    TstLog " [SKIP] " & descricao & ": provedor Microsoft.ACE.OLEDB.12.0 indispon" & ChrW(237) & "vel (s" & ChrW(243) & " Windows)."
End Sub

' ==============================================================================
' Ponto de entrada
' ==============================================================================
Public Sub RunPriceTableCatalogContractTests(Optional ByVal caminhoFixture As String = vbNullString)
    Dim errNum As Long, errDesc As String

    Zerar
    m_Sep = Application.PathSeparator
    TstLog "--- AUDITORIA DE CONTRATOS (SPEC-011 / lote 2: ADO e cat" & ChrW(225) & "logo) ---"

    On Error GoTo Falha
    CriarPastaDeTeste
    m_TemAce = AceDisponivel()
    TstLog " [INFO] provedor ACE: " & IIf(m_TemAce, "dispon" & ChrW(237) & "vel", "ausente")

    Test_01_ConstantesEColunas
    Test_02_TextoInvariante
    Test_03_CriarBase
    Test_04_AdoExecutarComApostrofo
    Test_05_InserirExistirConsultar
    Test_06_RegistrarPendentes
    Test_07_ErrosEDatasIlegiveis
    Test_08_Fixture caminhoFixture
    Test_09_Desempenho

Fim:
    On Error GoTo 0
    LimparPastaDeTeste
    Resumo "EXECU" & ChrW(199) & ChrW(195) & "O CONCLU" & ChrW(205) & "DA (SPEC-011 / lote 2)"
    Exit Sub

Falha:
    errNum = Err.Number: errDesc = Err.Description
    Verificar False, "Erro inesperado no teste (" & errNum & "): " & errDesc
    Resume Fim
End Sub

' ==============================================================================
' Teste 01: constantes, as 21 colunas e o sigilo comercial (Critério 6)
' ==============================================================================
Private Sub Test_01_ConstantesEColunas()
    Dim colunas As Variant
    Dim vistos As Object
    Dim c As Variant
    Dim duplicada As Boolean
    Dim sigilosa As String

    VerificarIgual DB_FILE_TABELAS_PRECOS, "Cerulean_DB_TabelasPrecos.xlsx", "01a DB_FILE_TABELAS_PRECOS no mod_Config"
    VerificarIgual CAT_ABA, "Precificacoes_Salvas", "01b aba do cat" & ChrW(225) & "logo"

    colunas = Catalogo_Colunas()
    VerificarIgual UBound(colunas) - LBound(colunas) + 1, 21, "01c 21 colunas (Output Contract 02)"
    VerificarIgual colunas(LBound(colunas)), "id_precificacao", "01d primeira coluna"
    VerificarIgual colunas(LBound(colunas) + 9), "caminho_csv", "01e caminho_csv na 10" & ChrW(170) & " posi" & ChrW(231) & ChrW(227) & "o"
    VerificarIgual colunas(UBound(colunas)), "cotacao_dolar", "01f " & ChrW(250) & "ltima coluna"

    Set vistos = CreateObject("Scripting.Dictionary")
    vistos.CompareMode = vbTextCompare
    For Each c In colunas
        If vistos.Exists(CStr(c)) Then duplicada = True
        vistos(CStr(c)) = True
        If LCase$(CStr(c)) Like "custo*" Or LCase$(CStr(c)) = "frete" Or LCase$(CStr(c)) Like "acordo*" Or _
           LCase$(CStr(c)) Like "comiss*" Or LCase$(CStr(c)) Like "outros*" Or LCase$(CStr(c)) Like "margem*" Then
            sigilosa = sigilosa & " " & CStr(c)
        End If
    Next c
    Verificar Not duplicada, "01g sem coluna repetida"
    VerificarIgual sigilosa, "", "01h nenhuma coluna de custo, frete, acordo, comiss" & ChrW(227) & "o, outros ou margem (Crit" & ChrW(233) & "rio 6)"
End Sub

' ==============================================================================
' Teste 02: texto invariante (catálogo e #salvo_em)
' ==============================================================================
Private Sub Test_02_TextoInvariante()
    Dim m As Date
    Dim ok As Boolean

    VerificarIgual PriceTable_TextoInvariante(5.15), "5.15", "02a 5,15 vira 5.15"
    VerificarIgual PriceTable_TextoInvariante(0.5), "0.5", "02b 0,5 vira 0.5 (zero " & ChrW(224) & " esquerda)"
    VerificarIgual PriceTable_TextoInvariante(1234.5), "1234.5", "02c sem separador de milhar"
    VerificarIgual PriceTable_TextoInvariante(CLng(2)), "2", "02d inteiro"
    VerificarIgual PriceTable_TextoInvariante(Momento(2026, 11, 25, 14, 32, 7)), "2026-11-25 14:32:07", "02e data e hora"
    VerificarIgual PriceTable_TextoInvariante(Empty), "", "02f Empty vira vazio"
    VerificarIgual PriceTable_TextoInvariante(Null), "", "02g Null vira vazio"
    VerificarIgual PriceTable_TextoInvariante("D'AGUA"), "D'AGUA", "02h texto inalterado"
    VerificarIgual PriceTable_TextoInvariante(True), "true", "02i booleano"

    ok = PriceTable_LerMomentoInvariante("2026-11-25 14:32:07", m)
    Verificar ok, "02j l" & ChrW(234) & " yyyy-mm-dd hh:nn:ss"
    VerificarMomento m, Momento(2026, 11, 25, 14, 32, 7), "02k valor lido"
    ok = PriceTable_LerMomentoInvariante(" 2026-01-02 03:04:05 ", m)
    Verificar ok, "02l espa" & ChrW(231) & "os nas pontas aceitos"
    ok = PriceTable_LerMomentoInvariante("2026-02-30 10:00:00", m)
    Verificar Not ok, "02m 30/02 recusado"
    Verificar CDbl(m) = 0, "02n recusado zera a data"
    Verificar Not PriceTable_LerMomentoInvariante("25/11/2026 14:32:07", m), "02o formato regional recusado"
    Verificar Not PriceTable_LerMomentoInvariante("2026-11-25", m), "02p s" & ChrW(243) & " a data recusada"
    Verificar Not PriceTable_LerMomentoInvariante("2026-11-25 24:00:00", m), "02q hora 24 recusada"
    Verificar Not PriceTable_LerMomentoInvariante("", m), "02r vazio recusado"
    ok = PriceTable_LerMomentoInvariante(PriceTable_TextoInvariante(Momento(2027, 1, 1, 0, 0, 0)), m)
    Verificar ok, "02s ida e volta"
    VerificarMomento m, Momento(2027, 1, 1, 0, 0, 0), "02t ida e volta: mesmo valor"
End Sub

' ==============================================================================
' Teste 03: Catalogo_CriarBase (Safezone do Step 4)
' ==============================================================================
Private Sub Test_03_CriarBase()
    Dim base As String
    Dim nomes As Variant
    Dim conn As Object

    If Not m_TemAce Then PularSemAce "03 criar base": Exit Sub

    base = Caminho("base_nova.xlsx")
    Verificar Not ArquivoExisteT(base), "03a a base ainda n" & ChrW(227) & "o existe"
    Catalogo_CriarBase base
    Verificar ArquivoExisteT(base), "03b caminho novo: arquivo criado"
    Verificar TemAba(base, CAT_ABA), "03c aba Precificacoes_Salvas criada"
    nomes = ColunasDaAba(base, CAT_ABA)
    VerificarIgual Join(nomes, ","), Join(Catalogo_Colunas(), ","), "03d as 21 colunas, na ordem do Output Contract 02"
    VerificarIgual ContarLinhas(base), 0, "03e base vazia"
    Verificar ArquivoLivre(base), "03f conex" & ChrW(227) & "o fechada depois de criar"

    Catalogo_CriarBase base
    VerificarIgual QuantasAbas(base, CAT_ABA), 1, "03g segunda chamada: continua uma aba s" & ChrW(243)
    VerificarIgual ContarLinhas(base), 0, "03h segunda chamada: nada muda"

    ' arquivo que existe sem a aba do catálogo: a aba é acrescentada
    base = Caminho("base_outra_aba.xlsx")
    Set conn = Ado_AbrirConexaoExcelEscrita(base)
    Ado_Executar conn, "CREATE TABLE [Outra] ([x] TEXT)"
    Ado_FecharConexao conn
    Catalogo_CriarBase base
    Verificar TemAba(base, "Outra"), "03i aba existente preservada"
    Verificar TemAba(base, CAT_ABA), "03j aba do cat" & ChrW(225) & "logo acrescentada"

    VerificarIgual ErroAoCriar(m_Pasta & m_Sep & "nao_existe" & m_Sep & "base.xlsx"), ERR_ADO_ARQUIVO_AUSENTE, _
                   "03k pasta inexistente dispara ERR_ADO_ARQUIVO_AUSENTE"
End Sub

' ==============================================================================
' Teste 04: Ado_Executar e consulta com apóstrofo (Safezone do Step 3)
' ==============================================================================
Private Sub Test_04_AdoExecutarComApostrofo()
    Dim base As String
    Dim conn As Object
    Dim regs As Collection
    Dim reg As Object
    Dim afetadas As Long
    Dim nome As String

    If Not m_TemAce Then PularSemAce "04 Ado_Executar": Exit Sub

    base = Caminho("base_ado.xlsx")
    Catalogo_CriarBase base
    nome = "TABELA D'AGUA ; ""ASPAS"" " & ChrW(199) & ChrW(195) & "O"

    Set conn = Ado_AbrirConexaoExcelEscrita(base)
    afetadas = Ado_Executar(conn, "INSERT INTO " & Ado_Aba(CAT_ABA) & " ([id_precificacao], [nome_tabela]) VALUES (?, ?)", _
                            Array("id-1", nome))
    VerificarIgual afetadas, 1, "04a INSERT parametrizado: 1 linha afetada"
    Set regs = Ado_ConsultarRegistros(conn, "SELECT [id_precificacao], [nome_tabela] FROM " & Ado_Aba(CAT_ABA) & _
                                            " WHERE [nome_tabela] = ?", Array(nome))
    Ado_FecharConexao conn

    VerificarIgual regs.Count, 1, "04b SELECT com o mesmo valor por par" & ChrW(226) & "metro"
    If regs.Count = 1 Then
        Set reg = regs(1)
        VerificarIgual Util_Texto(reg("nome_tabela")), nome, "04c ap" & ChrW(243) & "strofo, ponto e v" & ChrW(237) & "rgula, aspas e acento intactos"
        VerificarIgual Util_Texto(reg("id_precificacao")), "id-1", "04d outra coluna da mesma linha"
    End If
    Verificar ArquivoLivre(base), "04e conex" & ChrW(227) & "o fechada"
End Sub

' ==============================================================================
' Teste 05: Catalogo_Inserir, Catalogo_Existe e Catalogo_ConsultarPorPasta
' ==============================================================================
Private Sub Test_05_InserirExistirConsultar()
    Dim base As String
    Dim conn As Object
    Dim pastaDemo As String, pastaCsv As String
    Dim arq1 As String, arq2 As String
    Dim cam1 As String, cam2 As String
    Dim meta As Object
    Dim dict As Object
    Dim v As Variant
    Dim reg As Object
    Dim nome2 As String

    If Not m_TemAce Then PularSemAce "05 inserir e consultar": Exit Sub

    base = Caminho("base_cat.xlsx")
    Catalogo_CriarBase base
    pastaDemo = m_Pasta & m_Sep & "1002 - " & T_DemaisRegioes()
    pastaCsv = pastaDemo & m_Sep & CSV_PASTA
    arq1 = T_DemaisRegioes() & "_1002_2026-11-25_143207.csv"
    cam1 = pastaCsv & m_Sep & arq1

    Set meta = MetaSintetica("1")
    meta("registros") = "2"
    meta("checksum_preco_final_caixa") = "225.5"

    Set conn = Ado_AbrirConexaoExcelEscrita(base)
    Verificar Not Catalogo_Existe(conn, cam1), "05a antes de inserir: n" & ChrW(227) & "o existe"
    Catalogo_Inserir conn, meta, pastaDemo, pastaCsv, cam1
    Verificar Catalogo_Existe(conn, cam1), "05b depois de inserir: existe"
    Verificar Catalogo_Existe(conn, UCase$(cam1)), "05c chave sem diferenciar mai" & ChrW(250) & "sculas"
    Catalogo_Inserir conn, meta, pastaDemo, pastaCsv, cam1
    Ado_FecharConexao conn
    VerificarIgual ContarLinhas(base), 1, "05d mesma chave de novo: nada inclu" & ChrW(237) & "do (RF-06)"

    ' as 21 colunas gravadas como texto
    Set reg = LinhaDoCatalogo(base, cam1)
    If reg Is Nothing Then
        Verificar False, "05e linha gravada encontrada"
    Else
        VerificarIgual Util_Texto(reg("id_precificacao")), Left$(arq1, Len(arq1) - 4), "05e id_precificacao = nome sem .csv"
        VerificarIgual Util_Texto(reg("nome_tabela")), T_DemaisRegioes(), "05f nome_tabela"
        VerificarIgual Util_Texto(reg("numero_tabela")), "1002", "05g numero_tabela"
        VerificarIgual Util_Texto(reg("salvo_em")), "2026-11-25 14:32:07", "05h salvo_em invariante"
        VerificarIgual Util_Texto(reg("usuario")), "icaro", "05i usuario"
        VerificarIgual Util_Texto(reg("demonstrativo")), "1002 - PR - " & T_DemaisRegioes() & " - REV1.xlsm", "05j demonstrativo"
        VerificarIgual Util_Texto(reg("pasta_demonstrativo")), pastaDemo, "05k pasta_demonstrativo"
        VerificarIgual Util_Texto(reg("pasta_csv")), pastaCsv, "05l pasta_csv sem separador no fim"
        VerificarIgual Util_Texto(reg("arquivo_csv")), arq1, "05m arquivo_csv"
        VerificarIgual Util_Texto(reg("caminho_csv")), cam1, "05n caminho_csv"
        VerificarIgual Util_Texto(reg("uf_destino")), T_SaoPaulo(), "05o uf_destino"
        VerificarIgual Util_Texto(reg("pacote_custos")), "Custo_MM_90D_20261120_0930", "05p pacote_custos"
        VerificarIgual Util_Texto(reg("qtd_produtos")), "2", "05q qtd_produtos = #registros (Crit" & ChrW(233) & "rio 5)"
        VerificarIgual Util_Texto(reg("checksum_preco_final_caixa")), "225.5", "05r checksum invariante (Crit" & ChrW(233) & "rio 4)"
        VerificarIgual Util_Texto(reg("versao_layout")), "1", "05s versao_layout"
        VerificarIgual Util_Texto(reg("uf_tabela")), "PR", "05t uf_tabela"
        VerificarIgual Util_Texto(reg("estado_tabela")), T_Parana(), "05u estado_tabela"
        VerificarIgual Util_Texto(reg("revisao")), "REV1", "05v revisao"
        VerificarIgual Util_Texto(reg("tipo_frete")), "CIF", "05w tipo_frete (Crit" & ChrW(233) & "rio 6B)"
        VerificarIgual Util_Texto(reg("regime")), "", "05x regime vazio no demonstrativo de 2026"
        VerificarIgual Util_Texto(reg("cotacao_dolar")), "", "05y cotacao_dolar vazia fora de Exporta" & ChrW(231) & ChrW(245) & "es"
    End If

    ' segundo registro: valores numéricos e data no dicionário, nome com apóstrofo
    nome2 = "EXPORTA" & ChrW(199) & ChrW(195) & "O D'AGUA ; ""X"""
    arq2 = "EXPORTACAO-D'AGUA_28001_2026-11-26_090000.csv"
    cam2 = pastaCsv & m_Sep & arq2
    Set meta = MetaSintetica("2")
    meta("nome_tabela") = nome2
    meta("numero_tabela") = "28001"
    meta("salvo_em") = Momento(2026, 11, 26, 9, 0, 0)
    meta("revisao") = "REV2"
    meta("tipo_frete") = "FOB"
    meta("cotacao_dolar") = 5.15
    meta("registros") = CLng(1)
    meta("checksum_preco_final_caixa") = 1443.1
    meta("uf_tabela") = "EX"

    Set conn = Ado_AbrirConexaoExcelEscrita(base)
    Catalogo_Inserir conn, meta, pastaDemo, pastaCsv & m_Sep, cam2
    Ado_FecharConexao conn
    Set reg = LinhaDoCatalogo(base, cam2)
    If reg Is Nothing Then
        Verificar False, "05z segunda linha gravada encontrada"
    Else
        VerificarIgual Util_Texto(reg("nome_tabela")), nome2, "05z nome com ap" & ChrW(243) & "strofo, ; e aspas"
        VerificarIgual Util_Texto(reg("salvo_em")), "2026-11-26 09:00:00", "05aa salvo_em Date gravado como texto invariante"
        VerificarIgual Util_Texto(reg("cotacao_dolar")), "5.15", "05ab cotacao_dolar Double gravada como 5.15 (Crit" & ChrW(233) & "rio 6C)"
        VerificarIgual Util_Texto(reg("qtd_produtos")), "1", "05ac qtd_produtos Long"
        VerificarIgual Util_Texto(reg("checksum_preco_final_caixa")), "1443.1", "05ad checksum Double"
        VerificarIgual Util_Texto(reg("regime")), "RTC_2027", "05ae regime (Crit" & ChrW(233) & "rio 6D)"
        VerificarIgual Util_Texto(reg("versao_layout")), "2", "05af versao_layout 2 (Crit" & ChrW(233) & "rio 6D)"
        VerificarIgual Util_Texto(reg("pasta_csv")), pastaCsv, "05ag pasta com separador no fim gravada sem ele"
    End If

    ' consulta por pasta (Input Contract 03)
    Set dict = Catalogo_ConsultarPorPasta(base, pastaCsv)
    VerificarIgual dict.Count, 2, "05ah consulta pela pasta: 2 registros"
    Verificar dict.Exists(UCase$(cam1)), "05ai chave caminho_csv sem diferenciar mai" & ChrW(250) & "sculas"
    If dict.Exists(cam1) Then
        v = dict(cam1)
        VerificarIgual v(0), T_DemaisRegioes(), "05aj (0) nome"
        VerificarIgual v(1), "1002", "05ak (1) n" & ChrW(250) & "mero"
        VerificarMomento v(2), Momento(2026, 11, 25, 14, 32, 7), "05al (2) salvo_em como Date"
        VerificarIgual v(3), "REV1", "05am (3) revis" & ChrW(227) & "o"
    End If
    If dict.Exists(cam2) Then
        v = dict(cam2)
        VerificarIgual v(0), nome2, "05an nome com ap" & ChrW(243) & "strofo lido de volta"
        VerificarMomento v(2), Momento(2026, 11, 26, 9, 0, 0), "05ao data do segundo registro"
    End If
    VerificarIgual Catalogo_ConsultarPorPasta(base, pastaCsv & m_Sep).Count, 2, "05ap pasta com separador no fim: mesmo resultado"
    VerificarIgual Catalogo_ConsultarPorPasta(base, UCase$(pastaCsv)).Count, 2, "05aq pasta sem diferenciar mai" & ChrW(250) & "sculas"
    VerificarIgual Catalogo_ConsultarPorPasta(base, m_Pasta & m_Sep & "outra" & m_Sep & CSV_PASTA).Count, 0, "05ar outra pasta: nenhum registro"
    Verificar ArquivoLivre(base), "05as conex" & ChrW(227) & "o fechada depois da consulta"

    ' defesa: sem nome, sem número ou sem metadados
    Set meta = MetaSintetica("1")
    meta("nome_tabela") = "  "
    VerificarIgual ErroAoInserir(base, meta, pastaCsv & m_Sep & "sem_nome.csv"), 5, "05at nome vazio dispara 5"
    Set meta = MetaSintetica("1")
    meta.Remove "numero_tabela"
    VerificarIgual ErroAoInserir(base, meta, pastaCsv & m_Sep & "sem_numero.csv"), 5, "05au n" & ChrW(250) & "mero ausente dispara 5"
    VerificarIgual ErroAoInserir(base, Nothing, pastaCsv & m_Sep & "sem_meta.csv"), 5, "05av metadados Nothing dispara 5"
    VerificarIgual ErroAoInserir(base, MetaSintetica("1"), "   "), 5, "05aw caminho vazio dispara 5"
    VerificarIgual ContarLinhas(base), 2, "05ax recusas n" & ChrW(227) & "o incluem nada"
End Sub

' ==============================================================================
' Teste 06: Catalogo_RegistrarPendentes (RF-08; Safezone do Step 4)
' ==============================================================================
Private Sub Test_06_RegistrarPendentes()
    Dim base As String
    Dim pastaDemo As String, pastaCsv As String
    Dim cam(1 To 3) As String
    Dim dict As Object
    Dim conn As Object
    Dim reg As Object
    Dim v As Variant

    If Not m_TemAce Then PularSemAce "06 registrar pendentes": Exit Sub

    pastaDemo = m_Pasta & m_Sep & "pend"
    pastaCsv = pastaDemo & m_Sep & CSV_PASTA
    MkDir pastaDemo
    MkDir pastaCsv
    cam(1) = GravarCsvValido(pastaCsv, "TABELA A", "1002", Momento(2026, 11, 20, 10, 0, 0), "REV1")
    cam(2) = GravarCsvValido(pastaCsv, "TABELA A", "1002", Momento(2026, 11, 21, 10, 0, 0), "REV1")
    cam(3) = GravarCsvValido(pastaCsv, "TABELA A", "1002", Momento(2026, 11, 22, 10, 0, 0), "REV2")
    PriceTable_GravarTextoUtf8 pastaCsv & m_Sep & "lixo.csv", "#versao;1" & vbCrLf
    PriceTable_GravarTextoUtf8 pastaCsv & m_Sep & "TABELA A_1002_2026-11-23_100000.csv", "#versao;9" & vbCrLf & "codigo" & vbCrLf

    base = Caminho("base_pend.xlsx")
    Catalogo_CriarBase base
    VerificarIgual Catalogo_RegistrarPendentes(base, pastaDemo, pastaCsv, m_Sep), 3, _
                   "06a primeira execu" & ChrW(231) & ChrW(227) & "o: inclui os 3 v" & ChrW(225) & "lidos (lixo.csv e #versao;9 ignorados)"
    VerificarIgual Catalogo_RegistrarPendentes(base, pastaDemo, pastaCsv, m_Sep), 0, _
                   "06b segunda execu" & ChrW(231) & ChrW(227) & "o: nada inclu" & ChrW(237) & "do"
    VerificarIgual ContarLinhas(base), 3, "06c 3 linhas na base, sem duplicar"
    Verificar ArquivoLivre(base), "06d conex" & ChrW(227) & "o fechada"

    Set dict = Catalogo_ConsultarPorPasta(base, pastaCsv)
    VerificarIgual dict.Count, 3, "06e consulta pela pasta: 3 registros"
    If dict.Exists(cam(1)) Then v = dict(cam(1)): VerificarIgual v(3), "REV1", "06f revis" & ChrW(227) & "o lida do #revisao (REV1)"
    If dict.Exists(cam(3)) Then v = dict(cam(3)): VerificarIgual v(3), "REV2", "06g revis" & ChrW(227) & "o lida do #revisao (REV2)"
    If dict.Exists(cam(2)) Then v = dict(cam(2)): VerificarMomento v(2), Momento(2026, 11, 21, 10, 0, 0), "06h salvo_em do #salvo_em"
    Set reg = LinhaDoCatalogo(base, cam(1))
    Verificar Not reg Is Nothing, "06i linha do primeiro arquivo gravada"
    If Not reg Is Nothing Then
        VerificarIgual Util_Texto(reg("pasta_demonstrativo")), pastaDemo, "06j pasta_demonstrativo do par" & ChrW(226) & "metro"
        VerificarIgual Util_Texto(reg("qtd_produtos")), "2", "06k qtd_produtos do #registros"
    End If

    ' um já registrado antes: só os outros dois entram
    base = Caminho("base_pend2.xlsx")
    Catalogo_CriarBase base
    Set conn = Ado_AbrirConexaoExcelEscrita(base)
    Catalogo_Inserir conn, PriceTable_LerMetadados(cam(2)), pastaDemo, pastaCsv, cam(2)
    Ado_FecharConexao conn
    VerificarIgual Catalogo_RegistrarPendentes(base, pastaDemo, pastaCsv & m_Sep, m_Sep), 2, _
                   "06l um j" & ChrW(225) & " registrado: inclui s" & ChrW(243) & " os outros 2"
    VerificarIgual ContarLinhas(base), 3, "06m total de 3 linhas"

    ' pasta .csv inexistente: nada a fazer, sem erro
    VerificarIgual Catalogo_RegistrarPendentes(base, pastaDemo, m_Pasta & m_Sep & "sem_csv", m_Sep), 0, "06n pasta inexistente: 0"

    ' base ausente: erro, e a base NÃO é criada
    VerificarIgual ErroAoRegistrar(Caminho("nao_existe.xlsx"), pastaDemo, pastaCsv), ERR_ADO_ARQUIVO_AUSENTE, _
                   "06o base ausente dispara ERR_ADO_ARQUIVO_AUSENTE"
    Verificar Not ArquivoExisteT(Caminho("nao_existe.xlsx")), "06p a base ausente n" & ChrW(227) & "o foi criada"
End Sub

' ==============================================================================
' Teste 07: erros de consulta e salvo_em ilegível
' ==============================================================================
Private Sub Test_07_ErrosEDatasIlegiveis()
    Dim base As String
    Dim conn As Object
    Dim pastaCsv As String
    Dim camBom As String, camRuim As String
    Dim dict As Object
    Dim colunas As String
    Dim v As Variant

    If Not m_TemAce Then PularSemAce "07 erros e datas": Exit Sub

    VerificarIgual ErroAoConsultar(Caminho("nao_existe.xlsx"), "x"), ERR_ADO_ARQUIVO_AUSENTE, _
                   "07a consulta com base ausente dispara ERR_ADO_ARQUIVO_AUSENTE"

    base = Caminho("base_sem_aba.xlsx")
    Set conn = Ado_AbrirConexaoExcelEscrita(base)
    Ado_Executar conn, "CREATE TABLE [Outra] ([x] TEXT)"
    Ado_FecharConexao conn
    Verificar ErroAoConsultar(base, "x") <> 0, "07b base sem a aba do cat" & ChrW(225) & "logo dispara erro do ADO"
    Verificar ArquivoLivre(base), "07c conex" & ChrW(227) & "o fechada mesmo com erro"

    ' salvo_em fora do formato: usa a data e hora do nome do arquivo; sem
    ' nenhuma das duas, o registro é descartado
    base = Caminho("base_datas.xlsx")
    Catalogo_CriarBase base
    pastaCsv = m_Pasta & m_Sep & "datas" & m_Sep & CSV_PASTA
    camBom = pastaCsv & m_Sep & "TABELA B_77_2026-10-05_081500.csv"
    camRuim = pastaCsv & m_Sep & "sem padrao.csv"
    colunas = "([caminho_csv], [nome_tabela], [numero_tabela], [salvo_em], [pasta_csv])"
    Set conn = Ado_AbrirConexaoExcelEscrita(base)
    Ado_Executar conn, "INSERT INTO " & Ado_Aba(CAT_ABA) & " " & colunas & " VALUES (?, ?, ?, ?, ?)", _
                 Array(camBom, "TABELA B", "77", "05/10/2026 08:15", pastaCsv)
    Ado_Executar conn, "INSERT INTO " & Ado_Aba(CAT_ABA) & " " & colunas & " VALUES (?, ?, ?, ?, ?)", _
                 Array(camRuim, "TABELA C", "78", "ontem", pastaCsv)
    Ado_FecharConexao conn

    Set dict = Catalogo_ConsultarPorPasta(base, pastaCsv)
    VerificarIgual dict.Count, 1, "07d registro sem data leg" & ChrW(237) & "vel descartado"
    If dict.Exists(camBom) Then
        v = dict(camBom)
        VerificarMomento v(2), Momento(2026, 10, 5, 8, 15, 0), "07e salvo_em regional: data e hora tiradas do nome do arquivo"
    Else
        Verificar False, "07e registro com nome no padr" & ChrW(227) & "o mantido"
    End If
End Sub

' ==============================================================================
' Teste 08: fixture gerada por gen_mock_tabelas_precos.py
' ==============================================================================
Private Sub Test_08_Fixture(ByVal caminhoFixture As String)
    Dim base As String
    Dim dict As Object
    Dim conn As Object
    Dim cam1 As String
    Dim meta As Object
    Dim v As Variant

    If Not m_TemAce Then PularSemAce "08 fixture": Exit Sub
    If Len(caminhoFixture) = 0 Then caminhoFixture = TstCaminhoFixture(FIXTURE_CATALOGO)
    If Len(caminhoFixture) = 0 Then
        TstLog " [SKIP] " & FIXTURE_CATALOGO & " n" & ChrW(227) & "o encontrado (rode tests/fixtures/gen_mock_tabelas_precos.py " & _
               "ou passe o caminho como argumento)."
        Exit Sub
    End If
    TstLog " Base sint" & ChrW(233) & "tica: " & caminhoFixture

    base = Caminho("fixture_catalogo.xlsx")
    FileCopy caminhoFixture, base
    cam1 = PASTA_FIXTURE & "\" & ARQUIVO_FIXTURE_1

    VerificarIgual ContarLinhas(base), LINHAS_FIXTURE, "08a fixture com " & LINHAS_FIXTURE & " registros"
    Set dict = Catalogo_ConsultarPorPasta(base, PASTA_FIXTURE)
    VerificarIgual dict.Count, LINHAS_FIXTURE, "08b consulta pela pasta da fixture"
    If dict.Exists(cam1) Then
        v = dict(cam1)
        VerificarIgual v(0), "TABELA D'AGUA", "08c nome com ap" & ChrW(243) & "strofo"
        VerificarIgual v(1), "1002", "08d n" & ChrW(250) & "mero lido como texto"
        VerificarMomento v(2), Momento(2026, 11, 25, 14, 32, 7), "08e salvo_em"
        VerificarIgual v(3), "REV1", "08f revis" & ChrW(227) & "o"
    Else
        Verificar False, "08c registro 1 da fixture encontrado"
    End If

    Set meta = MetaSintetica("1")
    meta("registros") = "2"
    meta("checksum_preco_final_caixa") = "225.5"
    Set conn = Ado_AbrirConexaoExcelEscrita(base)
    Verificar Catalogo_Existe(conn, cam1), "08g Catalogo_Existe na fixture"
    Catalogo_Inserir conn, meta, "C:\SINTETICO\1002 - TABELA TESTE", PASTA_FIXTURE, PASTA_FIXTURE & "\NOVA_1002_2026-11-27_100000.csv"
    Catalogo_Inserir conn, meta, "C:\SINTETICO\1002 - TABELA TESTE", PASTA_FIXTURE, cam1
    Ado_FecharConexao conn
    VerificarIgual ContarLinhas(base), LINHAS_FIXTURE + 1, "08h s" & ChrW(243) & " a linha nova entra; a existente n" & ChrW(227) & "o duplica"
    VerificarIgual Catalogo_ConsultarPorPasta(base, PASTA_FIXTURE).Count, LINHAS_FIXTURE + 1, "08i a linha nova aparece na consulta"
End Sub

' ==============================================================================
' Teste 09: desempenho (Critério 10, parte do catálogo)
' ==============================================================================
Private Sub Test_09_Desempenho()
    Dim base As String
    Dim pastaDemo As String, pastaCsv As String
    Dim conn As Object
    Dim meta As Object
    Dim i As Long
    Dim t0 As Double, dur As Double
    Dim dict As Object
    Const N As Long = 200

    If Not m_TemAce Then PularSemAce "09 desempenho": Exit Sub

    base = Caminho("base_perf.xlsx")
    Catalogo_CriarBase base
    pastaDemo = m_Pasta & m_Sep & "perf"
    pastaCsv = pastaDemo & m_Sep & CSV_PASTA
    Set meta = MetaSintetica("1")
    meta("registros") = "2000"
    meta("checksum_preco_final_caixa") = "123456.78"

    t0 = Timer
    Set conn = Ado_AbrirConexaoExcelEscrita(base)
    For i = 1 To N
        Catalogo_Inserir conn, meta, pastaDemo, pastaCsv, pastaCsv & m_Sep & "TABELA_1002_2026-11-25_" & Format$(i, "000000") & ".csv"
    Next i
    Ado_FecharConexao conn
    dur = Decorrido(t0)
    TstLog " [PERF] incluir " & N & " registros numa conex" & ChrW(227) & "o: " & Format$(dur, "0.000") & " s"
    VerificarIgual ContarLinhas(base), N, "09a " & N & " registros inclu" & ChrW(237) & "dos"

    ' registrar uma precificação: abrir, verificar duplicidade, incluir, fechar
    t0 = Timer
    Set conn = Ado_AbrirConexaoExcelEscrita(base)
    Catalogo_Inserir conn, meta, pastaDemo, pastaCsv, pastaCsv & m_Sep & "TABELA_1002_2026-11-26_000001.csv"
    Ado_FecharConexao conn
    dur = Decorrido(t0)
    TstLog " [PERF] registrar uma precifica" & ChrW(231) & ChrW(227) & "o (base com " & N & " linhas, local): " & Format$(dur, "0.000") & " s"
    Verificar dur < 1.5, "09b registrar no cat" & ChrW(225) & "logo < 1,5 s (Crit" & ChrW(233) & "rio 10, base local)"

    t0 = Timer
    Set dict = Catalogo_ConsultarPorPasta(base, pastaCsv)
    dur = Decorrido(t0)
    TstLog " [PERF] consultar " & dict.Count & " registros da pasta: " & Format$(dur, "0.000") & " s"
    VerificarIgual dict.Count, N + 1, "09c consulta devolve os " & N + 1 & " registros"
    Verificar dur < 1#, "09d consulta de 200 registros < 1,0 s (parte do cat" & ChrW(225) & "logo na listagem do Crit" & ChrW(233) & "rio 10)"
End Sub

' ==============================================================================
' Fixtures sintéticos
' ==============================================================================
Private Function T_DemaisRegioes() As String
    T_DemaisRegioes = "DEMAIS REGI" & ChrW(213) & "ES"
End Function

Private Function T_Parana() As String
    T_Parana = "Paran" & ChrW(225)
End Function

Private Function T_SaoPaulo() As String
    T_SaoPaulo = "S" & ChrW(227) & "o Paulo"
End Function

Private Function Momento(ByVal ano As Long, ByVal mes As Long, ByVal dia As Long, _
                         ByVal hh As Long, ByVal mi As Long, ByVal ss As Long) As Date
    Momento = DateSerial(ano, mes, dia) + TimeSerial(hh, mi, ss)
End Function

' Metadados do Output Contract 01 (versão 1 ou 2), sem #registros e checksum.
Private Function MetaSintetica(ByVal versao As String) As Object
    Dim d As Object

    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbTextCompare
    d("versao") = versao
    d("nome_tabela") = T_DemaisRegioes()
    d("numero_tabela") = "1002"
    d("tipo_frete") = "CIF"
    d("salvo_em") = "2026-11-25 14:32:07"
    d("usuario") = "icaro"
    d("uf_tabela") = "PR"
    d("estado_tabela") = T_Parana()
    d("demonstrativo") = "1002 - PR - " & T_DemaisRegioes() & " - REV1.xlsm"
    d("revisao") = "REV1"
    d("uf_destino") = T_SaoPaulo()
    d("pacote_custos") = "Custo_MM_90D_20261120_0930"
    d("cotacao_dolar") = vbNullString
    If versao = "2" Then
        d("regime") = "RTC_2027"
        d("data_vigencia") = "2027-01-01"
        d("municipio_ibge") = vbNullString
    Else
        d("regime") = vbNullString
        d("data_vigencia") = "2026-11-25"
    End If
    Set MetaSintetica = d
End Function

' Grava um .csv válido (2 linhas) na pasta e devolve o caminho completo.
Private Function GravarCsvValido(ByVal pastaCsv As String, ByVal nome As String, ByVal numero As String, _
                                 ByVal quando As Date, ByVal revisao As String) As String
    Dim meta As Object
    Dim m() As Variant
    Dim lin As Variant
    Dim caminhoArq As String

    Set meta = MetaSintetica("1")
    meta("nome_tabela") = nome
    meta("numero_tabela") = numero
    meta("salvo_em") = PriceTable_TextoInvariante(quando)
    meta("revisao") = revisao

    ReDim m(1 To 2, 1 To 14)
    m(1, 1) = "NC0101": m(1, 2) = "Item 1": m(1, 11) = 112.75
    m(2, 1) = "NC0102": m(2, 2) = "Item 2": m(2, 11) = 112.75
    lin = m

    caminhoArq = pastaCsv & m_Sep & PriceTable_MontarNomeArquivo(nome, numero, quando)
    PriceTable_GravarTextoUtf8 caminhoArq, PriceTable_SerializarCsv(meta, lin, 2)
    GravarCsvValido = caminhoArq
End Function

' ==============================================================================
' Auxiliares de base (ADO direto, só para conferir o que o repositório gravou)
' ==============================================================================
Private Function AceDisponivel() As Boolean
    Dim conn As Object
    Dim sonda As String

    sonda = Caminho("sonda_ace.xlsx")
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

Private Function QuantasAbas(ByVal base As String, ByVal aba As String) As Long
    Dim conn As Object
    Dim a As Variant

    Set conn = Ado_AbrirConexaoExcel(base)
    For Each a In Ado_ListarAbas(conn)
        If StrComp(CStr(a), aba, vbTextCompare) = 0 Then QuantasAbas = QuantasAbas + 1
    Next a
    Ado_FecharConexao conn
End Function

Private Function TemAba(ByVal base As String, ByVal aba As String) As Boolean
    TemAba = (QuantasAbas(base, aba) > 0)
End Function

' True se o arquivo pode ser renomeado, ou seja, nenhuma conexão o prende.
Private Function ArquivoLivre(ByVal base As String) As Boolean
    On Error Resume Next
    Name base As base & ".livre"
    If Err.Number = 0 Then
        Name base & ".livre" As base
        ArquivoLivre = (Err.Number = 0)
    End If
    Err.Clear
    On Error GoTo 0
End Function

' ------------------------------------------------------------------------------
' Número do erro de cada chamada (0 = sem erro)
' ------------------------------------------------------------------------------
Private Function ErroAoCriar(ByVal base As String) As Long
    On Error Resume Next
    Catalogo_CriarBase base
    ErroAoCriar = Err.Number
    Err.Clear
End Function

Private Function ErroAoConsultar(ByVal base As String, ByVal pastaCsv As String) As Long
    Dim d As Object
    On Error Resume Next
    Set d = Catalogo_ConsultarPorPasta(base, pastaCsv)
    ErroAoConsultar = Err.Number
    Err.Clear
End Function

Private Function ErroAoRegistrar(ByVal base As String, ByVal pastaDemo As String, ByVal pastaCsv As String) As Long
    Dim n As Long
    On Error Resume Next
    n = Catalogo_RegistrarPendentes(base, pastaDemo, pastaCsv, m_Sep)
    ErroAoRegistrar = Err.Number
    Err.Clear
End Function

Private Function ErroAoInserir(ByVal base As String, ByVal meta As Object, ByVal caminhoCsv As String) As Long
    Dim conn As Object
    Set conn = Ado_AbrirConexaoExcelEscrita(base)
    On Error Resume Next
    Catalogo_Inserir conn, meta, m_Pasta, m_Pasta & m_Sep & CSV_PASTA, caminhoCsv
    ErroAoInserir = Err.Number
    Err.Clear
    On Error GoTo 0
    Ado_FecharConexao conn
End Function

' ------------------------------------------------------------------------------
' Pasta temporária e tempo
' ------------------------------------------------------------------------------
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
    m_Pasta = PastaBaseTemporaria() & m_Sep & "nc_spec011c_" & Format$(Now, "yyyymmddhhnnss")
    MkDir m_Pasta
End Sub

Private Function Caminho(ByVal nome As String) As String
    Caminho = m_Pasta & m_Sep & nome
End Function

Private Function ArquivoExisteT(ByVal p As String) As Boolean
    Dim atrib As Long

    On Error Resume Next
    atrib = GetAttr(p)
    If Err.Number = 0 Then ArquivoExisteT = ((atrib And vbDirectory) = 0)
    Err.Clear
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
