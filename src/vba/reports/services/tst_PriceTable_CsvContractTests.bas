Attribute VB_Name = "tst_PriceTable_CsvContractTests"
' ==============================================================================
' Módulo de Testes: tst_PriceTable_CsvContractTests          [spec-011]
' Finalidade: Auditoria dos contratos da spec-011 (persistência da precificação
'             em .csv e catálogo central), conforme a skill code-spec-validator.
'   - RunPriceTableCsvContractTests (lote 1, Steps 1 e 2): formato .csv do
'       mod_PriceTable_CsvService, com dados sintéticos e uma pasta temporária
'       (apagada no fim, mesmo em caso de erro):
'         * Critério 1 (parte pura: GarantirPasta cria a pasta sob demanda);
'         * Critério 2 (nome único e nomes com / : _);
'         * Critérios 3, 4, 5 e 9 (fidelidade, checksum, contagem e ida e volta
'           com 2.000 linhas);
'         * Critério 6 (sigilo comercial: colunas do cabeçalho);
'         * Critério 6E (layouts 1 e 2 e posições do Integration Contract 03);
'         * Critério 10, parte da gravação (2.000 linhas em menos de 1,0 s);
'         * erros 1111 a 1114 e leitura parcial dos metadados.
'       Os testes que gravam ou leem o arquivo usam ADODB.Stream (só Windows) e
'       aparecem como [SKIP] sem ele. Os de serialização e de nome de arquivo
'       rodam em qualquer plataforma.
'     Ainda sem teste: Critérios 1 (pasta .csv do demonstrativo), 6B a 6D, 7, 8,
'     10 (catálogo e listagem), 11 e 12, que dependem dos lotes 2 e 3.
' Execução: Editor VBA > Janela Imediata (Ctrl+G) >
'             RunPriceTableCsvContractTests
' Observação: os auxiliares de asserção são Private (não colidem com os de
'             outros módulos de teste).
' Encoding: strings funcionais em ASCII; acentos via ChrW (encoding-rules).
' ==============================================================================

Option Explicit

Private m_Total As Long
Private m_Passou As Long
Private m_Falhou As Long

Private m_Sep As String
Private m_Pasta As String            ' pasta temporária da execução
Private m_TemAdo As Boolean
Private m_Sequencia As Long
Private m_UltimaDescricao As String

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

Private Sub VerificarVazio(ByVal obtido As Variant, ByVal nomeTeste As String)
    Verificar IsEmpty(obtido), nomeTeste & " (Empty)"
End Sub

Private Sub Resumo(ByVal titulo As String)
    TstLog "=========================================================="
    TstLog titulo & ": " & m_Total & " asser" & ChrW(231) & ChrW(245) & "es | Aprovadas: " & m_Passou & " | Falhas: " & m_Falhou
    TstLog "=========================================================="
    If m_Falhou > 0 Then
        TstFalhar vbObjectError + 999, "tst_PriceTable_CsvContractTests", _
                  "Uma ou mais assercoes contratuais da SPEC-011 falharam."
    End If
End Sub

Private Sub PularSemAdo(ByVal descricao As String)
    TstLog " [SKIP] " & descricao & ": ADODB.Stream indisponivel neste Excel (so Windows)."
End Sub

' ------------------------------------------------------------------------------
' Textos acentuados dos fixtures (ChrW, encoding-rules)
' ------------------------------------------------------------------------------
Private Function T_DemaisRegioes() As String
    T_DemaisRegioes = "DEMAIS REGI" & ChrW(213) & "ES"
End Function

Private Function T_Parana() As String
    T_Parana = "Paran" & ChrW(225)
End Function

Private Function T_SaoPaulo() As String
    T_SaoPaulo = "S" & ChrW(227) & "o Paulo"
End Function

' Texto entre aspas, com " duplicado.
Private Function Cit(ByVal s As String) As String
    Cit = Chr$(34) & Replace(s, Chr$(34), Chr$(34) & Chr$(34)) & Chr$(34)
End Function

Private Function Momento(ByVal ano As Long, ByVal mes As Long, ByVal dia As Long, _
                         ByVal hh As Long, ByVal mi As Long, ByVal ss As Long) As Date
    Momento = DateSerial(ano, mes, dia) + TimeSerial(hh, mi, ss)
End Function

' ------------------------------------------------------------------------------
' Fixtures sintéticos
' ------------------------------------------------------------------------------

' Metadados do Output Contract 01 (versão 1 ou 2).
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

' As duas linhas do exemplo do Output Contract 01 (layout 1).
Private Function LinhasLayout1() As Variant
    Dim m() As Variant

    ReDim m(1 To 2, 1 To 14)
    m(1, 1) = "NC0101": m(1, 2) = "Detergente 500 ml": m(1, 3) = "Limpeza"
    m(1, 4) = 12: m(1, 5) = 6.2: m(1, 6) = "07891234567895"
    m(1, 7) = 0.05: m(1, 8) = 0
    m(1, 9) = 98.4: m(1, 10) = 8.2: m(1, 11) = 112.75: m(1, 12) = 9.4
    m(2, 1) = "NC0102": m(2, 2) = "Detergente 1 L": m(2, 3) = "Limpeza"
    m(2, 4) = 6: m(2, 5) = 6.3: m(2, 6) = "07891234567896"
    m(2, 7) = 0.05: m(2, 8) = 0
    m(2, 9) = 98.4: m(2, 10) = 16.4: m(2, 11) = 112.75: m(2, 12) = 18.79
    LinhasLayout1 = m
End Function

' A linha do exemplo do layout 2 (2027): com IPI e CBS/IBS, preco NF no lugar do preco base.
Private Function LinhasLayout2() As Variant
    Dim m() As Variant

    ReDim m(1 To 1, 1 To 14)
    m(1, 1) = "NC0101": m(1, 2) = "Detergente 500 ml": m(1, 3) = "Limpeza"
    m(1, 4) = 12: m(1, 5) = 6.2: m(1, 6) = "07891234567895"
    m(1, 7) = 0: m(1, 8) = 0
    m(1, 9) = 1316.23: m(1, 10) = 109.69: m(1, 11) = 1443.1: m(1, 12) = 120.26
    m(1, 13) = 0.087921
    LinhasLayout2 = m
End Function

' n linhas determinísticas, com preços SEM arredondar (o serializador arredonda),
' campos com ; e aspas (a cada 10ª linha), preço unitário final vazio (a cada 50ª)
' e IPI vazio (a cada 77ª, só no layout 1).
Private Function LinhasSinteticas(ByVal n As Long, ByVal layout As Long) As Variant
    Dim m() As Variant
    Dim i As Long
    Dim qtd As Long
    Dim precoBase As Double

    ReDim m(1 To n, 1 To 14)
    For i = 1 To n
        qtd = 1 + (i Mod 24)
        precoBase = 10# + i * 1.2345
        m(i, 1) = "NC" & Right$("0000" & CStr(i), 4)
        If i Mod 10 = 0 Then
            m(i, 2) = "Pote ""G"" ; tampa " & CStr(i)
        Else
            m(i, 2) = "Detergente " & CStr(i) & " sab" & ChrW(227) & "o"
        End If
        m(i, 3) = "Grupo " & CStr(i Mod 7)
        m(i, 4) = qtd
        m(i, 5) = 0.25 + i / 100#
        m(i, 6) = "0789" & Right$("0000000000" & CStr(i), 10)
        If i Mod 77 <> 0 Then m(i, 7) = 0.05
        If layout = 2 Then m(i, 13) = 0.087921
        If i Mod 2 = 0 Then m(i, 8) = 0.12 Else m(i, 8) = 0
        m(i, 9) = precoBase
        m(i, 10) = precoBase / qtd
        m(i, 11) = precoBase * 1.1157
        If i Mod 50 <> 0 Then m(i, 12) = precoBase * 1.1157 / qtd
    Next i
    LinhasSinteticas = m
End Function

' ------------------------------------------------------------------------------
' Auxiliares de texto e de disco
' ------------------------------------------------------------------------------

' k-ésima linha depois do cabeçalho (k = 0 devolve o próprio cabeçalho).
Private Function LinhaDoCsv(ByVal texto As String, ByVal k As Long) As String
    Dim linhas() As String
    Dim i As Long

    linhas = Split(texto, vbCrLf)
    For i = 0 To UBound(linhas)
        If Left$(linhas(i), 7) = "codigo;" Then
            If i + k <= UBound(linhas) Then LinhaDoCsv = linhas(i + k)
            Exit Function
        End If
    Next i
End Function

Private Function AdoDisponivel() As Boolean
    Dim o As Object

    On Error Resume Next
    Set o = CreateObject("ADODB.Stream")
    AdoDisponivel = (Err.Number = 0)
    Err.Clear
    Set o = Nothing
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
    m_Pasta = PastaBaseTemporaria() & m_Sep & "nc_spec011_" & Format$(Now, "yyyymmddhhnnss")
    MkDir m_Pasta
End Sub

Private Function Caminho(ByVal nome As String) As String
    Caminho = m_Pasta & m_Sep & nome
End Function

' Caminho novo e único dentro da pasta de teste.
Private Function NovoCaminho(ByVal prefixo As String) As String
    m_Sequencia = m_Sequencia + 1
    NovoCaminho = m_Pasta & m_Sep & prefixo & "_" & CStr(m_Sequencia) & ".csv"
End Function

Private Sub CriarArquivoVazio(ByVal caminhoArq As String)
    Dim f As Integer

    f = FreeFile
    Open caminhoArq For Output As #f
    Close #f
End Sub

Private Function PastaExisteT(ByVal p As String) As Boolean
    Dim atrib As Long

    On Error Resume Next
    atrib = GetAttr(p)
    If Err.Number = 0 Then PastaExisteT = ((atrib And vbDirectory) <> 0)
    Err.Clear
End Function

Private Function ArquivoExisteT(ByVal p As String) As Boolean
    Dim atrib As Long

    On Error Resume Next
    atrib = GetAttr(p)
    If Err.Number = 0 Then ArquivoExisteT = ((atrib And vbDirectory) = 0)
    Err.Clear
End Function

' Apaga os arquivos de uma pasta (coleta os nomes antes, para não mexer na
' pasta durante o Dir).
Private Sub ApagarArquivosDaPasta(ByVal pasta As String)
    Dim nomes As New Collection
    Dim arq As String
    Dim item As Variant

    On Error Resume Next
    arq = Dir(pasta & m_Sep & "*.*")
    Do While Len(arq) > 0
        nomes.Add arq
        arq = Dir
    Loop
    For Each item In nomes
        Kill pasta & m_Sep & CStr(item)
    Next item
    On Error GoTo 0
End Sub

Private Sub LimparPastaDeTeste()
    If Len(m_Pasta) = 0 Then Exit Sub
    On Error Resume Next
    ApagarArquivosDaPasta m_Pasta & m_Sep & ".csv"
    RmDir m_Pasta & m_Sep & ".csv"
    ApagarArquivosDaPasta m_Pasta
    RmDir m_Pasta
    On Error GoTo 0
    m_Pasta = vbNullString
End Sub

' Bytes de um arquivo (para conferir BOM e CRLF).
Private Function LerBytes(ByVal caminhoArq As String) As Variant
    Dim f As Integer
    Dim b() As Byte
    Dim tam As Long

    tam = FileLen(caminhoArq)
    If tam = 0 Then
        LerBytes = Array()
        Exit Function
    End If
    ReDim b(0 To tam - 1)
    f = FreeFile
    Open caminhoArq For Binary Access Read As #f
    Get #f, 1, b
    Close #f
    LerBytes = b
End Function

' Captura de erros esperados (o número fica no retorno, a descrição em
' m_UltimaDescricao).
Private Function ErroAoSerializar(ByVal meta As Object, ByRef linhas As Variant, ByVal qtd As Long) As Long
    Dim t As String

    On Error Resume Next
    t = PriceTable_SerializarCsv(meta, linhas, qtd)
    ErroAoSerializar = Err.Number
    m_UltimaDescricao = Err.Description
    Err.Clear
End Function

Private Function ErroAoLer(ByVal caminhoArq As String) As Long
    Dim meta As Object
    Dim regs As Variant
    Dim n As Long

    On Error Resume Next
    n = PriceTable_LerCsv(caminhoArq, meta, regs)
    ErroAoLer = Err.Number
    m_UltimaDescricao = Err.Description
    Err.Clear
End Function

Private Function ErroAoLerMeta(ByVal caminhoArq As String) As Long
    Dim meta As Object

    On Error Resume Next
    Set meta = PriceTable_LerMetadados(caminhoArq)
    ErroAoLerMeta = Err.Number
    m_UltimaDescricao = Err.Description
    Err.Clear
End Function

Private Function ErroAoGravar(ByVal caminhoArq As String, ByVal texto As String) As Long
    On Error Resume Next
    PriceTable_GravarTextoUtf8 caminhoArq, texto
    ErroAoGravar = Err.Number
    m_UltimaDescricao = Err.Description
    Err.Clear
End Function

Private Function ErroAoGarantirPasta(ByVal p As String) As Long
    On Error Resume Next
    PriceTable_GarantirPasta p
    ErroAoGarantirPasta = Err.Number
    m_UltimaDescricao = Err.Description
    Err.Clear
End Function

' Grava um texto em arquivo novo e devolve o caminho (precisa de ADODB).
Private Function GravarNovo(ByVal prefixo As String, ByVal texto As String) As String
    GravarNovo = NovoCaminho(prefixo)
    PriceTable_GravarTextoUtf8 GravarNovo, texto
End Function

' ==============================================================================
' Ponto de entrada: lote 1 (Steps 1 e 2)
' ==============================================================================
Public Sub RunPriceTableCsvContractTests()
    Dim numErro As Long
    Dim descErro As String

    Zerar
    m_Sep = Application.PathSeparator
    m_Sequencia = 0
    m_TemAdo = AdoDisponivel()

    TstLog "--- AUDITORIA DE CONTRATOS (SPEC-011 / lote 1: formato .csv) ---"
    TstLog " [INFO] separador decimal do sistema: [" & Application.International(xlDecimalSeparator) & "]" & _
                " | ADODB.Stream: " & IIf(m_TemAdo, "disponivel", "ausente")

    On Error GoTo Falha
    CriarPastaDeTeste

    Test_01_NomeDoArquivo
    Test_02_SerializarLayout1
    Test_03_SerializarLayout2
    Test_04_EscapeEFormatoDosCampos
    Test_05_SigiloComercial
    Test_06_Checksum
    Test_07_SerializarCasosLimite
    Test_08_DecomporNomeArquivo
    Test_09_PastaENomeLivre
    Test_10_GravarUtf8
    Test_11_IdaEVoltaLayout1
    Test_12_IdaEVoltaLayout2
    Test_13_ErrosDeLeitura
    Test_14_LeituraTolerante
    Test_15_LerMetadadosParcial
    Test_16_QuebraDeLinhaNoCampo
    Test_17_Desempenho

    LimparPastaDeTeste
    On Error GoTo 0
    Resumo "EXECU" & ChrW(199) & ChrW(195) & "O CONCLU" & ChrW(205) & "DA (SPEC-011 / lote 1)"
    Exit Sub

Falha:
    numErro = Err.Number
    descErro = Err.Description
    On Error Resume Next
    LimparPastaDeTeste
    On Error GoTo 0
    TstFalhar numErro, "tst_PriceTable_CsvContractTests", "Erro inesperado no teste: " & descErro
End Sub

' ------------------------------------------------------------------------------
' Teste 1: nome do arquivo (RF-03, Critério 2, parte de formato)
' ------------------------------------------------------------------------------
Private Sub Test_01_NomeDoArquivo()
    Dim nome As String
    Dim bruto As String
    Dim i As Long
    Dim invalidos As Long
    Dim c As String

    nome = PriceTable_MontarNomeArquivo("Tabela Varejo SP", "12", Momento(2026, 11, 25, 14, 32, 7))
    VerificarIgual nome, "Tabela Varejo SP_12_2026-11-25_143207.csv", "01a padrao NOME_NUMERO_DATA_HORA.csv"

    nome = PriceTable_MontarNomeArquivo("A/B:C_D", "12_3", Momento(2026, 11, 25, 14, 32, 7))
    VerificarIgual nome, "A-B-C-D_12-3_2026-11-25_143207.csv", "01b / : e _ viram -"

    bruto = "a\b/c:d*e?f" & Chr$(34) & "g<h>i|j_k"
    nome = PriceTable_MontarNomeArquivo(bruto, "1", Momento(2026, 11, 25, 14, 32, 7))
    VerificarIgual nome, "a-b-c-d-e-f-g-h-i-j-k_1_2026-11-25_143207.csv", "01c \ * ? aspas < > | tambem viram -"

    nome = PriceTable_MontarNomeArquivo("L1" & vbTab & "L2" & vbLf & "L3", "1", Momento(2026, 11, 25, 14, 32, 7))
    VerificarIgual nome, "L1-L2-L3_1_2026-11-25_143207.csv", "01d caracteres de controle viram -"

    nome = PriceTable_MontarNomeArquivo("   Tabela   ", " 12 ", Momento(2026, 11, 25, 14, 32, 7))
    VerificarIgual nome, "Tabela_12_2026-11-25_143207.csv", "01e espacos nas pontas sao removidos"

    nome = PriceTable_MontarNomeArquivo(T_DemaisRegioes(), "1002", Momento(2026, 11, 25, 14, 32, 7))
    VerificarIgual nome, T_DemaisRegioes() & "_1002_2026-11-25_143207.csv", "01f acentos preservados"

    nome = PriceTable_MontarNomeArquivo("T", "1", Momento(2026, 1, 5, 9, 3, 7))
    VerificarIgual nome, "T_1_2026-01-05_090307.csv", "01g mes, dia, hora, minuto e segundo com 2 digitos"
    nome = PriceTable_MontarNomeArquivo("T", "1", Momento(2026, 12, 31, 0, 0, 0))
    VerificarIgual nome, "T_1_2026-12-31_000000.csv", "01h meia-noite"
    nome = PriceTable_MontarNomeArquivo("T", "1", Momento(2026, 12, 31, 23, 59, 59))
    VerificarIgual nome, "T_1_2026-12-31_235959.csv", "01i 23:59:59"

    ' Nenhum caractere proibido no Windows sobra no nome gerado
    nome = PriceTable_MontarNomeArquivo("x\/:*?" & Chr$(34) & "<>|y", "z\/:*?" & Chr$(34) & "<>|w", Momento(2026, 11, 25, 14, 32, 7))
    For i = 1 To Len(nome)
        c = Mid$(nome, i, 1)
        If InStr(1, "\/:*?" & Chr$(34) & "<>|", c, vbBinaryCompare) > 0 Then invalidos = invalidos + 1
    Next i
    VerificarIgual invalidos, 0, "01j nome gerado sem caracteres proibidos"
End Sub

' ------------------------------------------------------------------------------
' Teste 2: serialização do layout 1 (RF-04, RF-05, Critério 5)
' ------------------------------------------------------------------------------
Private Sub Test_02_SerializarLayout1()
    Dim meta As Object
    Dim lin As Variant
    Dim texto As String
    Dim linhas() As String

    Set meta = MetaSintetica("1")
    lin = LinhasLayout1()
    texto = PriceTable_SerializarCsv(meta, lin, 2)
    linhas = Split(texto, vbCrLf)

    VerificarIgual UBound(linhas), 20, "02a 17 de metadados + cabecalho + 2 linhas + fim com CRLF"
    VerificarIgual linhas(UBound(linhas)), vbNullString, "02b o texto termina com CRLF"
    VerificarIgual linhas(0), "#versao;1", "02c primeira linha"
    VerificarIgual linhas(1), "#nome_tabela;" & T_DemaisRegioes(), "02d #nome_tabela"
    VerificarIgual linhas(2), "#numero_tabela;1002", "02e #numero_tabela"
    VerificarIgual linhas(3), "#tipo_frete;CIF", "02f #tipo_frete"
    VerificarIgual linhas(4), "#salvo_em;2026-11-25 14:32:07", "02g #salvo_em"
    VerificarIgual linhas(8), "#demonstrativo;1002 - PR - " & T_DemaisRegioes() & " - REV1.xlsm", "02h #demonstrativo"
    VerificarIgual linhas(10), "#uf_destino;" & T_SaoPaulo(), "02i #uf_destino"
    VerificarIgual linhas(12), "#cotacao_dolar;", "02j #cotacao_dolar vazio"
    VerificarIgual linhas(13), "#regime;", "02k #regime vazio no layout 1"
    VerificarIgual linhas(14), "#data_vigencia;2026-11-25", "02l #data_vigencia"
    VerificarIgual linhas(15), "#registros;2", "02m #registros = quantidade de linhas (Criterio 5)"
    VerificarIgual linhas(16), "#checksum_preco_final_caixa;225.5", "02n #checksum = 112.75 + 112.75"
    VerificarIgual linhas(17), "codigo;descricao;grupo;qtd_padrao;peso_kg;codigo_barras;ipi;icms_st;" & _
                               "preco_base_caixa;preco_base_unitario;preco_final_caixa;preco_final_unitario", "02o cabecalho do layout 1"
    VerificarIgual linhas(18), "NC0101;" & Cit("Detergente 500 ml") & ";Limpeza;12;6.2;" & Cit("07891234567895") & _
                               ";0.05;0;98.4;8.2;112.75;9.4", "02p primeira linha, igual ao exemplo da spec"
    VerificarIgual linhas(19), "NC0102;" & Cit("Detergente 1 L") & ";Limpeza;6;6.3;" & Cit("07891234567896") & _
                               ";0.05;0;98.4;16.4;112.75;18.79", "02q segunda linha"
    Verificar InStr(1, texto, "municipio_ibge", vbBinaryCompare) = 0, "02r layout 1 nao tem #municipio_ibge"

    ' #registros e checksum vem sempre das linhas, mesmo que o meta traga outros valores
    meta("registros") = "999"
    meta("checksum_preco_final_caixa") = "1"
    texto = PriceTable_SerializarCsv(meta, lin, 2)
    linhas = Split(texto, vbCrLf)
    VerificarIgual linhas(15), "#registros;2", "02s #registros do meta e ignorado"
    VerificarIgual linhas(16), "#checksum_preco_final_caixa;225.5", "02t checksum do meta e ignorado"

    ' qtdLinhas menor que a matriz grava so as primeiras linhas
    texto = PriceTable_SerializarCsv(meta, lin, 1)
    linhas = Split(texto, vbCrLf)
    VerificarIgual linhas(15), "#registros;1", "02u qtdLinhas = 1"
    VerificarIgual linhas(16), "#checksum_preco_final_caixa;112.75", "02v checksum so da primeira linha"
    VerificarIgual UBound(linhas), 19, "02w uma linha de dados"
End Sub

' ------------------------------------------------------------------------------
' Teste 3: serialização do layout 2 (RF-04B, Critério 6E)
' ------------------------------------------------------------------------------
Private Sub Test_03_SerializarLayout2()
    Dim meta As Object
    Dim lin As Variant
    Dim texto As String
    Dim linhas() As String

    Set meta = MetaSintetica("2")
    lin = LinhasLayout2()
    texto = PriceTable_SerializarCsv(meta, lin, 1)
    linhas = Split(texto, vbCrLf)

    VerificarIgual UBound(linhas), 20, "03a 16 de metadados + #registros + checksum + cabecalho + 1 linha + fim"
    VerificarIgual linhas(0), "#versao;2", "03b #versao;2"
    VerificarIgual linhas(13), "#regime;RTC_2027", "03c #regime;RTC_2027"
    VerificarIgual linhas(14), "#data_vigencia;2027-01-01", "03d #data_vigencia"
    VerificarIgual linhas(15), "#municipio_ibge;", "03e #municipio_ibge vazio (maior aliquota da UF)"
    VerificarIgual linhas(16), "#registros;1", "03f #registros"
    VerificarIgual linhas(17), "#checksum_preco_final_caixa;1443.1", "03g #checksum"
    VerificarIgual linhas(18), "codigo;descricao;grupo;qtd_padrao;peso_kg;codigo_barras;ipi;cbs_ibs;icms_st;" & _
                               "preco_nf_caixa;preco_nf_unitario;preco_final_caixa;preco_final_unitario", _
                               "03h cabecalho do layout 2: com ipi e cbs_ibs, preco_nf_*"
    VerificarIgual linhas(19), "NC0101;" & Cit("Detergente 500 ml") & ";Limpeza;12;6.2;" & Cit("07891234567895") & _
                               ";0;0.087921;0;1316.23;109.69;1443.1;120.26", "03i linha do layout 2, igual ao exemplo da spec"
    Verificar InStr(1, ";" & linhas(18) & ";", ";cbs;", vbBinaryCompare) = 0 And InStr(1, ";" & linhas(18) & ";", ";ibs;", vbBinaryCompare) = 0 _
              And InStr(1, linhas(18), "preco_sem_cbs_ibs", vbBinaryCompare) = 0 And InStr(1, linhas(18), "preco_base", vbBinaryCompare) = 0, _
              "03j sem cbs, ibs, preco_sem_cbs_ibs_* nem preco_base_*"

    ' #versao ausente vale 1
    meta.Remove "versao"
    texto = PriceTable_SerializarCsv(meta, LinhasLayout1(), 2)
    linhas = Split(texto, vbCrLf)
    VerificarIgual linhas(0), "#versao;1", "03k #versao ausente grava o layout 1"
End Sub

' ------------------------------------------------------------------------------
' Teste 4: escape de campos e formato numérico invariante (RF-05, Critério 3)
' ------------------------------------------------------------------------------
Private Sub Test_04_EscapeEFormatoDosCampos()
    Dim meta As Object
    Dim m() As Variant
    Dim lin As Variant
    Dim texto As String
    Dim esperado As String

    Set meta = MetaSintetica("1")

    ' Campos com ; e aspas; 1234.5 sem separador de milhar nem virgula; zeros e
    ' fracoes pequenas sem notacao cientifica; precos arredondados a 2 casas.
    ReDim m(1 To 1, 1 To 14)
    m(1, 1) = "NC;1"
    m(1, 2) = "Linha " & Chr$(34) & "A" & Chr$(34)
    m(1, 3) = "Grupo;X"
    m(1, 4) = 1234.5
    m(1, 5) = 0.5
    m(1, 6) = "0123"
    m(1, 7) = 0.000792
    m(1, 8) = 0.0000001
    m(1, 9) = 98.4049
    m(1, 10) = 98.4051
    m(1, 11) = 1234567.891
    m(1, 12) = -0.5
    lin = m
    texto = PriceTable_SerializarCsv(meta, lin, 1)
    esperado = Cit("NC;1") & ";" & Cit("Linha " & Chr$(34) & "A" & Chr$(34)) & ";" & Cit("Grupo;X") & _
               ";1234.5;0.5;" & Cit("0123") & ";0.000792;0.0000001;98.4;98.41;1234567.89;-0.5"
    VerificarIgual LinhaDoCsv(texto, 1), esperado, "04a escape de ; e aspas, numeros invariantes e Round(x, 2)"

    ' Vazio, Null, erro de celula, texto e Boolean viram campo vazio (nunca 0)
    ReDim m(1 To 1, 1 To 14)
    m(1, 1) = "X"
    m(1, 2) = Empty
    m(1, 3) = Null
    m(1, 4) = Empty
    m(1, 5) = "abc"
    m(1, 6) = Empty
    m(1, 7) = CVErr(2007)
    m(1, 8) = Null
    m(1, 9) = Empty
    m(1, 10) = "abc"
    m(1, 11) = True
    m(1, 12) = 0
    lin = m
    texto = PriceTable_SerializarCsv(meta, lin, 1)
    esperado = Join(Array("X", Cit(""), "", "", "", Cit(""), "", "", "", "", "", "0"), ";")
    VerificarIgual LinhaDoCsv(texto, 1), esperado, "04b vazio e nao numerico viram campo vazio; 0 continua 0"

    ' Numeros dentro de colunas de texto saem em formato invariante
    ReDim m(1 To 1, 1 To 14)
    m(1, 1) = 12345
    m(1, 3) = 7891234567895#
    lin = m
    texto = PriceTable_SerializarCsv(meta, lin, 1)
    Verificar Left$(LinhaDoCsv(texto, 1), 6) = "12345;", "04c codigo numerico vira texto sem formatacao regional"
    Verificar InStr(1, LinhaDoCsv(texto, 1), ";7891234567895;", vbBinaryCompare) > 0, "04d grupo numerico longo sem notacao cientifica"

    ' Metadado com ; e quebra de linha: entre aspas, em uma linha so
    meta("usuario") = "ana;maria"
    meta("pacote_custos") = "linha1" & vbCrLf & "linha2"
    texto = PriceTable_SerializarCsv(meta, lin, 1)
    Verificar InStr(1, texto, "#usuario;" & Cit("ana;maria") & vbCrLf, vbBinaryCompare) > 0, "04e metadado com ; fica entre aspas"
    Verificar InStr(1, texto, "#pacote_custos;linha1 linha2" & vbCrLf, vbBinaryCompare) > 0, "04f quebra de linha em metadado vira espaco"
End Sub

' ------------------------------------------------------------------------------
' Teste 5: sigilo comercial (Critério 6)
' ------------------------------------------------------------------------------
Private Sub Test_05_SigiloComercial()
    Dim texto As String
    Dim cab As String
    Dim palavras As Variant
    Dim p As Variant
    Dim layout As Long
    Dim achou As Long
    Dim lin As Variant

    For layout = 1 To 2
        If layout = 1 Then
            lin = LinhasLayout1()
            texto = PriceTable_SerializarCsv(MetaSintetica("1"), lin, 2)
        Else
            lin = LinhasLayout2()
            texto = PriceTable_SerializarCsv(MetaSintetica("2"), lin, 1)
        End If
        cab = LCase$(LinhaDoCsv(texto, 0))
        achou = 0
        palavras = Array("custo", "frete", "acordo", "comissao", "outros", "margem")
        For Each p In palavras
            If InStr(1, cab, CStr(p), vbBinaryCompare) > 0 Then achou = achou + 1
        Next p
        VerificarIgual achou, 0, "05" & Chr$(96 + layout) & " cabecalho do layout " & layout & _
                                 " sem colunas de custo, frete, acordo, comissao, outros e margem"
    Next layout

    ' O catalogo nao existe neste lote; as 21 colunas dele serao conferidas no lote 2.
    ' Aqui, as colunas do arquivo sao exatamente as do contrato (12 e 13 colunas).
    VerificarIgual UBound(Split(LinhaDoCsv(PriceTable_SerializarCsv(MetaSintetica("1"), LinhasLayout1(), 2), 0), ";")), 11, "05c layout 1 tem 12 colunas"
    VerificarIgual UBound(Split(LinhaDoCsv(PriceTable_SerializarCsv(MetaSintetica("2"), LinhasLayout2(), 1), 0), ";")), 12, "05d layout 2 tem 13 colunas"
End Sub

' ------------------------------------------------------------------------------
' Teste 6: checksum do preço final da caixa (Critério 4)
' ------------------------------------------------------------------------------
Private Sub Test_06_Checksum()
    Dim lin As Variant
    Dim m() As Variant
    Dim vazio As Variant

    lin = LinhasLayout1()
    VerificarAprox PriceTable_ChecksumPrecoFinalCaixa(lin, 2), 225.5, "06a soma das duas linhas"
    VerificarAprox PriceTable_ChecksumPrecoFinalCaixa(lin, 1), 112.75, "06b so a primeira linha"
    VerificarAprox PriceTable_ChecksumPrecoFinalCaixa(lin, 0), 0, "06c zero linhas = 0"
    VerificarAprox PriceTable_ChecksumPrecoFinalCaixa(lin, 5), 225.5, "06d qtdLinhas maior que a matriz e limitada a ela"
    VerificarAprox PriceTable_ChecksumPrecoFinalCaixa(vazio, 3), 0, "06e linhas Empty = 0"

    m = lin
    m(2, 11) = "x"
    lin = m
    VerificarAprox PriceTable_ChecksumPrecoFinalCaixa(lin, 2), 112.75, "06f preco nao numerico nao entra na soma"
    m(2, 11) = Empty
    lin = m
    VerificarAprox PriceTable_ChecksumPrecoFinalCaixa(lin, 2), 112.75, "06g preco vazio nao entra na soma"

    ' Soma de 0.1 + 0.2 + 0.3 (0.6000000000000001 em ponto flutuante) arredondada a 2 casas
    ReDim m(1 To 3, 1 To 14)
    m(1, 11) = 0.1: m(2, 11) = 0.2: m(3, 11) = 0.3
    lin = m
    VerificarAprox PriceTable_ChecksumPrecoFinalCaixa(lin, 3), 0.6, "06h Round(soma, 2) limpa o ruido de ponto flutuante"

    ' Cada valor entra ja arredondado a 2 casas (como sera lido do arquivo)
    ReDim m(1 To 2, 1 To 14)
    m(1, 11) = 10.004: m(2, 11) = 10.004
    lin = m
    VerificarAprox PriceTable_ChecksumPrecoFinalCaixa(lin, 2), 20, "06i cada preco e arredondado antes de somar"
End Sub

' ------------------------------------------------------------------------------
' Teste 7: serialização nos casos limite
' ------------------------------------------------------------------------------
Private Sub Test_07_SerializarCasosLimite()
    Dim meta As Object
    Dim vazio As Variant
    Dim lin As Variant
    Dim texto As String
    Dim linhas() As String
    Dim nulo As Object
    Dim m() As Variant

    Set meta = MetaSintetica("1")

    texto = PriceTable_SerializarCsv(meta, vazio, 0)
    linhas = Split(texto, vbCrLf)
    VerificarIgual linhas(15), "#registros;0", "07a zero registros"
    VerificarIgual linhas(16), "#checksum_preco_final_caixa;0", "07b checksum 0 sem registros"
    VerificarIgual UBound(linhas), 18, "07c so o cabecalho, sem linhas de dados"

    ' Metadados ausentes saem vazios
    Set meta = CreateObject("Scripting.Dictionary")
    meta.CompareMode = vbTextCompare
    meta("nome_tabela") = "So o nome"
    texto = PriceTable_SerializarCsv(meta, vazio, 0)
    linhas = Split(texto, vbCrLf)
    VerificarIgual linhas(0), "#versao;1", "07d #versao padrao"
    VerificarIgual linhas(1), "#nome_tabela;So o nome", "07e nome presente"
    VerificarIgual linhas(2), "#numero_tabela;", "07f chave ausente sai vazia"

    ' Erros
    Set meta = MetaSintetica("3")
    VerificarIgual ErroAoSerializar(meta, vazio, 0), vbObjectError + 1111, "07g #versao 3 dispara 1111"
    Set meta = MetaSintetica("1")
    VerificarIgual ErroAoSerializar(nulo, vazio, 0), 5, "07h meta Nothing dispara erro 5"
    lin = LinhasLayout1()
    VerificarIgual ErroAoSerializar(meta, lin, 3), 5, "07i qtdLinhas maior que a matriz dispara erro 5"
    VerificarIgual ErroAoSerializar(meta, vazio, 2), 5, "07j linhas que nao sao matriz disparam erro 5"
    ReDim m(1 To 2, 1 To 11)
    lin = m
    VerificarIgual ErroAoSerializar(meta, lin, 2), 5, "07k matriz com menos de 12 colunas dispara erro 5"
    ReDim m(1 To 2, 1 To 12)
    lin = m
    VerificarIgual ErroAoSerializar(meta, lin, 2), 0, "07l o layout 1 aceita matriz de 12 colunas"
    Set meta = MetaSintetica("2")
    VerificarIgual ErroAoSerializar(meta, lin, 2), 5, "07m o layout 2 exige 14 colunas"
End Sub

' ------------------------------------------------------------------------------
' Teste 8: decompor nome de arquivo (RF-03, RF-10, RF-12)
' ------------------------------------------------------------------------------
Private Sub Test_08_DecomporNomeArquivo()
    Dim nome As String
    Dim numero As String
    Dim m As Date
    Dim esperado As Date
    Dim ok As Boolean
    Dim invalidos As Variant
    Dim item As Variant
    Dim aceitos As Long

    esperado = Momento(2026, 11, 25, 14, 32, 7)

    ok = PriceTable_DecomporNomeArquivo("Tabela Varejo SP_12_2026-11-25_143207.csv", nome, numero, m)
    Verificar ok, "08a nome valido"
    VerificarIgual nome, "Tabela Varejo SP", "08b nome"
    VerificarIgual numero, "12", "08c numero"
    VerificarAprox CDbl(m), CDbl(esperado), "08d data e hora"

    ok = PriceTable_DecomporNomeArquivo("Tabela Varejo SP_12_2026-11-25_143207-2.csv", nome, numero, m)
    Verificar ok, "08e sufixo -2 aceito"
    VerificarAprox CDbl(m), CDbl(esperado), "08f o sufixo nao muda a data e hora"
    ok = PriceTable_DecomporNomeArquivo("Tabela Varejo SP_12_2026-11-25_143207-13.csv", nome, numero, m)
    Verificar ok, "08g sufixo -13 aceito"

    ok = PriceTable_DecomporNomeArquivo("T_1002_2026-11-25_143207.CSV", nome, numero, m)
    Verificar ok, "08h extensao .CSV em maiusculas aceita"

    ok = PriceTable_DecomporNomeArquivo(T_DemaisRegioes() & "_1002_2026-11-25_143207.csv", nome, numero, m)
    Verificar ok And nome = T_DemaisRegioes(), "08i nome com acento"

    ok = PriceTable_DecomporNomeArquivo("Tabela 28001 - EX-FOB_28001_2026-11-25_143207.csv", nome, numero, m)
    Verificar ok And nome = "Tabela 28001 - EX-FOB", "08j nome com hifens e espacos"

    ' Ida e volta com o montador (o nome sai sanitizado)
    ok = PriceTable_DecomporNomeArquivo(PriceTable_MontarNomeArquivo("A/B_C", "12", esperado), nome, numero, m)
    Verificar ok And nome = "A-B-C" And numero = "12", "08k ida e volta: MontarNomeArquivo -> DecomporNomeArquivo"
    VerificarAprox CDbl(m), CDbl(esperado), "08l ida e volta: data e hora"

    invalidos = Array("lixo.csv", ".csv", "T_1002_2026-11-25.csv", "T_1002_2026-13-45_143207.csv", _
                      "T_1002_2026-11-25_250000.csv", "T_1002_2026-11-25_146007.csv", "T_1002_2026-02-30_101010.csv", _
                      "T_1002_2026-11-25_14320.csv", "T_1002_2026-11-25_143207-.csv", "T_1002_2026-11-25_143207-a.csv", _
                      "_1002_2026-11-25_143207.csv", "T__2026-11-25_143207.csv", "a_b_c_2026-11-25_143207.csv", _
                      "T_1002_2026-11-25_143207.txt", "T_1002_2026-11-25_143207.csv.bak", "T_1002_26-11-25_143207.csv", _
                      "T_1002_2026/11/25_143207.csv", "T_1002_1899-12-31_143207.csv")
    For Each item In invalidos
        If PriceTable_DecomporNomeArquivo(CStr(item), nome, numero, m) Then
            aceitos = aceitos + 1
            TstLog "    aceito indevidamente: " & CStr(item)
        End If
    Next item
    VerificarIgual aceitos, 0, "08m nomes fora do padrao ou com data/hora invalida sao recusados"

    ok = PriceTable_DecomporNomeArquivo("lixo.csv", nome, numero, m)
    Verificar Len(nome) = 0 And Len(numero) = 0 And m = 0, "08n saidas zeradas quando o nome e invalido"
End Sub

' ------------------------------------------------------------------------------
' Teste 9: pasta sob demanda, nome livre e varredura (RF-02, RF-03, RF-10)
' ------------------------------------------------------------------------------
Private Sub Test_09_PastaENomeLivre()
    Dim pasta As String
    Dim nomeBase As String
    Dim n1 As String, n2 As String, n3 As String
    Dim itens As Collection
    Dim item As Variant
    Dim achados As String
    Dim momentoBase As Date

    pasta = m_Pasta & m_Sep & ".csv"

    ' Critério 1 (parte pura): pasta ausente e criada; presente nao da erro
    Verificar Not PastaExisteT(pasta), "09a a pasta .csv ainda nao existe"
    VerificarIgual ErroAoGarantirPasta(pasta), 0, "09b GarantirPasta cria a pasta sem erro"
    Verificar PastaExisteT(pasta), "09c a pasta .csv foi criada"
    VerificarIgual ErroAoGarantirPasta(pasta), 0, "09d com a pasta presente, GarantirPasta nao da erro"
    VerificarIgual ErroAoGarantirPasta(pasta & m_Sep), 0, "09e separador no fim e aceito"
    Verificar ErroAoGarantirPasta(vbNullString) = vbObjectError + 1104, "09f caminho vazio dispara 1104"

    ' Uma pasta que nao da para criar (pai inexistente) dispara 1104 com o caminho
    VerificarIgual ErroAoGarantirPasta(m_Pasta & m_Sep & "nao_existe" & m_Sep & "filha"), vbObjectError + 1104, "09g pai inexistente dispara 1104"
    Verificar InStr(1, m_UltimaDescricao, "nao_existe", vbBinaryCompare) > 0, "09h a mensagem traz o caminho"

    ' Critério 2: nome unico, nada sobrescrito
    momentoBase = Momento(2026, 11, 25, 14, 32, 7)
    nomeBase = PriceTable_MontarNomeArquivo("Tabela", "12", momentoBase)
    n1 = PriceTable_ResolverNomeLivre(pasta, m_Sep, nomeBase)
    VerificarIgual n1, "Tabela_12_2026-11-25_143207.csv", "09i nome livre devolve o proprio nome"
    CriarArquivoVazio pasta & m_Sep & n1

    n2 = PriceTable_ResolverNomeLivre(pasta, m_Sep, nomeBase)
    VerificarIgual n2, "Tabela_12_2026-11-25_143207-2.csv", "09j mesmo segundo: sufixo -2 no bloco da hora"
    CriarArquivoVazio pasta & m_Sep & n2

    n3 = PriceTable_ResolverNomeLivre(pasta & m_Sep, m_Sep, nomeBase)
    VerificarIgual n3, "Tabela_12_2026-11-25_143207-3.csv", "09k terceiro: sufixo -3 (pasta com separador no fim)"
    CriarArquivoVazio pasta & m_Sep & n3
    VerificarIgual PriceTable_ResolverNomeLivre(pasta, m_Sep, nomeBase), "Tabela_12_2026-11-25_143207-4.csv", "09l quarto: sufixo -4"

    ' Se o -2 for apagado, ele volta a ficar livre
    Kill pasta & m_Sep & n2
    VerificarIgual PriceTable_ResolverNomeLivre(pasta, m_Sep, nomeBase), n2, "09m um nome liberado e reaproveitado"
    CriarArquivoVazio pasta & m_Sep & n2

    ' Nome com / : e _ gera arquivo valido no Windows (cria de fato)
    n1 = PriceTable_ResolverNomeLivre(pasta, m_Sep, PriceTable_MontarNomeArquivo("A/B:C_D", "12_3", momentoBase))
    CriarArquivoVazio pasta & m_Sep & n1
    Verificar ArquivoExisteT(pasta & m_Sep & n1), "09n nome com / : e _ criado no disco"

    ' Varredura: so os nomes validos
    CriarArquivoVazio pasta & m_Sep & "lixo.csv"
    CriarArquivoVazio pasta & m_Sep & "outro.txt"
    CriarArquivoVazio pasta & m_Sep & "T_1002_2026-13-45_143207.csv"
    Set itens = PriceTable_ListarArquivosValidos(pasta, m_Sep)
    VerificarIgual itens.Count, 4, "09o varredura devolve so os 4 nomes validos (3 de Tabela_12 + o de A-B-C-D)"
    For Each item In itens
        achados = achados & "|" & item(1) & "_" & item(2)
        If Left$(CStr(item(0)), Len(pasta)) <> pasta Then achados = achados & "!caminho"
        If Not ArquivoExisteT(CStr(item(0))) Then achados = achados & "!inexistente"
    Next item
    Verificar InStr(1, achados, "|Tabela_12", vbBinaryCompare) > 0 And InStr(1, achados, "|A-B-C-D_12-3", vbBinaryCompare) > 0 _
              And InStr(1, achados, "!", vbBinaryCompare) = 0, "09p itens com caminho completo, nome e numero"
    Verificar InStr(1, achados, "lixo", vbTextCompare) = 0, "09q lixo.csv ignorado"

    Set itens = PriceTable_ListarArquivosValidos(pasta & m_Sep, m_Sep)
    VerificarIgual itens.Count, 4, "09r pasta com separador no fim"
    Set itens = PriceTable_ListarArquivosValidos(m_Pasta & m_Sep & "nao_existe", m_Sep)
    VerificarIgual itens.Count, 0, "09s pasta inexistente devolve Collection vazia, sem erro"
    Set itens = PriceTable_ListarArquivosValidos(vbNullString, m_Sep)
    VerificarIgual itens.Count, 0, "09t pasta vazia devolve Collection vazia"
End Sub

' ------------------------------------------------------------------------------
' Teste 10: gravação UTF-8 (RF-05, Output Contract 01)
' ------------------------------------------------------------------------------
Private Sub Test_10_GravarUtf8()
    Dim caminhoArq As String
    Dim texto As String
    Dim b As Variant
    Dim i As Long
    Dim temCrLf As Boolean
    Dim tamAntes As Long

    If Not m_TemAdo Then PularSemAdo "10 gravacao UTF-8": Exit Sub

    texto = PriceTable_SerializarCsv(MetaSintetica("1"), LinhasLayout1(), 2)
    caminhoArq = NovoCaminho("gravar")
    VerificarIgual ErroAoGravar(caminhoArq, texto), 0, "10a gravacao sem erro"
    Verificar ArquivoExisteT(caminhoArq), "10b arquivo criado"

    b = LerBytes(caminhoArq)
    Verificar UBound(b) >= 2, "10c arquivo com pelo menos 3 bytes"
    Verificar b(0) = &HEF And b(1) = &HBB And b(2) = &HBF, "10d BOM UTF-8 (EF BB BF) no inicio"
    Verificar b(3) = Asc("#") And b(4) = Asc("v"), "10e logo depois do BOM vem o texto (#v...)"

    For i = 0 To UBound(b) - 1
        If b(i) = 13 And b(i + 1) = 10 Then temCrLf = True: Exit For
    Next i
    Verificar temCrLf, "10f quebras de linha CRLF gravadas"

    ' acento em UTF-8: "a" com til = C3 A3 (e nao E3, que seria Windows-1252)
    For i = 0 To UBound(b) - 1
        If b(i) = &HC3 And b(i + 1) = &HA3 Then Exit For
    Next i
    Verificar i < UBound(b), "10g 'a' com til gravado em UTF-8 (C3 A3), de #uf_destino;Sao Paulo"

    ' Nunca sobrescreve: segunda gravacao no mesmo caminho falha e preserva o arquivo
    tamAntes = FileLen(caminhoArq)
    VerificarIgual ErroAoGravar(caminhoArq, "outro texto qualquer"), vbObjectError + 1104, "10h arquivo existente nao e sobrescrito (1104)"
    VerificarIgual FileLen(caminhoArq), tamAntes, "10i o arquivo continua com o mesmo tamanho"
    Verificar InStr(1, m_UltimaDescricao, caminhoArq, vbTextCompare) > 0, "10j a mensagem do 1104 traz o caminho completo"

    ' Pasta inexistente
    VerificarIgual ErroAoGravar(m_Pasta & m_Sep & "nao_existe" & m_Sep & "x.csv", "texto"), vbObjectError + 1104, "10k pasta inexistente dispara 1104"

    ' Texto vazio grava so o BOM
    caminhoArq = NovoCaminho("vazio")
    VerificarIgual ErroAoGravar(caminhoArq, vbNullString), 0, "10l texto vazio grava sem erro"
    VerificarIgual FileLen(caminhoArq), 3, "10m arquivo vazio = so o BOM (3 bytes)"
End Sub

' ------------------------------------------------------------------------------
' Teste 11: ida e volta do layout 1, 2.000 linhas (Critérios 3, 4, 5 e 9)
' ------------------------------------------------------------------------------
Private Sub Test_11_IdaEVoltaLayout1()
    Const N As Long = 2000
    Dim meta As Object
    Dim lin As Variant
    Dim texto As String
    Dim caminhoArq As String
    Dim lidoMeta As Object
    Dim regs As Variant
    Dim qtd As Long
    Dim i As Long, c As Long
    Dim fTexto As Long, fNum As Long, fPreco As Long, fVazio As Long
    Dim somaEsperada As Double
    Dim chave As Variant
    Dim fMeta As Long
    Dim esperado As Double
    Dim t0 As Double
    Dim dur As Double

    If Not m_TemAdo Then PularSemAdo "11 ida e volta (layout 1)": Exit Sub

    Set meta = MetaSintetica("1")
    lin = LinhasSinteticas(N, 1)
    texto = PriceTable_SerializarCsv(meta, lin, N)
    caminhoArq = GravarNovo("ida_volta_v1", texto)

    t0 = Timer
    qtd = PriceTable_LerCsv(caminhoArq, lidoMeta, regs)
    dur = Timer - t0
    If dur < 0 Then dur = dur + 86400#
    TstLog " [PERF] leitura de " & N & " linhas: " & Format$(dur, "0.000") & " s"

    VerificarIgual qtd, N, "11a PriceTable_LerCsv devolve a quantidade de registros"
    VerificarIgual UBound(regs, 1), N, "11b matriz com N linhas"
    VerificarIgual UBound(regs, 2), 14, "11c matriz com 14 posicoes"
    VerificarIgual LBound(regs, 1), 1, "11d base 1 nas linhas"
    VerificarIgual lidoMeta("registros"), CStr(N), "11e #registros = numero de linhas (Criterio 5)"

    For i = 1 To N
        ' textos (posicoes 1, 2, 3 e 6), exatos
        For c = 1 To 3
            If CStr(regs(i, c)) <> CStr(lin(i, c)) Then fTexto = fTexto + 1
        Next c
        If CStr(regs(i, 6)) <> CStr(lin(i, 6)) Then fTexto = fTexto + 1
        ' numeros sem arredondamento (4, 5, 7 e 8)
        For c = 4 To 8
            If IsEmpty(lin(i, c)) Then
                If Not IsEmpty(regs(i, c)) Then fVazio = fVazio + 1
            ElseIf IsEmpty(regs(i, c)) Then
                fVazio = fVazio + 1
            ElseIf Abs(CDbl(regs(i, c)) - CDbl(lin(i, c))) > 0.000000001 Then
                fNum = fNum + 1
            End If
        Next c
        ' precos (9 a 12): |P_csv - Round(P_tab, 2)| < 0,005
        For c = 9 To 12
            If IsEmpty(lin(i, c)) Then
                If Not IsEmpty(regs(i, c)) Then fVazio = fVazio + 1
            ElseIf IsEmpty(regs(i, c)) Then
                fVazio = fVazio + 1
            ElseIf Abs(CDbl(regs(i, c)) - Round(CDbl(lin(i, c)), 2)) >= 0.005 Then
                fPreco = fPreco + 1
            End If
        Next c
        If Not IsEmpty(regs(i, 13)) Or Not IsEmpty(regs(i, 14)) Then fVazio = fVazio + 1
        If Not IsEmpty(lin(i, 11)) Then somaEsperada = somaEsperada + Round(CDbl(lin(i, 11)), 2)
    Next i
    VerificarIgual fTexto, 0, "11f textos identicos (descricao com ; e aspas, codigo de barras com zeros)"
    VerificarIgual fNum, 0, "11g quantidade, peso, IPI e ICMS ST identicos"
    VerificarIgual fPreco, 0, "11h todo preco dentro de 0,005 de Round(P, 2) (Criterio 3)"
    VerificarIgual fVazio, 0, "11i campos vazios voltam como Empty, nunca 0; posicoes 13 e 14 Empty"

    Verificar VarType(regs(1, 1)) = vbString And VarType(regs(1, 6)) = vbString, "11j textos voltam como String"
    Verificar VarType(regs(1, 4)) = vbDouble And VarType(regs(1, 11)) = vbDouble, "11k numeros voltam como Double"
    VerificarIgual regs(1, 6), "0789" & Right$("0000000000" & "1", 10), "11l codigo de barras preserva os zeros a esquerda"
    VerificarIgual regs(10, 2), "Pote ""G"" ; tampa 10", "11m descricao com ; e aspas intacta"
    VerificarVazio regs(50, 12), "11n preco unitario final vazio da linha 50"
    VerificarVazio regs(77, 7), "11o IPI vazio da linha 77"

    esperado = Round(somaEsperada, 2)
    VerificarAprox Val(CStr(lidoMeta("checksum_preco_final_caixa"))), esperado, "11p checksum gravado = Round(soma dos precos finais da caixa, 2) (Criterio 4)"

    For Each chave In meta.Keys
        If CStr(chave) <> "versao" Then
            If CStr(lidoMeta(CStr(chave))) <> CStr(meta(chave)) Then
                fMeta = fMeta + 1
                TstLog "    metadado diferente: " & CStr(chave)
            End If
        End If
    Next chave
    VerificarIgual fMeta, 0, "11q metadados identicos aos gravados (Criterio 9)"
    VerificarIgual lidoMeta("versao"), "1", "11r #versao lida"
    VerificarIgual lidoMeta("municipio_ibge"), vbNullString, "11s #municipio_ibge ausente no layout 1 volta vazio"
End Sub

' ------------------------------------------------------------------------------
' Teste 12: ida e volta do layout 2 (RF-04B, Critério 6E)
' ------------------------------------------------------------------------------
Private Sub Test_12_IdaEVoltaLayout2()
    Const N As Long = 200
    Dim meta As Object
    Dim lin As Variant
    Dim texto As String
    Dim caminhoArq As String
    Dim lidoMeta As Object
    Dim regs As Variant
    Dim qtd As Long
    Dim i As Long, c As Long
    Dim falhas As Long

    If Not m_TemAdo Then PularSemAdo "12 ida e volta (layout 2)": Exit Sub

    Set meta = MetaSintetica("2")
    meta("municipio_ibge") = "4106902"
    lin = LinhasSinteticas(N, 2)
    texto = PriceTable_SerializarCsv(meta, lin, N)
    caminhoArq = GravarNovo("ida_volta_v2", texto)

    qtd = PriceTable_LerCsv(caminhoArq, lidoMeta, regs)
    VerificarIgual qtd, N, "12a quantidade de registros"
    VerificarIgual lidoMeta("versao"), "2", "12b #versao;2"
    VerificarIgual lidoMeta("regime"), "RTC_2027", "12c #regime;RTC_2027"
    VerificarIgual lidoMeta("data_vigencia"), "2027-01-01", "12d #data_vigencia"
    VerificarIgual lidoMeta("municipio_ibge"), "4106902", "12e #municipio_ibge"

    VerificarAprox CDbl(regs(1, 7)), 0.05, "12f posicao 7 = ipi no layout 2"
    VerificarAprox CDbl(regs(1, 13)), 0.087921, "12g posicao 13 = cbs_ibs"
    VerificarVazio regs(1, 14), "12h posicao 14 (reservada) no layout 2"
    VerificarAprox CDbl(regs(1, 9)), Round(CDbl(lin(1, 9)), 2), "12i posicao 9 = preco NF caixa"
    VerificarAprox CDbl(regs(1, 10)), Round(CDbl(lin(1, 10)), 2), "12j posicao 10 = preco NF unitario"
    VerificarAprox CDbl(regs(1, 11)), Round(CDbl(lin(1, 11)), 2), "12k posicao 11 = preco final caixa"
    VerificarAprox CDbl(regs(1, 12)), Round(CDbl(lin(1, 12)), 2), "12l posicao 12 = preco final unitario"
    VerificarAprox CDbl(regs(1, 8)), 0, "12m posicao 8 = icms_st"

    For i = 1 To N
        For c = 9 To 12
            If IsEmpty(lin(i, c)) Then
                If Not IsEmpty(regs(i, c)) Then falhas = falhas + 1
            ElseIf Abs(CDbl(regs(i, c)) - Round(CDbl(lin(i, c)), 2)) >= 0.005 Then
                falhas = falhas + 1
            End If
        Next c
        If i Mod 77 = 0 Then
            If Not IsEmpty(regs(i, 7)) Then falhas = falhas + 1
        ElseIf Abs(CDbl(regs(i, 7)) - 0.05) > 0.000000001 Then
            falhas = falhas + 1
        End If
        If Abs(CDbl(regs(i, 13)) - 0.087921) > 0.000000001 Then falhas = falhas + 1
        If Not IsEmpty(regs(i, 14)) Then falhas = falhas + 1
    Next i
    VerificarIgual falhas, 0, "12n todas as linhas do layout 2 conferem (Criterio 3, K do layout 2)"
End Sub

' ------------------------------------------------------------------------------
' Teste 13: erros de leitura 1111 a 1114 (Input Contract 02, Critério 4)
' ------------------------------------------------------------------------------
Private Sub Test_13_ErrosDeLeitura()
    Dim texto As String
    Dim ruim As String
    Dim linhas() As String
    Dim caminhoArq As String
    Dim lidoMeta As Object
    Dim regs As Variant
    Dim n As Long

    If Not m_TemAdo Then PularSemAdo "13 erros de leitura": Exit Sub

    texto = PriceTable_SerializarCsv(MetaSintetica("1"), LinhasLayout1(), 2)

    ' arquivo integro le sem erro (controle)
    caminhoArq = GravarNovo("integro", texto)
    VerificarIgual ErroAoLer(caminhoArq), 0, "13a arquivo integro le sem erro"

    ' 1113: inexistente
    VerificarIgual ErroAoLer(Caminho("nao_existe.csv")), vbObjectError + 1113, "13b arquivo inexistente dispara 1113"
    Verificar InStr(1, m_UltimaDescricao, "nao_existe.csv", vbBinaryCompare) > 0, "13c a mensagem traz o caminho"
    VerificarIgual ErroAoLerMeta(Caminho("nao_existe.csv")), vbObjectError + 1113, "13d LerMetadados tambem dispara 1113"

    ' 1111: #versao 3, #versao ausente, coluna ausente, sem cabecalho, arquivo vazio
    ruim = Replace(texto, "#versao;1", "#versao;3", 1, 1)
    caminhoArq = GravarNovo("versao3", ruim)
    VerificarIgual ErroAoLer(caminhoArq), vbObjectError + 1111, "13e #versao;3 dispara 1111 (Criterio 6E)"
    VerificarIgual ErroAoLerMeta(caminhoArq), vbObjectError + 1111, "13f LerMetadados tambem recusa a #versao;3"

    ruim = Replace(texto, "#versao;1" & vbCrLf, vbNullString, 1, 1)
    caminhoArq = GravarNovo("semversao", ruim)
    VerificarIgual ErroAoLer(caminhoArq), vbObjectError + 1111, "13g #versao ausente dispara 1111"

    ruim = Replace(texto, ";grupo;", ";categoria;", 1, 1)
    caminhoArq = GravarNovo("semcoluna", ruim)
    VerificarIgual ErroAoLer(caminhoArq), vbObjectError + 1111, "13h coluna obrigatoria ausente dispara 1111"
    Verificar InStr(1, m_UltimaDescricao, "grupo", vbBinaryCompare) > 0, "13i a mensagem informa a coluna"

    ruim = Replace(texto, "#registros;2" & vbCrLf, vbNullString, 1, 1)
    caminhoArq = GravarNovo("semregistros", ruim)
    VerificarIgual ErroAoLer(caminhoArq), vbObjectError + 1111, "13j #registros ausente dispara 1111"

    linhas = Split(texto, vbCrLf)
    ruim = Join(Array(linhas(0), linhas(1), linhas(2)), vbCrLf) & vbCrLf
    caminhoArq = GravarNovo("semcabecalho", ruim)
    VerificarIgual ErroAoLer(caminhoArq), vbObjectError + 1111, "13k so metadados, sem cabecalho, dispara 1111"

    caminhoArq = GravarNovo("vazio2", vbNullString)
    VerificarIgual ErroAoLer(caminhoArq), vbObjectError + 1111, "13l arquivo vazio dispara 1111"
    VerificarIgual ErroAoLerMeta(caminhoArq), vbObjectError + 1111, "13m LerMetadados de arquivo vazio dispara 1111"

    ' 1112: campos a menos, valor numerico invalido, aspas abertas
    linhas = Split(texto, vbCrLf)
    linhas(18) = Left$(linhas(18), InStrRev(linhas(18), ";") - 1)
    ruim = Join(linhas, vbCrLf)
    caminhoArq = GravarNovo("campos", ruim)
    VerificarIgual ErroAoLer(caminhoArq), vbObjectError + 1112, "13n linha com campo a menos dispara 1112"
    Verificar InStr(1, m_UltimaDescricao, "Linha 19 ", vbBinaryCompare) > 0, "13o a mensagem informa a linha (19)"

    ruim = Replace(texto, "112.75;9.4", "abc;9.4", 1, 1)
    caminhoArq = GravarNovo("numerico", ruim)
    VerificarIgual ErroAoLer(caminhoArq), vbObjectError + 1112, "13p valor numerico invalido dispara 1112"
    Verificar InStr(1, m_UltimaDescricao, "preco_final_caixa", vbBinaryCompare) > 0, "13q a mensagem informa a coluna"

    Verificar InStr(1, texto, "112,75", vbBinaryCompare) = 0, "13r o arquivo gerado nao usa virgula decimal"
    ruim = Replace(texto, "112.75;9.4", "112,75;9.4", 1, 1)
    caminhoArq = GravarNovo("virgula", ruim)
    VerificarIgual ErroAoLer(caminhoArq), vbObjectError + 1112, "13s virgula decimal no arquivo e recusada (formato invariante)"

    ruim = Replace(texto, Cit("Detergente 1 L"), Chr$(34) & "Detergente 1 L", 1, 1)
    caminhoArq = GravarNovo("aspas", ruim)
    VerificarIgual ErroAoLer(caminhoArq), vbObjectError + 1112, "13t aspas que nao fecham disparam 1112"

    ' 1114: checksum, preco e contagem adulterados
    ruim = Replace(texto, "#checksum_preco_final_caixa;225.5", "#checksum_preco_final_caixa;226.5", 1, 1)
    caminhoArq = GravarNovo("checksum", ruim)
    VerificarIgual ErroAoLer(caminhoArq), vbObjectError + 1114, "13u checksum adulterado dispara 1114 (Criterio 4)"

    ruim = Replace(texto, "112.75;9.4", "212.75;9.4", 1, 1)
    caminhoArq = GravarNovo("preco_editado", ruim)
    VerificarIgual ErroAoLer(caminhoArq), vbObjectError + 1114, "13v preco editado depois de gravado dispara 1114"

    ruim = Replace(texto, "#registros;2", "#registros;3", 1, 1)
    caminhoArq = GravarNovo("contagem", ruim)
    VerificarIgual ErroAoLer(caminhoArq), vbObjectError + 1114, "13w #registros diferente do numero de linhas dispara 1114"

    ' Dentro da tolerancia (< 0,01) o arquivo e aceito
    ruim = Replace(texto, "#checksum_preco_final_caixa;225.5", "#checksum_preco_final_caixa;225.504", 1, 1)
    caminhoArq = GravarNovo("tolerancia", ruim)
    VerificarIgual ErroAoLer(caminhoArq), 0, "13x diferenca de 0,004 no checksum esta dentro da tolerancia"

    ' Saidas zeradas quando a leitura falha (mesmo que tragam valores de antes)
    n = 0
    Set lidoMeta = MetaSintetica("1")
    regs = Array(1, 2, 3)
    On Error Resume Next
    n = PriceTable_LerCsv(Caminho("nao_existe.csv"), lidoMeta, regs)
    On Error GoTo 0
    Verificar lidoMeta Is Nothing And IsEmpty(regs) And n = 0, "13y em caso de erro, outMeta fica Nothing e outRegistros Empty"
End Sub

' ------------------------------------------------------------------------------
' Teste 14: leitura tolerante (versão 1.3, colunas fora de ordem, sem registros)
' ------------------------------------------------------------------------------
Private Sub Test_14_LeituraTolerante()
    Dim texto As String
    Dim v13 As String
    Dim caminhoArq As String
    Dim lidoMeta As Object
    Dim regs As Variant
    Dim qtd As Long
    Dim fora As String
    Dim vazio As Variant

    If Not m_TemAdo Then PularSemAdo "14 leitura tolerante": Exit Sub

    texto = PriceTable_SerializarCsv(MetaSintetica("1"), LinhasLayout1(), 2)

    ' Arquivo da versao 1.3: sem #regime e #data_vigencia (Criterio 6D)
    v13 = Replace(texto, "#regime;" & vbCrLf, vbNullString, 1, 1)
    v13 = Replace(v13, "#data_vigencia;2026-11-25" & vbCrLf, vbNullString, 1, 1)
    Verificar InStr(1, v13, "#regime", vbBinaryCompare) = 0 And InStr(1, v13, "#data_vigencia", vbBinaryCompare) = 0, "14a arquivo de teste sem #regime e #data_vigencia"
    caminhoArq = GravarNovo("v13", v13)
    qtd = PriceTable_LerCsv(caminhoArq, lidoMeta, regs)
    VerificarIgual qtd, 2, "14b arquivo da versao 1.3 e lido sem erro"
    Verificar lidoMeta.Exists("regime") And lidoMeta.Exists("data_vigencia") And lidoMeta.Exists("municipio_ibge") And lidoMeta.Exists("cotacao_dolar"), "14c campos ausentes existem em outMeta"
    VerificarIgual lidoMeta("regime"), vbNullString, "14d #regime ausente volta vazio"
    VerificarIgual lidoMeta("data_vigencia"), vbNullString, "14e #data_vigencia ausente volta vazio"

    ' Layout 1: posicoes 13 e 14 Empty (Criterio 6E)
    VerificarVazio regs(1, 13), "14f posicao 13 no layout 1"
    VerificarVazio regs(1, 14), "14g posicao 14 no layout 1"
    VerificarAprox CDbl(regs(1, 7)), 0.05, "14h posicao 7 = ipi no layout 1"

    ' Colunas fora de ordem, coluna desconhecida, sem BOM de linha final, letras mistas no cabecalho
    fora = "#versao;1" & vbCrLf & "#registros;1" & vbCrLf & "#checksum_preco_final_caixa;112.75" & vbCrLf & _
           "extra;Preco_Final_Caixa;CODIGO;descricao;grupo;qtd_padrao;peso_kg;codigo_barras;ipi;icms_st;" & _
           "preco_base_caixa;preco_base_unitario;preco_final_unitario" & vbCrLf & _
           "zzz;112.75;NC1;Desc;G1;12;6.2;0789;0.05;0;98.4;8.2;9.4"
    caminhoArq = GravarNovo("fora_de_ordem", fora)
    qtd = PriceTable_LerCsv(caminhoArq, lidoMeta, regs)
    VerificarIgual qtd, 1, "14i colunas fora de ordem e coluna extra: 1 registro"
    VerificarIgual regs(1, 1), "NC1", "14j codigo localizado pelo nome"
    VerificarIgual regs(1, 2), "Desc", "14k descricao localizada pelo nome"
    VerificarAprox CDbl(regs(1, 11)), 112.75, "14l preco_final_caixa localizado pelo nome"
    VerificarAprox CDbl(regs(1, 12)), 9.4, "14m preco_final_unitario localizado pelo nome"
    VerificarAprox CDbl(regs(1, 5)), 6.2, "14n peso_kg localizado pelo nome"

    ' Arquivo sem registros (so cabecalho): le 0 e outRegistros Empty
    caminhoArq = GravarNovo("sem_registros", PriceTable_SerializarCsv(MetaSintetica("1"), vazio, 0))
    qtd = PriceTable_LerCsv(caminhoArq, lidoMeta, regs)
    VerificarIgual qtd, 0, "14o arquivo sem registros devolve 0"
    VerificarVazio regs, "14p outRegistros"
    VerificarIgual lidoMeta("registros"), "0", "14q #registros;0"

    ' Linhas em branco e CRLF final extra sao ignorados
    caminhoArq = GravarNovo("em_branco", Replace(texto, vbCrLf & "NC0102;", vbCrLf & vbCrLf & "NC0102;", 1, 1) & vbCrLf & vbCrLf)
    VerificarIgual PriceTable_LerCsv(caminhoArq, lidoMeta, regs), 2, "14r linhas em branco sao ignoradas"

    ' Arquivo com quebras LF (reescrito por outro programa)
    caminhoArq = GravarNovo("so_lf", Replace(texto, vbCrLf, vbLf))
    VerificarIgual PriceTable_LerCsv(caminhoArq, lidoMeta, regs), 2, "14s arquivo com quebras LF e lido"
    VerificarIgual regs(2, 1), "NC0102", "14t segunda linha do arquivo LF"
End Sub

' ------------------------------------------------------------------------------
' Teste 15: leitura parcial dos metadados (Input Contract 02)
' ------------------------------------------------------------------------------
Private Sub Test_15_LerMetadadosParcial()
    Dim texto As String
    Dim lixo As String
    Dim caminhoArq As String
    Dim meta As Object
    Dim t0 As Double
    Dim dur As Double

    If Not m_TemAdo Then PularSemAdo "15 leitura parcial dos metadados": Exit Sub

    texto = PriceTable_SerializarCsv(MetaSintetica("1"), LinhasLayout1(), 2)
    caminhoArq = GravarNovo("meta_ok", texto)
    Set meta = PriceTable_LerMetadados(caminhoArq)
    VerificarIgual meta("versao"), "1", "15a #versao"
    VerificarIgual meta("nome_tabela"), T_DemaisRegioes(), "15b #nome_tabela com acento"
    VerificarIgual meta("numero_tabela"), "1002", "15c #numero_tabela"
    VerificarIgual meta("tipo_frete"), "CIF", "15d #tipo_frete"
    VerificarIgual meta("revisao"), "REV1", "15e #revisao"
    VerificarIgual meta("demonstrativo"), "1002 - PR - " & T_DemaisRegioes() & " - REV1.xlsm", "15f #demonstrativo"
    VerificarIgual meta("registros"), "2", "15g #registros"
    VerificarIgual meta("checksum_preco_final_caixa"), "225.5", "15h #checksum"
    Verificar meta.Exists("cotacao_dolar") And meta.Exists("municipio_ibge"), "15i chaves opcionais existem, mesmo vazias"
    Verificar meta.CompareMode = vbTextCompare, "15j dicionario sem diferenciar maiusculas"
    VerificarIgual meta("NOME_TABELA"), T_DemaisRegioes(), "15k chave consultada em maiusculas"

    ' So o bloco de metadados e lido: o corpo pode estar corrompido e a leitura parcial funciona
    lixo = "#versao;1" & vbCrLf & "#nome_tabela;Parcial" & vbCrLf & "#numero_tabela;1002" & vbCrLf & _
           "codigo;descricao" & vbCrLf & "isto nao e um registro valido;;;;" & vbCrLf & "#isto nao e metadado depois do cabecalho"
    caminhoArq = GravarNovo("corpo_ruim", lixo)
    Set meta = PriceTable_LerMetadados(caminhoArq)
    VerificarIgual meta("nome_tabela"), "Parcial", "15l LerMetadados ignora o corpo do arquivo"
    Verificar Not meta.Exists("isto nao e metadado depois do cabecalho"), "15m linha com # depois do cabecalho nao vira metadado"
    VerificarIgual ErroAoLer(caminhoArq), vbObjectError + 1111, "15n LerCsv desse mesmo arquivo e recusado"

    ' Valor entre aspas com ; e aspas duplicadas
    lixo = "#versao;1" & vbCrLf & "#nome_tabela;" & Cit("A;B " & Chr$(34) & "C" & Chr$(34)) & vbCrLf & "codigo;descricao" & vbCrLf
    caminhoArq = GravarNovo("meta_aspas", lixo)
    Set meta = PriceTable_LerMetadados(caminhoArq)
    VerificarIgual meta("nome_tabela"), "A;B " & Chr$(34) & "C" & Chr$(34), "15o valor entre aspas com ; e aspas duplicadas"

    ' Tempo da leitura parcial sobre o arquivo de 2.000 linhas
    caminhoArq = GravarNovo("meta_grande", PriceTable_SerializarCsv(MetaSintetica("1"), LinhasSinteticas(2000, 1), 2000))
    t0 = Timer
    Set meta = PriceTable_LerMetadados(caminhoArq)
    dur = Timer - t0
    If dur < 0 Then dur = dur + 86400#
    TstLog " [PERF] LerMetadados de um arquivo de 2.000 linhas: " & Format$(dur, "0.000") & " s"
    VerificarIgual meta("registros"), "2000", "15p leitura parcial do arquivo grande"
End Sub

' ------------------------------------------------------------------------------
' Teste 16: quebra de linha dentro de um campo entre aspas
' ------------------------------------------------------------------------------
Private Sub Test_16_QuebraDeLinhaNoCampo()
    Dim m() As Variant
    Dim lin As Variant
    Dim texto As String
    Dim caminhoArq As String
    Dim lidoMeta As Object
    Dim regs As Variant
    Dim qtd As Long

    If Not m_TemAdo Then PularSemAdo "16 quebra de linha no campo": Exit Sub

    ReDim m(1 To 3, 1 To 14)
    m(1, 1) = "A1": m(1, 2) = "Linha 1" & vbLf & "Linha 2": m(1, 3) = "G": m(1, 11) = 10.5
    m(2, 1) = "A2": m(2, 2) = "Linha X" & vbCrLf & "Linha Y": m(2, 3) = "G": m(2, 11) = 20.25
    m(3, 1) = "A3": m(3, 2) = "Simples": m(3, 3) = "G": m(3, 11) = 30
    lin = m
    texto = PriceTable_SerializarCsv(MetaSintetica("1"), lin, 3)
    caminhoArq = GravarNovo("multilinha", texto)
    qtd = PriceTable_LerCsv(caminhoArq, lidoMeta, regs)

    VerificarIgual qtd, 3, "16a 3 registros apesar das quebras dentro dos campos"
    VerificarIgual regs(1, 2), "Linha 1" & vbLf & "Linha 2", "16b quebra LF dentro do campo preservada"
    VerificarIgual regs(2, 2), "Linha X" & vbCrLf & "Linha Y", "16c quebra CRLF dentro do campo preservada"
    VerificarIgual regs(3, 1), "A3", "16d o registro seguinte continua intacto"
    VerificarAprox CDbl(regs(2, 11)), 20.25, "16e preco do registro com quebra"
    VerificarAprox Val(CStr(lidoMeta("checksum_preco_final_caixa"))), 60.75, "16f checksum 10.5 + 20.25 + 30"
End Sub

' ------------------------------------------------------------------------------
' Teste 17: desempenho da gravação (Critério 10, parte do .csv)
' ------------------------------------------------------------------------------
Private Sub Test_17_Desempenho()
    Dim meta As Object
    Dim lin As Variant
    Dim texto As String
    Dim caminhoArq As String
    Dim t0 As Double
    Dim dur As Double

    If Not m_TemAdo Then PularSemAdo "17 desempenho da gravacao": Exit Sub

    Set meta = MetaSintetica("1")
    lin = LinhasSinteticas(2000, 1)
    caminhoArq = NovoCaminho("desempenho")

    t0 = Timer
    texto = PriceTable_SerializarCsv(meta, lin, 2000)
    PriceTable_GravarTextoUtf8 caminhoArq, texto
    dur = Timer - t0
    If dur < 0 Then dur = dur + 86400#

    TstLog " [PERF] serializar e gravar 2.000 linhas: " & Format$(dur, "0.000") & " s | " & Format$(FileLen(caminhoArq) / 1024, "0") & " KB"
    Verificar dur < 1#, "17a gravar o .csv de 2.000 linhas leva menos de 1,0 s (Criterio 10)"
End Sub
