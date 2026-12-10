Attribute VB_Name = "mod_PriceTable_CsvService"
' ==============================================================================
' Módulo: mod_PriceTable_CsvService
' Camada: Serviço Puro (pronta para DLL)                [spec-011, Module 1]
' Finalidade: Formato e arquivos do instantâneo .csv da precificação, sem
'             planilha, forma ou formulário.
'   Gravação (Step 1):
'   - PriceTable_MontarNomeArquivo / PriceTable_ResolverNomeLivre : nome do
'       arquivo, sem sobrescrever (RF-03)
'   - PriceTable_GarantirPasta       : pasta .csv sob demanda (RF-02)
'   - PriceTable_SerializarCsv       : texto do arquivo, layouts 1 e 2 (RF-04, RF-05)
'   - PriceTable_ChecksumPrecoFinalCaixa : integridade (Critério 4)
'   - PriceTable_GravarTextoUtf8     : gravação única, UTF-8 com BOM
'   Leitura (Step 2):
'   - PriceTable_LerMetadados        : só o bloco #chave;valor
'   - PriceTable_LerCsv              : metadados + registros validados (RF-11)
'   - PriceTable_DecomporNomeArquivo / PriceTable_ListarArquivosValidos
'   Texto invariante (lote 2, usado pelo catálogo e pelo adapter):
'   - PriceTable_TextoInvariante     : número, data e booleano como no .csv
'   - PriceTable_LerMomentoInvariante: "yyyy-mm-dd hh:nn:ss" -> Date
'   Lista e recuperação (lote 3, usadas pelo adapter):
'   - PriceTable_MontarListaOrdenada          : matriz (n, 5) da listagem, mais recente primeiro
'   - PriceTable_BuscarUltimaDoDemonstrativo  : .csv mais recente do demonstrativo (RF-12)
'   - OrdenarListaPorDataDesc (privada)       : ordenação estável por data e hora
' Regra DLL: nenhum Range/Worksheet/Workbook/Application/ThisWorkbook/MsgBox/
'            UserForm. Só funções internas do VBA e late binding de
'            Scripting.Dictionary e ADODB.Stream. O separador de pasta chega por
'            parâmetro. Importável no Engine (a spec-008 lê o .csv por aqui).
' Posições (Integration Contract 03), iguais nos dois layouts:
'   1 codigo | 2 descricao | 3 grupo | 4 qtd_padrao | 5 peso_kg | 6 codigo_barras
'   7 ipi (só layout 1) | 8 icms_st | 9 e 10 preços (base, ou sem CBS/IBS)
'   11 preco_final_caixa | 12 preco_final_unitario | 13 cbs | 14 ibs (só layout 2)
' Erros (vbObjectError + n): 1104 gravação, 1111 formato, 1112 linha inválida,
'   1113 arquivo inexistente, 1114 integridade (checksum ou contagem).
' Conformidade: encoding-rules (strings funcionais 100% ASCII, acentos via ChrW).
' ==============================================================================

Option Explicit

Public Const CSV_PASTA As String = ".csv"
Public Const CSV_VERSAO As String = "1"           ' layout 2026
Public Const CSV_VERSAO_2027 As String = "2"      ' layout 2027 (RF-04B)

Private Const FONTE As String = "mod_PriceTable_CsvService"

Private Const ERR_GRAVACAO As Long = vbObjectError + 1104
Private Const ERR_FORMATO As Long = vbObjectError + 1111
Private Const ERR_LINHA As Long = vbObjectError + 1112
Private Const ERR_INEXISTENTE As Long = vbObjectError + 1113
Private Const ERR_INTEGRIDADE As Long = vbObjectError + 1114

Private Const SEP_CAMPO As String = ";"
Private Const SEP_NOME As String = "_"
Private Const EXTENSAO As String = ".csv"

' Caracteres trocados por "-" nas partes do nome do arquivo (RF-03). O "_" entra
' na lista porque é o separador do padrão.
Private Const CARACTERES_INVALIDOS As String = "\/:*?""<>|_"

' Tolerância do checksum na leitura (Critério 4)
Private Const TOLERANCIA_CHECKSUM As Double = 0.01

' Limite de sufixos -n ao resolver colisão de nome (RF-03)
Private Const MAX_SUFIXO As Long = 9999

' Constantes do ADODB.Stream
Private Const AD_TYPE_BINARY As Long = 1
Private Const AD_TYPE_TEXT As Long = 2
Private Const AD_SAVE_CREATE_NOT_EXIST As Long = 1
Private Const AD_STATE_OPEN As Long = 1
Private Const AD_READ_ALL As Long = -1

' Posições dos campos em linhas e em outRegistros (Integration Contract 03)
Private Const P_CODIGO As Long = 1
Private Const P_DESCRICAO As Long = 2
Private Const P_GRUPO As Long = 3
Private Const P_QTD As Long = 4
Private Const P_PESO As Long = 5
Private Const P_BARRAS As Long = 6
Private Const P_IPI As Long = 7
Private Const P_ICMS_ST As Long = 8
Private Const P_PRECO_1 As Long = 9
Private Const P_PRECO_2 As Long = 10
Private Const P_FINAL_CAIXA As Long = 11
Private Const P_FINAL_UNIT As Long = 12
Private Const P_CBS As Long = 13
Private Const P_IBS As Long = 14
Private Const QTD_POSICOES As Long = 14

' Tipos de coluna
Private Const T_TEXTO As Long = 0          ' entre aspas só quando preciso
Private Const T_TEXTO_ASPAS As Long = 1    ' sempre entre aspas
Private Const T_NUMERO As Long = 2         ' invariante, sem arredondar
Private Const T_PRECO As Long = 3          ' invariante, Round(x, 2)

' ==============================================================================
' STEP 1: GRAVAÇÃO
' ==============================================================================

' ==============================================================================
' Função: PriceTable_MontarNomeArquivo (RF-03)
' Finalidade: <NOME>_<NÚMERO>_<AAAA-MM-DD>_<HHMMSS>.csv. Em NOME e NÚMERO, os
'             caracteres \ / : * ? " < > |, o "_" e os de controle viram "-",
'             para o "_" continuar sendo só o separador do padrão.
'             Data e hora saem de aritmética de datas (independem da
'             configuração regional) e são arredondadas ao segundo.
' ==============================================================================
Public Function PriceTable_MontarNomeArquivo(ByVal nome As String, ByVal numero As String, _
                                             ByVal momento As Date) As String
    Dim dia As Date
    Dim segundos As Long

    SepararMomento momento, dia, segundos
    PriceTable_MontarNomeArquivo = SanitizarParte(nome) & SEP_NOME & SanitizarParte(numero) & SEP_NOME & _
                                   DataInvariante(dia) & SEP_NOME & HoraCompacta(segundos) & EXTENSAO
End Function

' ==============================================================================
' Função: PriceTable_ResolverNomeLivre (RF-03)
' Finalidade: Devolver um nome que ainda não existe na pasta. Se o nome recebido
'             já existir, acrescenta -2, -3 ... antes da extensão (ao bloco da
'             hora: 143207-2.csv). Um arquivo existente nunca é sobrescrito.
' Parâmetros:
'   - pasta      : pasta .csv (com ou sem o separador no fim)
'   - sep        : separador de pasta (Application.PathSeparator no adapter)
'   - nomeArquivo: nome de PriceTable_MontarNomeArquivo (sem pasta)
' Erro: 1104 se nenhum sufixo até MAX_SUFIXO estiver livre.
' ==============================================================================
Public Function PriceTable_ResolverNomeLivre(ByVal pasta As String, ByVal sep As String, _
                                             ByVal nomeArquivo As String) As String
    Dim p As String
    Dim posPonto As Long
    Dim raiz As String
    Dim ext As String
    Dim candidato As String
    Dim n As Long

    p = NormalizarPasta(pasta, sep)
    If Not NomeOcupado(p & nomeArquivo) Then
        PriceTable_ResolverNomeLivre = nomeArquivo
        Exit Function
    End If

    posPonto = InStrRev(nomeArquivo, ".")
    If posPonto > 1 Then
        raiz = Left$(nomeArquivo, posPonto - 1)
        ext = Mid$(nomeArquivo, posPonto)
    Else
        raiz = nomeArquivo
        ext = vbNullString
    End If

    For n = 2 To MAX_SUFIXO
        candidato = raiz & "-" & CStr(n) & ext
        If Not NomeOcupado(p & candidato) Then
            PriceTable_ResolverNomeLivre = candidato
            Exit Function
        End If
    Next n

    Err.Raise ERR_GRAVACAO, FONTE, MsgGravacao(p & nomeArquivo, "nenhum nome livre at" & ChrW(233) & " o sufixo -" & CStr(MAX_SUFIXO))
End Function

' ==============================================================================
' Sub: PriceTable_GarantirPasta (RF-02)
' Finalidade: Criar a pasta (um nível, com MkDir) quando ela não existir. Se já
'             existir, não faz nada. Se outro usuário a criar entre a checagem e
'             o MkDir, também não é erro.
' Erro: 1104 se a pasta não puder ser criada (sem permissão, rede, nome ocupado
'       por um arquivo).
' ==============================================================================
Public Sub PriceTable_GarantirPasta(ByVal pasta As String)
    Dim p As String
    Dim descErro As String

    p = Trim$(pasta)
    If Right$(p, 1) = "\" Or Right$(p, 1) = "/" Then p = Left$(p, Len(p) - 1)
    If Len(p) = 0 Then
        Err.Raise ERR_GRAVACAO, FONTE, "N" & ChrW(227) & "o foi poss" & ChrW(237) & "vel criar a pasta: caminho vazio."
    End If
    If PastaExiste(p) Then Exit Sub

    On Error Resume Next
    MkDir p
    descErro = Err.Description
    Err.Clear
    On Error GoTo 0

    If PastaExiste(p) Then Exit Sub
    Err.Raise ERR_GRAVACAO, FONTE, "N" & ChrW(227) & "o foi poss" & ChrW(237) & "vel criar a pasta " & p & " (" & descErro & ")."
End Sub

' ==============================================================================
' Função: PriceTable_SerializarCsv (RF-04, RF-05, Output Contract 01)
' Finalidade: Montar em memória o texto do arquivo: bloco de metadados
'             #chave;valor, cabeçalho e uma linha por registro, separados por
'             CRLF (com CRLF também no fim). Nada é gravado aqui.
' Parâmetros:
'   - meta     : Dictionary (chave sem "#" -> valor). #versao escolhe o layout
'                ("1", ou "2" para o de 2027; ausente vale "1"). Chaves ausentes
'                saem vazias. #registros e #checksum_preco_final_caixa NÃO são
'                lidos daqui: são sempre recalculados de linhas, para o arquivo
'                nunca sair inconsistente.
'   - linhas   : Variant(1 To n, 1 To 14) nas posições do Integration Contract 03
'   - qtdLinhas: quantas linhas de linhas gravar (0 grava só o cabeçalho)
' Formato: números em Str$ (ponto decimal, sem milhar, sem notação científica),
'          preços com Round(x, 2), vazio ou não numérico viram campo vazio
'          (nunca 0), descricao e codigo_barras sempre entre aspas, demais
'          textos entre aspas só com ; " ou quebra de linha (aspas duplicadas).
' Erros: 1111 se #versao não for 1 nem 2; 5 se meta for Nothing ou linhas não
'        tiver o tamanho de qtdLinhas e das colunas do layout.
' ==============================================================================
Public Function PriceTable_SerializarCsv(ByVal meta As Object, ByRef linhas As Variant, _
                                         ByVal qtdLinhas As Long) As String
    Dim layout As Long
    Dim versaoTexto As String
    Dim chaves As Variant
    Dim posicoes As Variant
    Dim nChaves As Long
    Dim nCols As Long
    Dim maxPos As Long
    Dim buf() As String
    Dim campos() As String
    Dim idx As Long
    Dim k As Long, i As Long, j As Long
    Dim pos As Long
    Dim lin0 As Long, col0 As Long, nLin As Long, nCol As Long
    Dim chave As String
    Dim valor As String

    If meta Is Nothing Then
        Err.Raise 5, FONTE, "Metadados n" & ChrW(227) & "o informados para a serializa" & ChrW(231) & ChrW(227) & "o."
    End If

    versaoTexto = TextoDaMeta(meta, "versao")
    If Len(versaoTexto) = 0 Then versaoTexto = CSV_VERSAO
    layout = LayoutDaVersao(versaoTexto)
    If layout = 0 Then
        Err.Raise ERR_FORMATO, FONTE, MsgFormato("#versao " & versaoTexto & " n" & ChrW(227) & "o pode ser gravada")
    End If

    If qtdLinhas < 0 Then qtdLinhas = 0
    If layout = 2 Then maxPos = QTD_POSICOES Else maxPos = P_FINAL_UNIT
    If qtdLinhas > 0 Then
        If Not LimitesDaMatriz(linhas, lin0, col0, nLin, nCol) Then
            Err.Raise 5, FONTE, "As linhas devem ser uma matriz de duas dimens" & ChrW(245) & "es."
        End If
        If nLin < qtdLinhas Or nCol < maxPos Then
            Err.Raise 5, FONTE, "A matriz de linhas tem " & CStr(nLin) & " linha(s) e " & CStr(nCol) & _
                                " coluna(s); s" & ChrW(227) & "o necess" & ChrW(225) & "rias " & CStr(qtdLinhas) & _
                                " e " & CStr(maxPos) & "."
        End If
    End If

    chaves = ChavesDoBloco(layout)
    posicoes = PosicoesDoArquivo(layout)
    nChaves = UBound(chaves) - LBound(chaves) + 1
    nCols = UBound(posicoes) - LBound(posicoes) + 1

    ' metadados + #registros + #checksum + cabeçalho + linhas
    ReDim buf(0 To nChaves + 2 + qtdLinhas)

    idx = 0
    For k = LBound(chaves) To UBound(chaves)
        chave = CStr(chaves(k))
        If chave = "versao" Then
            valor = CStr(layout)
        Else
            valor = TextoDaMeta(meta, chave)
        End If
        buf(idx) = LinhaDeMeta(chave, valor)
        idx = idx + 1
    Next k
    buf(idx) = LinhaDeMeta("registros", CStr(qtdLinhas))
    idx = idx + 1
    buf(idx) = LinhaDeMeta("checksum_preco_final_caixa", _
                           FormatarNumeroInvariante(PriceTable_ChecksumPrecoFinalCaixa(linhas, qtdLinhas)))
    idx = idx + 1

    ReDim campos(0 To nCols - 1)
    For j = 0 To nCols - 1
        campos(j) = NomeDaColuna(layout, CLng(posicoes(LBound(posicoes) + j)))
    Next j
    buf(idx) = Join(campos, SEP_CAMPO)
    idx = idx + 1

    For i = 0 To qtdLinhas - 1
        For j = 0 To nCols - 1
            pos = CLng(posicoes(LBound(posicoes) + j))
            campos(j) = CampoDoRegistro(linhas(lin0 + i, col0 + pos - 1), TipoDaPosicao(pos))
        Next j
        buf(idx) = Join(campos, SEP_CAMPO)
        idx = idx + 1
    Next i

    PriceTable_SerializarCsv = Join(buf, vbCrLf) & vbCrLf
End Function

' ==============================================================================
' Função: PriceTable_ChecksumPrecoFinalCaixa (Critério 4)
' Finalidade: C = Round(soma dos preco_final_caixa numéricos, 2), com cada valor
'             já arredondado a 2 casas (posição 11). Vazio ou não numérico não
'             entra. Sem nenhum valor, devolve 0.
' ==============================================================================
Public Function PriceTable_ChecksumPrecoFinalCaixa(ByRef linhas As Variant, ByVal qtdLinhas As Long) As Double
    Dim lin0 As Long, col0 As Long, nLin As Long, nCol As Long
    Dim i As Long
    Dim soma As Double
    Dim v As Variant

    If qtdLinhas <= 0 Then Exit Function
    If Not LimitesDaMatriz(linhas, lin0, col0, nLin, nCol) Then Exit Function
    If nCol < P_FINAL_CAIXA Then Exit Function
    If qtdLinhas > nLin Then qtdLinhas = nLin

    For i = 0 To qtdLinhas - 1
        v = linhas(lin0 + i, col0 + P_FINAL_CAIXA - 1)
        If EhNumero(v) Then soma = soma + Round(CDbl(v), 2)
    Next i
    PriceTable_ChecksumPrecoFinalCaixa = Round(soma, 2)
End Function

' ==============================================================================
' Sub: PriceTable_GravarTextoUtf8 (RF-05, Output Contract 01)
' Finalidade: Gravar o texto de uma só vez, em UTF-8 com BOM (o ADODB.Stream
'             acrescenta o BOM no início de um texto utf-8). O arquivo nunca
'             fica parcial e um arquivo existente nunca é sobrescrito
'             (adSaveCreateNotExist).
' Erro: 1104, com o caminho completo, se a gravação falhar (sem permissão, disco
'       cheio, arquivo já existente).
' ==============================================================================
Public Sub PriceTable_GravarTextoUtf8(ByVal caminho As String, ByVal texto As String)
    Dim stm As Object
    Dim descErro As String

    On Error GoTo Falha
    Set stm = CreateObject("ADODB.Stream")
    If Len(texto) = 0 Then
        ' WriteText recusa texto vazio: grava so o BOM, em modo binario.
        stm.Type = AD_TYPE_BINARY
        stm.Open
        stm.Write BomUtf8()
    Else
        stm.Type = AD_TYPE_TEXT
        stm.Charset = "utf-8"
        stm.Open
        stm.WriteText texto
    End If
    stm.SaveToFile caminho, AD_SAVE_CREATE_NOT_EXIST
    FecharStream stm
    Exit Sub

Falha:
    descErro = Err.Description
    On Error Resume Next
    FecharStream stm
    On Error GoTo 0
    Err.Raise ERR_GRAVACAO, FONTE, MsgGravacao(caminho, descErro)
End Sub

' Os 3 bytes do BOM UTF-8 (EF BB BF), para gravar um arquivo de texto vazio.
Private Function BomUtf8() As Variant
    Dim b(0 To 2) As Byte
    b(0) = &HEF: b(1) = &HBB: b(2) = &HBF
    BomUtf8 = b
End Function

' ==============================================================================
' STEP 2: LEITURA
' ==============================================================================

' ==============================================================================
' Função: PriceTable_LerMetadados (Input Contract 02, leitura parcial)
' Finalidade: Ler só o bloco de metadados, até a linha de cabeçalho (primeira
'             linha que não começa com "#"), sem validar nem converter os
'             registros. Usada na sincronização, na listagem e na recuperação.
' Retorno: Scripting.Dictionary (vbTextCompare) com as chaves sem o "#". Chaves
'          opcionais ausentes (cotacao_dolar, regime, data_vigencia,
'          municipio_ibge e as demais conhecidas) voltam como "".
' Erros: 1113 se o arquivo não existir ou não puder ser lido; 1111 se não houver
'        #versao ou se ela não for 1 nem 2.
' ==============================================================================
Public Function PriceTable_LerMetadados(ByVal caminho As String) As Object
    Dim texto As String
    Dim meta As Object
    Dim sepL As String
    Dim ini As Long
    Dim fim As Long
    Dim linha As String

    texto = LerTextoArquivo(caminho)
    Set meta = NovoDicionario()
    sepL = SeparadorDeLinha(texto)

    ini = 1
    Do While ini <= Len(texto)
        fim = InStr(ini, texto, sepL, vbBinaryCompare)
        If fim = 0 Then
            linha = Mid$(texto, ini)
            ini = Len(texto) + 1
        Else
            linha = Mid$(texto, ini, fim - ini)
            ini = fim + Len(sepL)
        End If
        If Len(linha) > 0 Then
            If Left$(linha, 1) <> "#" Then Exit Do      ' chegou ao cabeçalho
            RegistrarLinhaDeMeta linha, meta
        End If
    Loop

    ValidarMeta meta, False
    PrepararMeta meta
    Set PriceTable_LerMetadados = meta
End Function

' ==============================================================================
' Função: PriceTable_LerCsv (RF-11, Integration Contract 03)
' Finalidade: Ler e validar um instantâneo. Colunas localizadas pelo nome do
'             cabeçalho (a ordem não importa; colunas desconhecidas são
'             ignoradas). Números lidos por parser invariante (independe da
'             configuração regional do Windows).
' Parâmetros:
'   - caminho     : caminho completo do .csv
'   - outMeta     : Dictionary (vbTextCompare) com os metadados sem o "#"
'   - outRegistros: Variant(1 To n, 1 To 14) nas posições do Integration
'                   Contract 03, textos como String e números como Double, com
'                   Empty nos campos vazios e nas posições que o layout não tem
'                   (7 no layout 2; 13 e 14 no layout 1). Sem registros: Empty.
' Retorno: quantidade de registros.
' Erros: 1113 arquivo inexistente ou ilegível; 1111 #versao diferente de 1 e 2,
'        sem cabeçalho, metadado obrigatório (#registros e
'        #checksum_preco_final_caixa) ou coluna do layout ausente; 1112 linha
'        com número de campos diferente do cabeçalho, valor numérico inválido ou
'        aspas não fechadas (a mensagem traz o número da linha); 1114 contagem
'        diferente de #registros ou checksum divergente (|lido - recalculado| >=
'        0,01), isto é, arquivo editado ou corrompido.
' ==============================================================================
Public Function PriceTable_LerCsv(ByVal caminho As String, ByRef outMeta As Object, _
                                  ByRef outRegistros As Variant) As Long
    Dim texto As String
    Dim sepL As String
    Dim recs() As String
    Dim ini() As Long
    Dim nRecs As Long
    Dim meta As Object
    Dim i As Long
    Dim layout As Long
    Dim cab As Variant
    Dim campos As Variant
    Dim nCols As Long
    Dim idxPos() As Long
    Dim posicoes As Variant
    Dim primeiraDado As Long
    Dim nDados As Long
    Dim dados() As Variant
    Dim r As Long, k As Long, j As Long
    Dim pos As Long
    Dim campo As String
    Dim soma As Double
    Dim declarado As Double

    Set outMeta = Nothing
    outRegistros = Empty

    texto = LerTextoArquivo(caminho)
    sepL = SeparadorDeLinha(texto)
    nRecs = QuebrarRegistros(texto, sepL, recs, ini)

    ' --- Metadados: registros que começam com "#", até o cabeçalho ---
    Set meta = NovoDicionario()
    i = 0
    Do While i < nRecs
        If Left$(recs(i), 1) <> "#" Then Exit Do
        RegistrarLinhaDeMeta recs(i), meta
        i = i + 1
    Loop
    If i >= nRecs Then
        Err.Raise ERR_FORMATO, FONTE, MsgFormato("cabe" & ChrW(231) & "alho das colunas n" & ChrW(227) & "o encontrado")
    End If
    ValidarMeta meta, True
    layout = LayoutDaVersao(Trim$(CStr(meta("versao"))))

    ' --- Cabeçalho ---
    cab = DividirLinhaCsv(recs(i))
    nCols = UBound(cab) - LBound(cab) + 1
    MapearCabecalho cab, layout, idxPos
    posicoes = PosicoesDoArquivo(layout)

    ' --- Registros ---
    primeiraDado = i + 1
    nDados = nRecs - primeiraDado
    If nDados > 0 Then ReDim dados(1 To nDados, 1 To QTD_POSICOES)

    For r = 1 To nDados
        k = primeiraDado + r - 1
        campos = DividirLinhaCsv(recs(k))
        If UBound(campos) - LBound(campos) + 1 <> nCols Then
            Err.Raise ERR_LINHA, FONTE, MsgLinha(ini(k), "tem " & CStr(UBound(campos) - LBound(campos) + 1) & _
                                                 " campo(s); o cabe" & ChrW(231) & "alho tem " & CStr(nCols))
        End If
        For j = LBound(posicoes) To UBound(posicoes)
            pos = CLng(posicoes(j))
            campo = CStr(campos(LBound(campos) + idxPos(pos)))
            Select Case TipoDaPosicao(pos)
                Case T_NUMERO, T_PRECO
                    If Len(Trim$(campo)) > 0 Then
                        If Not EhNumeroInvariante(campo) Then
                            Err.Raise ERR_LINHA, FONTE, MsgLinha(ini(k), "valor num" & ChrW(233) & "rico inv" & ChrW(225) & "lido na coluna " & _
                                                                 NomeDaColuna(layout, pos) & ": " & campo)
                        End If
                        dados(r, pos) = ParseNumeroInvariante(campo)
                        If pos = P_FINAL_CAIXA Then soma = soma + CDbl(dados(r, pos))
                    End If
                Case Else
                    dados(r, pos) = campo
            End Select
        Next j
    Next r

    ' --- Integridade (Critérios 4 e 5) ---
    If Not EhNumeroInvariante(CStr(meta("registros"))) Then
        Err.Raise ERR_INTEGRIDADE, FONTE, MsgIntegridade("#registros n" & ChrW(227) & "o num" & ChrW(233) & "rico: " & CStr(meta("registros")))
    End If
    If CLng(Val(CStr(meta("registros")))) <> nDados Then
        Err.Raise ERR_INTEGRIDADE, FONTE, MsgIntegridade("#registros declara " & CStr(meta("registros")) & _
                                                         " e o arquivo tem " & CStr(nDados))
    End If
    If Not EhNumeroInvariante(CStr(meta("checksum_preco_final_caixa"))) Then
        Err.Raise ERR_INTEGRIDADE, FONTE, MsgIntegridade("#checksum_preco_final_caixa n" & ChrW(227) & "o num" & ChrW(233) & "rico: " & _
                                                         CStr(meta("checksum_preco_final_caixa")))
    End If
    declarado = Val(CStr(meta("checksum_preco_final_caixa")))
    soma = Round(soma, 2)
    If Abs(declarado - soma) >= TOLERANCIA_CHECKSUM Then
        Err.Raise ERR_INTEGRIDADE, FONTE, MsgIntegridade("checksum do pre" & ChrW(231) & "o final da caixa diverge (declarado " & _
                                                         FormatarNumeroInvariante(declarado) & ", recalculado " & _
                                                         FormatarNumeroInvariante(soma) & ")")
    End If

    PrepararMeta meta
    Set outMeta = meta
    If nDados > 0 Then outRegistros = dados
    PriceTable_LerCsv = nDados
End Function

' ==============================================================================
' Função: PriceTable_DecomporNomeArquivo (RF-03, RF-10, RF-12)
' Finalidade: Decompor um nome no padrão <NOME>_<NÚMERO>_<AAAA-MM-DD>_<HHMMSS>[-n].csv.
'             Nome e número são os do próprio arquivo (já sanitizados), e momento
'             é a data e hora do bloco de data e do de hora (o sufixo -n é
'             ignorado). A extensão .csv não diferencia maiúsculas.
' Parâmetros:
'   - arquivo: nome do arquivo, sem pasta
'   - nome, numero, momento: recebem os valores (vazios e 0 se não for válido)
' Retorno: True se o nome segue o padrão, com data e hora de calendário reais
'          (2026-13-45 e 25:00:00 são inválidos). lixo.csv devolve False.
' ==============================================================================
Public Function PriceTable_DecomporNomeArquivo(ByVal arquivo As String, ByRef nome As String, _
                                               ByRef numero As String, ByRef momento As Date) As Boolean
    Dim raiz As String
    Dim partes() As String
    Dim hora As String
    Dim sufixo As String
    Dim pos As Long
    Dim m As Date

    nome = vbNullString
    numero = vbNullString
    momento = 0

    If Len(arquivo) <= Len(EXTENSAO) Then Exit Function
    If StrComp(Right$(arquivo, Len(EXTENSAO)), EXTENSAO, vbTextCompare) <> 0 Then Exit Function
    raiz = Left$(arquivo, Len(arquivo) - Len(EXTENSAO))

    partes = Split(raiz, SEP_NOME)
    If UBound(partes) - LBound(partes) <> 3 Then Exit Function

    hora = partes(LBound(partes) + 3)
    pos = InStr(1, hora, "-", vbBinaryCompare)
    If pos > 0 Then
        sufixo = Mid$(hora, pos + 1)
        hora = Left$(hora, pos - 1)
        If Not SoDigitos(sufixo) Then Exit Function
    End If

    If Len(Trim$(partes(LBound(partes)))) = 0 Then Exit Function
    If Len(Trim$(partes(LBound(partes) + 1))) = 0 Then Exit Function
    If Not MomentoDoNome(partes(LBound(partes) + 2), hora, m) Then Exit Function

    nome = partes(LBound(partes))
    numero = partes(LBound(partes) + 1)
    momento = m
    PriceTable_DecomporNomeArquivo = True
End Function

' ==============================================================================
' Função: PriceTable_ListarArquivosValidos (RF-10)
' Finalidade: Varrer a pasta (Dir *.csv) e devolver os arquivos cujo nome segue o
'             padrão do RF-03. Não lê o conteúdo dos arquivos.
' Parâmetros:
'   - pasta: pasta .csv (com ou sem o separador no fim)
'   - sep  : separador de pasta
' Retorno: Collection de Array(caminhoCompleto, nome, numero, momento As Date),
'          sem ordem definida. Pasta ausente, ilegível ou vazia devolve uma
'          Collection vazia, sem erro. Arquivos fora do padrão são ignorados.
' Observação: usa Dir, então não deve ser chamada dentro de outra varredura
'             com Dir.
' ==============================================================================
Public Function PriceTable_ListarArquivosValidos(ByVal pasta As String, ByVal sep As String) As Collection
    Dim itens As New Collection
    Dim p As String
    Dim arq As String
    Dim nome As String
    Dim numero As String
    Dim momento As Date

    Set PriceTable_ListarArquivosValidos = itens
    p = NormalizarPasta(pasta, sep)
    If Len(p) = 0 Then Exit Function

    On Error GoTo Fim
    arq = Dir(p & "*" & EXTENSAO)
    Do While Len(arq) > 0
        If PriceTable_DecomporNomeArquivo(arq, nome, numero, momento) Then
            itens.Add Array(p & arq, nome, numero, momento)
        End If
        arq = Dir
    Loop
Fim:
End Function

' ==============================================================================
' TEXTO INVARIANTE (lote 2)
' ==============================================================================

' ==============================================================================
' Função: PriceTable_TextoInvariante
' Finalidade: Converter um valor para texto do mesmo jeito que o .csv o grava,
'             sem depender da região do Windows: número com ponto decimal e
'             sem milhar (5.15), data e hora como "yyyy-mm-dd hh:nn:ss",
'             booleano como true/false. Empty, Null, erro e objeto viram "".
'             O catálogo grava tudo como texto com esta função, e o adapter a
'             usa em #salvo_em para coincidir com a data e hora do nome.
' ==============================================================================
Public Function PriceTable_TextoInvariante(ByVal valor As Variant) As String
    PriceTable_TextoInvariante = TextoDe(valor)
End Function

' ==============================================================================
' Função: PriceTable_LerMomentoInvariante
' Finalidade: Ler "yyyy-mm-dd hh:nn:ss" (formato de #salvo_em e da coluna
'             salvo_em do catálogo) sem CDate, que depende da região.
' Retorno: True e outMomento preenchido se o texto for uma data e hora válida;
'          False e outMomento = 0 caso contrário.
' ==============================================================================
Public Function PriceTable_LerMomentoInvariante(ByVal texto As String, ByRef outMomento As Date) As Boolean
    Dim s As String

    outMomento = 0
    s = Trim$(texto)
    If Len(s) <> 19 Then Exit Function
    If Mid$(s, 11, 1) <> " " Or Mid$(s, 14, 1) <> ":" Or Mid$(s, 17, 1) <> ":" Then Exit Function
    PriceTable_LerMomentoInvariante = MomentoDoNome(Left$(s, 10), Mid$(s, 12, 2) & Mid$(s, 15, 2) & Mid$(s, 18, 2), outMomento)
End Function

' ==============================================================================
' LISTA E RECUPERAÇÃO (lote 3)
' ==============================================================================

' ==============================================================================
' Função: PriceTable_MontarListaOrdenada (RF-09, Integration Contract 02)
' Finalidade: Montar a matriz da listagem a partir dos itens que o adapter reuniu
'             (catálogo e varredura da pasta), da mais recente para a mais
'             antiga. Sem Range, sem planilha: só dados em memória.
' Parâmetros:
'   - itens: Collection de Array(caminhoCompleto, nome, numero, momento As Date
'            [, revisao]). Item que não seja um Array de pelo menos 4 posições,
'            ou cujo 4º elemento não seja Date, é ignorado.
' Retorno: Variant(1 To n, 1 To 5): (1) caminho, (2) nome, (3) número,
'          (4) data e hora (Date), (5) revisão ("" quando o item não a tem).
'          Collection vazia, Nothing ou sem item válido devolve Empty.
' Ordem: data e hora decrescente; no mesmo segundo, o sufixo -n do nome do
'        arquivo decide (-2 é mais novo que sem sufixo); empate total mantém a
'        ordem de entrada (ordenação estável).
' ==============================================================================
Public Function PriceTable_MontarListaOrdenada(ByVal itens As Collection) As Variant
    Dim lista As Variant
    Dim matriz() As Variant
    Dim item As Variant
    Dim n As Long
    Dim i As Long
    Dim p As Long

    lista = ItensOrdenadosPorDataDesc(itens)
    If IsEmpty(lista) Then Exit Function
    n = UBound(lista)

    ReDim matriz(1 To n, 1 To 5)
    For i = 1 To n
        item = lista(i)
        p = LBound(item)
        matriz(i, 1) = TextoDe(item(p))
        matriz(i, 2) = TextoDe(item(p + 1))
        matriz(i, 3) = TextoDe(item(p + 2))
        matriz(i, 4) = CDate(item(p + 3))
        If UBound(item) - p >= 4 Then matriz(i, 5) = TextoDe(item(p + 4)) Else matriz(i, 5) = vbNullString
    Next i
    PriceTable_MontarListaOrdenada = matriz
End Function

' ==============================================================================
' Função: PriceTable_BuscarUltimaDoDemonstrativo (RF-12, Integration Contract 04)
' Finalidade: Achar, só na pasta .csv local (sem catálogo central), o .csv válido
'             mais recente cujo metadado #demonstrativo seja igual ao nome do
'             demonstrativo (sem diferenciar maiúsculas). "Mais recente" segue a
'             data e hora do nome do arquivo (PriceTable_DecomporNomeArquivo).
'             Lê só o bloco de metadados (PriceTable_LerMetadados), do mais
'             recente para o mais antigo, e para no primeiro que coincidir.
'             Arquivo ilegível ou com metadados inválidos é pulado.
' Parâmetros:
'   - pasta, sep       : pasta .csv (com ou sem o separador no fim) e separador
'   - nomeDemonstrativo: ThisWorkbook.Name (o adapter o passa)
' Retorno: Array(nome, numero, caminhoCsv, tipoFrete, cotacaoDolar) com os
'          valores de #nome_tabela, #numero_tabela, #tipo_frete e
'          #cotacao_dolar (String, String, String, String e Double; vazio em
'          texto e 0 em cotação quando o arquivo não tem o metadado), ou Empty.
' Erros: nenhum. Qualquer falha (pasta ausente, nome vazio, arquivo ruim) devolve
'        Empty. Não grava nada.
' ==============================================================================
Public Function PriceTable_BuscarUltimaDoDemonstrativo(ByVal pasta As String, ByVal sep As String, _
                                                       ByVal nomeDemonstrativo As String) As Variant
    Dim alvo As String
    Dim itens As Collection
    Dim lista As Variant
    Dim meta As Object
    Dim i As Long
    Dim p As Long
    Dim caminho As String
    Dim cotacao As Double

    On Error GoTo Falha
    alvo = Trim$(nomeDemonstrativo)
    If Len(alvo) = 0 Then Exit Function

    Set itens = PriceTable_ListarArquivosValidos(pasta, sep)
    lista = ItensOrdenadosPorDataDesc(itens)
    If IsEmpty(lista) Then Exit Function

    For i = 1 To UBound(lista)
        p = LBound(lista(i))
        caminho = CStr(lista(i)(p))
        Set meta = MetadadosOuNada(caminho)
        If Not meta Is Nothing Then
            If StrComp(Trim$(TextoDaMeta(meta, "demonstrativo")), alvo, vbTextCompare) = 0 Then
                cotacao = Val(Trim$(TextoDaMeta(meta, "cotacao_dolar")))
                If cotacao < 0 Then cotacao = 0
                PriceTable_BuscarUltimaDoDemonstrativo = Array(Trim$(TextoDaMeta(meta, "nome_tabela")), _
                                                               Trim$(TextoDaMeta(meta, "numero_tabela")), _
                                                               caminho, _
                                                               Trim$(TextoDaMeta(meta, "tipo_frete")), _
                                                               cotacao)
                Exit Function
            End If
        End If
    Next i
    Exit Function

Falha:
    PriceTable_BuscarUltimaDoDemonstrativo = Empty
    Err.Clear
End Function

' Metadados de um .csv, ou Nothing se não puderem ser lidos (sem propagar erro).
Private Function MetadadosOuNada(ByVal caminho As String) As Object
    Dim meta As Object

    On Error Resume Next
    Set meta = PriceTable_LerMetadados(caminho)
    If Err.Number <> 0 Then Set meta = Nothing
    Err.Clear
    On Error GoTo 0
    Set MetadadosOuNada = meta
End Function

' Itens válidos da Collection como Variant (1 To n) de Array, do mais recente
' para o mais antigo; Empty se não houver nenhum.
Private Function ItensOrdenadosPorDataDesc(ByVal itens As Collection) As Variant
    Dim lista As Variant
    Dim item As Variant
    Dim n As Long

    If itens Is Nothing Then Exit Function
    If itens.Count = 0 Then Exit Function

    ReDim lista(1 To itens.Count)
    For Each item In itens
        If ItemDeListaValido(item) Then
            n = n + 1
            lista(n) = item
        End If
    Next item
    If n = 0 Then Exit Function
    If n < itens.Count Then ReDim Preserve lista(1 To n)

    OrdenarListaPorDataDesc lista
    ItensOrdenadosPorDataDesc = lista
End Function

' Array de pelo menos 4 posições com um Date na 4ª.
Private Function ItemDeListaValido(ByVal item As Variant) As Boolean
    If Not IsArray(item) Then Exit Function
    If UBound(item) - LBound(item) < 3 Then Exit Function
    ItemDeListaValido = (VarType(item(LBound(item) + 3)) = vbDate)
End Function

' ==============================================================================
' Sub: OrdenarListaPorDataDesc (privada; a spec-010 tem a sua em
'      mod_PriceTable_ParamService, e esta não depende dela)
' Finalidade: Ordenar, no lugar, uma lista (1 To n) de Array(caminho, nome,
'             numero, momento, ...) por data e hora decrescente. Inserção
'             estável: n é pequeno (salvamentos de uma tabela).
'             Desempate no mesmo segundo: sufixo -n do nome do arquivo.
' ==============================================================================
Private Sub OrdenarListaPorDataDesc(ByRef lista As Variant)
    Dim n As Long
    Dim chaveSeg() As Double
    Dim chaveSuf() As Long
    Dim i As Long, j As Long
    Dim p As Long
    Dim atual As Variant
    Dim segAtual As Double
    Dim sufAtual As Long

    If Not IsArray(lista) Then Exit Sub
    n = UBound(lista)
    If n < 2 Then Exit Sub

    ReDim chaveSeg(1 To n)
    ReDim chaveSuf(1 To n)
    For i = 1 To n
        p = LBound(lista(i))
        chaveSeg(i) = Round(CDbl(lista(i)(p + 3)) * 86400#, 0)      ' segundos: sem ruído de ponto flutuante
        chaveSuf(i) = SufixoDoNome(CStr(lista(i)(p)))
    Next i

    For i = 2 To n
        atual = lista(i)
        segAtual = chaveSeg(i)
        sufAtual = chaveSuf(i)
        j = i - 1
        Do While j >= 1
            If chaveSeg(j) > segAtual Then Exit Do
            If chaveSeg(j) = segAtual And chaveSuf(j) >= sufAtual Then Exit Do
            lista(j + 1) = lista(j)
            chaveSeg(j + 1) = chaveSeg(j)
            chaveSuf(j + 1) = chaveSuf(j)
            j = j - 1
        Loop
        lista(j + 1) = atual
        chaveSeg(j + 1) = segAtual
        chaveSuf(j + 1) = sufAtual
    Next i
End Sub

' Sufixo -n do bloco da hora (..._143207-2.csv devolve 2); 1 quando não há.
Private Function SufixoDoNome(ByVal caminho As String) As Long
    Dim p As Long
    Dim arq As String
    Dim bloco As String
    Dim sufixo As String

    SufixoDoNome = 1
    p = InStrRev(caminho, "\")
    If InStrRev(caminho, "/") > p Then p = InStrRev(caminho, "/")
    arq = Mid$(caminho, p + 1)
    If StrComp(Right$(arq, Len(EXTENSAO)), EXTENSAO, vbTextCompare) = 0 Then arq = Left$(arq, Len(arq) - Len(EXTENSAO))

    p = InStrRev(arq, SEP_NOME)
    If p = 0 Then Exit Function
    bloco = Mid$(arq, p + 1)
    p = InStr(1, bloco, "-", vbBinaryCompare)
    If p = 0 Then Exit Function
    sufixo = Mid$(bloco, p + 1)
    If Len(sufixo) > 9 Then Exit Function
    If SoDigitos(sufixo) Then SufixoDoNome = CLng(sufixo)
End Function

' ==============================================================================
' AUXILIARES PRIVADOS
' ==============================================================================

' ------------------------------------------------------------------------------
' Nome do arquivo e data
' ------------------------------------------------------------------------------

' Troca os caracteres inválidos em nome de arquivo (e o "_") por "-".
Private Function SanitizarParte(ByVal s As String) As String
    Dim i As Long
    Dim c As String
    Dim codigo As Long
    Dim resultado As String

    resultado = Trim$(s)
    For i = 1 To Len(resultado)
        c = Mid$(resultado, i, 1)
        codigo = AscW(c) And &HFFFF&                    ' AscW devolve negativo acima de 32767
        If codigo < 32 Or InStr(1, CARACTERES_INVALIDOS, c, vbBinaryCompare) > 0 Then
            Mid$(resultado, i, 1) = "-"
        End If
    Next i
    SanitizarParte = resultado
End Function

' Separa o momento em dia (sem hora) e segundos do dia, arredondando ao segundo
' mais próximo: Hour/Minute/Second podem divergir por ruído de ponto flutuante.
Private Sub SepararMomento(ByVal momento As Date, ByRef outDia As Date, ByRef outSegundos As Long)
    Dim valor As Double
    Dim inteiro As Double

    valor = CDbl(momento)
    inteiro = Int(valor)
    outSegundos = CLng((valor - inteiro) * 86400#)
    If outSegundos >= 86400 Then
        outSegundos = outSegundos - 86400
        inteiro = inteiro + 1#
    End If
    outDia = CDate(inteiro)
End Sub

Private Function Pad2(ByVal n As Long) As String
    Pad2 = Right$("0" & CStr(n), 2)
End Function

' AAAA-MM-DD, independente da configuração regional.
Private Function DataInvariante(ByVal dia As Date) As String
    DataInvariante = Right$("000" & CStr(Year(dia)), 4) & "-" & Pad2(Month(dia)) & "-" & Pad2(Day(dia))
End Function

' HHMMSS a partir dos segundos do dia.
Private Function HoraCompacta(ByVal segundos As Long) As String
    HoraCompacta = Pad2(segundos \ 3600) & Pad2((segundos \ 60) Mod 60) & Pad2(segundos Mod 60)
End Function

' AAAA-MM-DD hh:nn:ss (usado só quando um metadado chega como Date).
Private Function FormatarMomento(ByVal momento As Date) As String
    Dim dia As Date
    Dim segundos As Long

    SepararMomento momento, dia, segundos
    FormatarMomento = DataInvariante(dia) & " " & Pad2(segundos \ 3600) & ":" & _
                      Pad2((segundos \ 60) Mod 60) & ":" & Pad2(segundos Mod 60)
End Function

' "AAAA-MM-DD" e "HHMMSS" de um nome de arquivo; False se não forem uma data e
' uma hora reais.
Private Function MomentoDoNome(ByVal sData As String, ByVal sHora As String, ByRef outMomento As Date) As Boolean
    Dim ano As Long, mes As Long, dia As Long
    Dim hh As Long, mi As Long, ss As Long
    Dim d As Date

    If Len(sData) <> 10 Or Len(sHora) <> 6 Then Exit Function
    If Mid$(sData, 5, 1) <> "-" Or Mid$(sData, 8, 1) <> "-" Then Exit Function
    If Not SoDigitos(Left$(sData, 4)) Or Not SoDigitos(Mid$(sData, 6, 2)) Or Not SoDigitos(Right$(sData, 2)) Then Exit Function
    If Not SoDigitos(sHora) Then Exit Function

    ano = CLng(Left$(sData, 4))
    mes = CLng(Mid$(sData, 6, 2))
    dia = CLng(Right$(sData, 2))
    hh = CLng(Left$(sHora, 2))
    mi = CLng(Mid$(sHora, 3, 2))
    ss = CLng(Right$(sHora, 2))

    If ano < 1900 Or mes < 1 Or mes > 12 Or dia < 1 Or dia > 31 Then Exit Function
    If hh > 23 Or mi > 59 Or ss > 59 Then Exit Function

    d = DateSerial(ano, mes, dia)
    If Month(d) <> mes Or Day(d) <> dia Then Exit Function      ' 31/02 e semelhantes

    outMomento = d + TimeSerial(hh, mi, ss)
    MomentoDoNome = True
End Function

Private Function SoDigitos(ByVal s As String) As Boolean
    If Len(s) = 0 Then Exit Function
    SoDigitos = Not (s Like "*[!0-9]*")
End Function

' ------------------------------------------------------------------------------
' Pasta e arquivo (GetAttr não mexe no estado de uma varredura com Dir)
' ------------------------------------------------------------------------------
Private Function NormalizarPasta(ByVal pasta As String, ByVal sep As String) As String
    Dim p As String

    p = Trim$(pasta)
    If Len(p) = 0 Then Exit Function
    If Len(sep) > 0 Then
        If Right$(p, Len(sep)) <> sep Then p = p & sep
    End If
    NormalizarPasta = p
End Function

Private Function PastaExiste(ByVal caminho As String) As Boolean
    Dim atrib As Long

    On Error Resume Next
    atrib = GetAttr(caminho)
    If Err.Number = 0 Then PastaExiste = ((atrib And vbDirectory) <> 0)
    Err.Clear
End Function

' True se já existe algo (arquivo ou pasta) com esse caminho.
Private Function NomeOcupado(ByVal caminho As String) As Boolean
    Dim atrib As Long

    On Error Resume Next
    atrib = GetAttr(caminho)
    NomeOcupado = (Err.Number = 0)
    Err.Clear
End Function

Private Function ArquivoExiste(ByVal caminho As String) As Boolean
    Dim atrib As Long

    If Len(caminho) = 0 Then Exit Function
    On Error Resume Next
    atrib = GetAttr(caminho)
    If Err.Number = 0 Then ArquivoExiste = ((atrib And vbDirectory) = 0)
    Err.Clear
End Function

Private Sub FecharStream(ByRef stm As Object)
    If stm Is Nothing Then Exit Sub
    If stm.State = AD_STATE_OPEN Then stm.Close
    Set stm = Nothing
End Sub

' Lê o arquivo todo como texto UTF-8 (sem o BOM). 1113 se não existir ou falhar.
Private Function LerTextoArquivo(ByVal caminho As String) As String
    Dim stm As Object
    Dim lido As Variant
    Dim texto As String
    Dim descErro As String

    If Not ArquivoExiste(caminho) Then
        Err.Raise ERR_INEXISTENTE, FONTE, MsgInexistente(caminho, vbNullString)
    End If

    On Error GoTo Falha
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = AD_TYPE_TEXT
    stm.Charset = "utf-8"
    stm.Open
    stm.LoadFromFile caminho
    lido = stm.ReadText(AD_READ_ALL)
    FecharStream stm
    On Error GoTo 0

    If Not IsNull(lido) Then texto = CStr(lido)
    ' O ADODB.Stream já descarta o BOM; esta checagem cobre arquivos em que ele
    ' sobrou como U+FEFF (65279).
    If Len(texto) > 0 Then
        If Left$(texto, 1) = ChrW(65279) Then texto = Mid$(texto, 2)
    End If
    LerTextoArquivo = texto
    Exit Function

Falha:
    descErro = Err.Description
    On Error Resume Next
    FecharStream stm
    On Error GoTo 0
    Err.Raise ERR_INEXISTENTE, FONTE, MsgInexistente(caminho, descErro)
End Function

' ------------------------------------------------------------------------------
' Layouts (Output Contract 01) e colunas
' ------------------------------------------------------------------------------

' 1 ou 2; 0 para qualquer outra versão.
Private Function LayoutDaVersao(ByVal versao As String) As Long
    Select Case Trim$(versao)
        Case CSV_VERSAO: LayoutDaVersao = 1
        Case CSV_VERSAO_2027: LayoutDaVersao = 2
        Case Else: LayoutDaVersao = 0
    End Select
End Function

' Chaves do bloco de metadados, na ordem do arquivo, sem #registros e
' #checksum_preco_final_caixa (que vêm sempre no fim do bloco).
Private Function ChavesDoBloco(ByVal layout As Long) As Variant
    If layout = 2 Then
        ChavesDoBloco = Array("versao", "nome_tabela", "numero_tabela", "tipo_frete", "salvo_em", "usuario", _
                              "uf_tabela", "estado_tabela", "demonstrativo", "revisao", "uf_destino", _
                              "pacote_custos", "cotacao_dolar", "regime", "data_vigencia", "municipio_ibge")
    Else
        ChavesDoBloco = Array("versao", "nome_tabela", "numero_tabela", "tipo_frete", "salvo_em", "usuario", _
                              "uf_tabela", "estado_tabela", "demonstrativo", "revisao", "uf_destino", _
                              "pacote_custos", "cotacao_dolar", "regime", "data_vigencia")
    End If
End Function

' Posições (Integration Contract 03) na ordem das colunas do arquivo.
Private Function PosicoesDoArquivo(ByVal layout As Long) As Variant
    If layout = 2 Then
        PosicoesDoArquivo = Array(P_CODIGO, P_DESCRICAO, P_GRUPO, P_QTD, P_PESO, P_BARRAS, _
                                  P_CBS, P_IBS, P_ICMS_ST, P_PRECO_1, P_PRECO_2, P_FINAL_CAIXA, P_FINAL_UNIT)
    Else
        PosicoesDoArquivo = Array(P_CODIGO, P_DESCRICAO, P_GRUPO, P_QTD, P_PESO, P_BARRAS, _
                                  P_IPI, P_ICMS_ST, P_PRECO_1, P_PRECO_2, P_FINAL_CAIXA, P_FINAL_UNIT)
    End If
End Function

' Nome da coluna no cabeçalho; "" para posição que o layout não tem.
Private Function NomeDaColuna(ByVal layout As Long, ByVal pos As Long) As String
    Select Case pos
        Case P_CODIGO:      NomeDaColuna = "codigo"
        Case P_DESCRICAO:   NomeDaColuna = "descricao"
        Case P_GRUPO:       NomeDaColuna = "grupo"
        Case P_QTD:         NomeDaColuna = "qtd_padrao"
        Case P_PESO:        NomeDaColuna = "peso_kg"
        Case P_BARRAS:      NomeDaColuna = "codigo_barras"
        Case P_ICMS_ST:     NomeDaColuna = "icms_st"
        Case P_FINAL_CAIXA: NomeDaColuna = "preco_final_caixa"
        Case P_FINAL_UNIT:  NomeDaColuna = "preco_final_unitario"
        Case P_IPI
            If layout = 1 Then NomeDaColuna = "ipi"
        Case P_PRECO_1
            If layout = 2 Then NomeDaColuna = "preco_sem_cbs_ibs_caixa" Else NomeDaColuna = "preco_base_caixa"
        Case P_PRECO_2
            If layout = 2 Then NomeDaColuna = "preco_sem_cbs_ibs_unitario" Else NomeDaColuna = "preco_base_unitario"
        Case P_CBS
            If layout = 2 Then NomeDaColuna = "cbs"
        Case P_IBS
            If layout = 2 Then NomeDaColuna = "ibs"
    End Select
End Function

Private Function TipoDaPosicao(ByVal pos As Long) As Long
    Select Case pos
        Case P_CODIGO, P_GRUPO:           TipoDaPosicao = T_TEXTO
        Case P_DESCRICAO, P_BARRAS:       TipoDaPosicao = T_TEXTO_ASPAS
        Case P_PRECO_1 To P_FINAL_UNIT:   TipoDaPosicao = T_PRECO
        Case Else:                        TipoDaPosicao = T_NUMERO
    End Select
End Function

' Acha cada coluna do layout no cabeçalho (sem diferenciar maiúsculas) e guarda
' o índice (base 0) em idxPos(posição). 1111 se faltar alguma.
Private Sub MapearCabecalho(ByVal cab As Variant, ByVal layout As Long, ByRef idxPos() As Long)
    Dim nomes As Object
    Dim j As Long
    Dim posicoes As Variant
    Dim pos As Long
    Dim nomeCol As String

    Set nomes = NovoDicionario()
    For j = LBound(cab) To UBound(cab)
        nomes(LCase$(Trim$(CStr(cab(j))))) = j - LBound(cab)
    Next j

    ReDim idxPos(1 To QTD_POSICOES)
    posicoes = PosicoesDoArquivo(layout)
    For j = LBound(posicoes) To UBound(posicoes)
        pos = CLng(posicoes(j))
        nomeCol = NomeDaColuna(layout, pos)
        If Not nomes.Exists(nomeCol) Then
            Err.Raise ERR_FORMATO, FONTE, MsgFormato("coluna obrigat" & ChrW(243) & "ria ausente: " & nomeCol)
        End If
        idxPos(pos) = CLng(nomes(nomeCol))
    Next j
End Sub

' ------------------------------------------------------------------------------
' Metadados
' ------------------------------------------------------------------------------
Private Function NovoDicionario() As Object
    Dim d As Object

    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbTextCompare
    Set NovoDicionario = d
End Function

' Valor de uma chave (já em texto); "" se ausente.
Private Function TextoDaMeta(ByVal meta As Object, ByVal chave As String) As String
    If meta Is Nothing Then Exit Function
    If Not meta.Exists(chave) Then Exit Function
    If IsObject(meta.Item(chave)) Then Exit Function
    TextoDaMeta = TextoDe(meta.Item(chave))
End Function

' "#chave;valor", com o valor em uma linha só (quebras viram espaço) e entre
' aspas quando tiver ; ou ".
Private Function LinhaDeMeta(ByVal chave As String, ByVal valor As String) As String
    valor = Replace(valor, vbCrLf, " ")
    valor = Replace(valor, vbCr, " ")
    valor = Replace(valor, vbLf, " ")
    LinhaDeMeta = "#" & chave & SEP_CAMPO & EscaparCampo(valor)
End Function

' Lê "#chave;valor" para o dicionário (o valor pode estar entre aspas). Chave
' repetida vale a última.
Private Sub RegistrarLinhaDeMeta(ByVal linha As String, ByVal meta As Object)
    Dim campos As Variant
    Dim chave As String
    Dim valor As String
    Dim i As Long

    campos = DividirLinhaCsv(linha)
    If UBound(campos) < LBound(campos) Then Exit Sub
    chave = LCase$(Trim$(Mid$(CStr(campos(LBound(campos))), 2)))
    If Len(chave) = 0 Then Exit Sub

    If UBound(campos) > LBound(campos) Then valor = CStr(campos(LBound(campos) + 1))
    For i = LBound(campos) + 2 To UBound(campos)       ' ; sem aspas no valor: junta de volta
        valor = valor & SEP_CAMPO & CStr(campos(i))
    Next i
    meta(chave) = valor
End Sub

' 1111 se faltar #versao ou se ela não for 1 nem 2. Com exigirIntegridade
' (PriceTable_LerCsv), #registros e #checksum_preco_final_caixa também são
' obrigatórios.
Private Sub ValidarMeta(ByVal meta As Object, ByVal exigirIntegridade As Boolean)
    If Not meta.Exists("versao") Then
        Err.Raise ERR_FORMATO, FONTE, MsgFormato("metadado #versao ausente")
    End If
    If LayoutDaVersao(CStr(meta("versao"))) = 0 Then
        Err.Raise ERR_FORMATO, FONTE, MsgFormato("#versao " & CStr(meta("versao")) & " desconhecida")
    End If
    If exigirIntegridade Then
        If Not meta.Exists("registros") Then
            Err.Raise ERR_FORMATO, FONTE, MsgFormato("metadado #registros ausente")
        End If
        If Not meta.Exists("checksum_preco_final_caixa") Then
            Err.Raise ERR_FORMATO, FONTE, MsgFormato("metadado #checksum_preco_final_caixa ausente")
        End If
    End If
End Sub

' Garante as chaves conhecidas (vazias quando o arquivo não as tem): arquivos da
' versão 1.3, sem #regime, #data_vigencia etc., continuam válidos.
Private Sub PrepararMeta(ByVal meta As Object)
    Dim chave As Variant

    For Each chave In Array("nome_tabela", "numero_tabela", "tipo_frete", "salvo_em", "usuario", "uf_tabela", _
                            "estado_tabela", "demonstrativo", "revisao", "uf_destino", "pacote_custos", _
                            "cotacao_dolar", "regime", "data_vigencia", "municipio_ibge", "registros", _
                            "checksum_preco_final_caixa")
        If Not meta.Exists(CStr(chave)) Then meta(CStr(chave)) = vbNullString
    Next chave
End Sub

' ------------------------------------------------------------------------------
' Matrizes
' ------------------------------------------------------------------------------

' Limites de uma matriz 2D; False se não for.
Private Function LimitesDaMatriz(ByRef m As Variant, ByRef outLin0 As Long, ByRef outCol0 As Long, _
                                 ByRef outNLin As Long, ByRef outNCol As Long) As Boolean
    On Error GoTo NaoEh2D
    outLin0 = LBound(m, 1)
    outCol0 = LBound(m, 2)
    outNLin = UBound(m, 1) - outLin0 + 1
    outNCol = UBound(m, 2) - outCol0 + 1
    LimitesDaMatriz = True
    Exit Function
NaoEh2D:
    LimitesDaMatriz = False
End Function

' ------------------------------------------------------------------------------
' Campos: formatação (gravação)
' ------------------------------------------------------------------------------

' Campo pronto para o arquivo conforme o tipo da coluna.
Private Function CampoDoRegistro(ByVal v As Variant, ByVal tipo As Long) As String
    Select Case tipo
        Case T_NUMERO
            CampoDoRegistro = FormatarNumeroInvariante(v)
        Case T_PRECO
            If EhNumero(v) Then CampoDoRegistro = FormatarNumeroInvariante(Round(CDbl(v), 2))
        Case T_TEXTO_ASPAS
            CampoDoRegistro = CitarCampo(TextoDe(v))
        Case Else
            CampoDoRegistro = EscaparCampo(TextoDe(v))
    End Select
End Function

' True para um valor numérico de verdade (Empty, Null, erro, objeto, Boolean,
' Date e texto não numérico são False).
Private Function EhNumero(ByVal v As Variant) As Boolean
    If IsArray(v) Or IsObject(v) Then Exit Function
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    Select Case VarType(v)
        Case vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDecimal, vbByte
            EhNumero = True
        Case vbString
            If Len(Trim$(CStr(v))) > 0 Then EhNumero = IsNumeric(v)
    End Select
End Function

' Texto de um valor sem depender da configuração regional (CStr de Boolean,
' Date e Double mudam com ela).
Private Function TextoDe(ByVal v As Variant) As String
    If IsArray(v) Or IsObject(v) Then Exit Function
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    Select Case VarType(v)
        Case vbString
            TextoDe = CStr(v)
        Case vbBoolean
            If CBool(v) Then TextoDe = "true" Else TextoDe = "false"
        Case vbDate
            TextoDe = FormatarMomento(CDate(v))
        Case Else
            If EhNumero(v) Then TextoDe = FormatarNumeroInvariante(v) Else TextoDe = CStr(v)
    End Select
End Function

' Str$ usa sempre o ponto decimal. Ele omite o zero à esquerda (".5") e pode
' usar notação científica ("7.92E-04"): os dois casos são normalizados, para o
' arquivo ter sempre "0.5" e "0.000792".
Private Function FormatarNumeroInvariante(ByVal v As Variant) As String
    Dim s As String

    If Not EhNumero(v) Then Exit Function
    s = Trim$(Str$(CDbl(v)))
    If InStr(1, s, "E", vbTextCompare) > 0 Then s = ExpandirNotacaoCientifica(s)
    If Left$(s, 1) = "." Then
        s = "0" & s
    ElseIf Left$(s, 2) = "-." Then
        s = "-0" & Mid$(s, 2)
    End If
    FormatarNumeroInvariante = s
End Function

' "7.92E-04" -> "0.000792"; "1E+15" -> "1000000000000000".
Private Function ExpandirNotacaoCientifica(ByVal s As String) As String
    Dim posE As Long
    Dim mantissa As String
    Dim expoente As Long
    Dim sinal As String
    Dim posPonto As Long
    Dim digitos As String
    Dim inteiros As Long
    Dim resultado As String

    posE = InStr(1, s, "E", vbTextCompare)
    mantissa = Left$(s, posE - 1)
    expoente = CLng(Mid$(s, posE + 1))
    If Left$(mantissa, 1) = "-" Then
        sinal = "-"
        mantissa = Mid$(mantissa, 2)
    End If

    posPonto = InStr(1, mantissa, ".", vbBinaryCompare)
    If posPonto = 0 Then
        digitos = mantissa
        posPonto = Len(mantissa) + 1
    Else
        digitos = Left$(mantissa, posPonto - 1) & Mid$(mantissa, posPonto + 1)
    End If

    inteiros = (posPonto - 1) + expoente               ' dígitos antes do ponto na forma expandida
    If inteiros <= 0 Then
        resultado = "0." & String$(-inteiros, "0") & digitos
    ElseIf inteiros >= Len(digitos) Then
        resultado = digitos & String$(inteiros - Len(digitos), "0")
    Else
        resultado = Left$(digitos, inteiros) & "." & Mid$(digitos, inteiros + 1)
    End If
    ExpandirNotacaoCientifica = sinal & resultado
End Function

' Entre aspas só quando o texto tem ; " ou quebra de linha.
Private Function EscaparCampo(ByVal s As String) As String
    If InStr(1, s, SEP_CAMPO, vbBinaryCompare) > 0 Or InStr(1, s, """", vbBinaryCompare) > 0 _
       Or InStr(1, s, vbCr, vbBinaryCompare) > 0 Or InStr(1, s, vbLf, vbBinaryCompare) > 0 Then
        EscaparCampo = CitarCampo(s)
    Else
        EscaparCampo = s
    End If
End Function

' Sempre entre aspas, com " duplicado.
Private Function CitarCampo(ByVal s As String) As String
    CitarCampo = """" & Replace(s, """", """""") & """"
End Function

' ------------------------------------------------------------------------------
' Campos: leitura
' ------------------------------------------------------------------------------

' CRLF quando o arquivo o tem; senão LF (arquivo reescrito por outro programa).
Private Function SeparadorDeLinha(ByVal texto As String) As String
    If InStr(1, texto, vbCrLf, vbBinaryCompare) > 0 Then
        SeparadorDeLinha = vbCrLf
    Else
        SeparadorDeLinha = vbLf
    End If
End Function

Private Function ContarAspas(ByVal s As String) As Long
    ContarAspas = Len(s) - Len(Replace(s, """", vbNullString))
End Function

' Divide o texto em registros. Uma quebra de linha dentro de aspas (descrição com
' Alt+Enter) não separa registros: as linhas físicas são reunidas até as aspas
' fecharem. Linhas em branco são ignoradas.
' Devolve em ini(i) o número da linha física (base 1) em que o registro i começa.
' 1112 se as aspas de um registro não fecharem.
Private Function QuebrarRegistros(ByVal texto As String, ByVal sepL As String, _
                                  ByRef recs() As String, ByRef ini() As Long) As Long
    Dim fisicas() As String
    Dim i As Long
    Dim n As Long
    Dim inicio As Long
    Dim linhaAtual As String
    Dim acumulado As String
    Dim aberto As Boolean

    If Len(texto) = 0 Then
        ReDim recs(0 To 0)
        ReDim ini(0 To 0)
        Exit Function
    End If

    fisicas = Split(texto, sepL)
    ReDim recs(0 To UBound(fisicas))
    ReDim ini(0 To UBound(fisicas))

    For i = 0 To UBound(fisicas)
        linhaAtual = fisicas(i)
        If aberto Then
            acumulado = acumulado & sepL & linhaAtual
        Else
            acumulado = linhaAtual
            inicio = i + 1
        End If
        If (ContarAspas(linhaAtual) And 1) = 1 Then aberto = Not aberto
        If Not aberto Then
            If Len(Trim$(acumulado)) > 0 Then
                recs(n) = acumulado
                ini(n) = inicio
                n = n + 1
            End If
            acumulado = vbNullString
        End If
    Next i

    If aberto Then
        Err.Raise ERR_LINHA, FONTE, MsgLinha(inicio, "tem aspas que n" & ChrW(227) & "o fecham")
    End If
    QuebrarRegistros = n
End Function

' Divide um registro em campos (base 0), respeitando aspas: dentro de aspas o ;
' é texto e "" é uma aspa. Sem aspas no registro, é um Split simples.
Private Function DividirLinhaCsv(ByVal linha As String) As Variant
    Dim res() As String
    Dim qtd As Long
    Dim n As Long
    Dim i As Long
    Dim p As Long
    Dim atual As String
    Dim temMais As Boolean

    If InStr(1, linha, """", vbBinaryCompare) = 0 Then
        DividirLinhaCsv = Split(linha, SEP_CAMPO)
        Exit Function
    End If

    n = Len(linha)
    ReDim res(0 To 15)
    i = 1
    Do
        atual = vbNullString
        temMais = False
        If i <= n Then
            If Mid$(linha, i, 1) = """" Then
                i = i + 1
                Do                                      ' conteúdo entre aspas
                    p = InStr(i, linha, """", vbBinaryCompare)
                    If p = 0 Then                       ' sem aspa de fechamento
                        atual = atual & Mid$(linha, i)
                        i = n + 1
                        Exit Do
                    End If
                    atual = atual & Mid$(linha, i, p - i)
                    If Mid$(linha, p + 1, 1) = """" Then
                        atual = atual & """"            ' "" dentro de aspas = uma aspa
                        i = p + 2
                    Else
                        i = p + 1
                        Exit Do
                    End If
                Loop
            End If
            ' resto do campo até o próximo ; (campo sem aspas, ou sobra depois das aspas)
            p = InStr(i, linha, SEP_CAMPO, vbBinaryCompare)
            If p > 0 Then
                atual = atual & Mid$(linha, i, p - i)
                i = p + 1
                temMais = True
            Else
                atual = atual & Mid$(linha, i)
                i = n + 1
            End If
        End If
        If qtd > UBound(res) Then ReDim Preserve res(0 To qtd * 2 + 1)
        res(qtd) = atual
        qtd = qtd + 1
    Loop While temMais

    ReDim Preserve res(0 To qtd - 1)
    DividirLinhaCsv = res
End Function

' True para número em formato invariante: sinal opcional, dígitos com no máximo um
' ponto e expoente E opcional. Vírgula, milhar e texto não passam.
Private Function EhNumeroInvariante(ByVal s As String) As Boolean
    Dim i As Long
    Dim n As Long
    Dim c As String
    Dim digitos As Long
    Dim pontos As Long

    s = Trim$(s)
    n = Len(s)
    If n = 0 Then Exit Function

    i = 1
    c = Mid$(s, 1, 1)
    If c = "+" Or c = "-" Then i = 2

    Do While i <= n
        c = Mid$(s, i, 1)
        If c >= "0" And c <= "9" Then
            digitos = digitos + 1
        ElseIf c = "." Then
            pontos = pontos + 1
            If pontos > 1 Then Exit Function
        Else
            Exit Do
        End If
        i = i + 1
    Loop
    If digitos = 0 Then Exit Function
    If i > n Then
        EhNumeroInvariante = True
        Exit Function
    End If

    c = Mid$(s, i, 1)                                  ' expoente
    If c <> "E" And c <> "e" Then Exit Function
    i = i + 1
    If i <= n Then
        c = Mid$(s, i, 1)
        If c = "+" Or c = "-" Then i = i + 1
    End If
    If i > n Then Exit Function
    Do While i <= n
        c = Mid$(s, i, 1)
        If c < "0" Or c > "9" Then Exit Function
        i = i + 1
    Loop
    EhNumeroInvariante = True
End Function

' Val sempre usa o ponto decimal, qualquer que seja a configuração regional.
' Vazio vira Empty (nunca 0). Valide antes com EhNumeroInvariante.
Private Function ParseNumeroInvariante(ByVal s As String) As Variant
    s = Trim$(s)
    If Len(s) = 0 Then
        ParseNumeroInvariante = Empty
    Else
        ParseNumeroInvariante = Val(s)
    End If
End Function

' ------------------------------------------------------------------------------
' Mensagens (acentos via ChrW)
' ------------------------------------------------------------------------------
Private Function MsgFormato(ByVal detalhe As String) As String
    MsgFormato = "Arquivo de precifica" & ChrW(231) & ChrW(227) & "o em formato n" & ChrW(227) & "o reconhecido"
    If Len(detalhe) > 0 Then MsgFormato = MsgFormato & ": " & detalhe
    MsgFormato = MsgFormato & "."
End Function

Private Function MsgLinha(ByVal numeroLinha As Long, ByVal detalhe As String) As String
    MsgLinha = "Linha " & CStr(numeroLinha) & " do arquivo de precifica" & ChrW(231) & ChrW(227) & "o " & detalhe & "."
End Function

Private Function MsgInexistente(ByVal caminho As String, ByVal descErro As String) As String
    MsgInexistente = "Arquivo de precifica" & ChrW(231) & ChrW(227) & "o n" & ChrW(227) & "o encontrado ou ileg" & ChrW(237) & "vel: " & caminho
    If Len(descErro) > 0 Then MsgInexistente = MsgInexistente & " (" & descErro & ")"
    MsgInexistente = MsgInexistente & "."
End Function

Private Function MsgGravacao(ByVal caminho As String, ByVal descErro As String) As String
    MsgGravacao = "N" & ChrW(227) & "o foi poss" & ChrW(237) & "vel gravar o arquivo de precifica" & ChrW(231) & ChrW(227) & "o: " & caminho
    If Len(descErro) > 0 Then MsgGravacao = MsgGravacao & " (" & descErro & ")"
    MsgGravacao = MsgGravacao & "."
End Function

Private Function MsgIntegridade(ByVal detalhe As String) As String
    MsgIntegridade = "Arquivo de precifica" & ChrW(231) & ChrW(227) & "o alterado ou corrompido: " & detalhe & "."
End Function
