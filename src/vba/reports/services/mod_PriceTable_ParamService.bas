Attribute VB_Name = "mod_PriceTable_ParamService"
' ==============================================================================
' Módulo: mod_PriceTable_ParamService
' Camada: Application Service / Core (PURA - pronta para DLL)  [spec-010, Module 1]
' Finalidade: Regras da identificação da precificação (nome, número, tipo de
'             frete e cotação do dólar), sem planilha, forma ou formulário:
'   - PriceTable_IdentificacaoValida  : nome, faixa do número e frete CIF/FOB
'   - PriceTable_DerivarIdentificacao : sugestões tiradas do nome do arquivo e
'                                       das pastas (RF-15, Input Contract 01B)
'   - PriceTable_ValidarIdentificacao : avisos do RF-16 (não bloqueiam)
'   - PriceTable_TextoIdentificacao   : texto da caixa da coluna A (RF-05)
'   - PriceTable_CotacaoValida /
'     PriceTable_FormatarCotacao      : cotação do dólar das Exportações (RF-20)
'   - PriceTable_PastaDoCaminho /
'     PriceTable_MesmaPasta           : estado da identificação (RF-03)
'   - PriceTable_OrdenarPorDataDesc   : lista do frmSelecionarPrecificacao
' Regra DLL: nenhum Range/Worksheet/Shape/Application/ThisWorkbook/MsgBox/
'            UserForm; o separador de pasta chega por parâmetro.
' Dependências: mod_PriceTable_Regioes (faixas, RemoverAcentos).
' Consumidores: spec-010 (adapter e formulários), spec-011 (revisão do
'               demonstrativo) e spec-008. Importado também no Engine.
' Conformidade: encoding-rules (strings funcionais 100% ASCII, acentos via ChrW).
' ==============================================================================

Option Explicit

Public Const NOME_MAX As Long = 60
Public Const NUMERO_MAX As Long = 5
Public Const FRETE_CIF As String = "CIF"
Public Const FRETE_FOB As String = "FOB"

' Tamanho mínimo do número da tabela (RF-02: 4 ou 5 dígitos)
Private Const NUMERO_MIN As Long = 4

' Casas decimais aceitas na cotação do dólar (RF-20)
Private Const COTACAO_CASAS As Long = 4

' Separador entre os blocos do nome do arquivo e da pasta da tabela
Private Const SEP_BLOCOS As String = " - "

' Prefixo do bloco de revisão no nome do arquivo (REVn)
Private Const PREFIXO_REVISAO As String = "REV"

' Chaves do dicionário DerivacaoIdentificacao (Input Contract 01B)
Private Const CH_NUMERO As String = "numero"
Private Const CH_UF As String = "uf"
Private Const CH_NOME As String = "nome"
Private Const CH_REVISAO As String = "revisao"
Private Const CH_NUMERO_PASTA As String = "numero_pasta"
Private Const CH_ESTADO_PASTA As String = "estado_pasta"
Private Const CH_PASTA_TABELA As String = "pasta_tabela"
' Número do nome do arquivo, guardado à parte porque a sugestão "numero" passa
' a ser a da pasta quando os dois divergem (RF-15, spec-012 D3) e o aviso do
' RF-16 precisa citar o número do arquivo.
Private Const CH_NUMERO_ARQUIVO As String = "numero_arquivo"

' Coluna da data na lista do Integration Contract 02 (1-based: 4ª coluna)
Private Const COL_DATA_LISTA As Long = 4

' ==============================================================================
' Função: PriceTable_TiposFrete
' Finalidade: Itens da lista fechada cmbTipoFrete, na ordem de exibição.
' ==============================================================================
Public Function PriceTable_TiposFrete() As Variant
    PriceTable_TiposFrete = Array(FRETE_CIF, FRETE_FOB)
End Function

' ==============================================================================
' Função: PriceTable_IdentificacaoValida
' Finalidade: True quando a identificação pode ser gravada (RF-02, RF-18):
'   - nome sem vbCr/vbLf e, sem espaços nas pontas, com 1 a NOME_MAX caracteres;
'   - número só com dígitos, 4 a NUMERO_MAX caracteres, dentro de uma faixa do
'     RF-16 (espaços nas pontas são ignorados);
'   - tipo de frete exatamente "CIF" ou "FOB" (maiúsculas).
' A cotação do dólar não entra aqui: ela só é exigida no salvamento (RF-03).
' ==============================================================================
Public Function PriceTable_IdentificacaoValida(ByVal nome As String, ByVal numero As String, _
                                               ByVal tipoFrete As String) As Boolean
    Dim nomeLimpo As String
    Dim numeroLimpo As String
    Dim uf As String
    Dim estado As String

    If InStr(1, nome, vbCr, vbBinaryCompare) > 0 Then Exit Function
    If InStr(1, nome, vbLf, vbBinaryCompare) > 0 Then Exit Function

    nomeLimpo = Trim$(nome)
    If Len(nomeLimpo) = 0 Or Len(nomeLimpo) > NOME_MAX Then Exit Function

    numeroLimpo = Trim$(numero)
    If Len(numeroLimpo) < NUMERO_MIN Or Len(numeroLimpo) > NUMERO_MAX Then Exit Function
    If Not PriceTable_RegiaoDoNumero(numeroLimpo, uf, estado) Then Exit Function

    If tipoFrete <> FRETE_CIF And tipoFrete <> FRETE_FOB Then Exit Function

    PriceTable_IdentificacaoValida = True
End Function

' ==============================================================================
' Função: PriceTable_DerivarIdentificacao
' Finalidade: Sugerir a identificação a partir de ThisWorkbook.FullName (RF-15):
'   1. Nome do arquivo "NÚMERO - UF - NOME - REVn" (sem a extensão): número só
'      com dígitos, UF de 2 letras, último bloco REV + dígitos (sem diferenciar
'      maiúsculas) e os blocos do meio, reunidos com " - ", formam o nome.
'   2. Pasta da tabela "NÚMERO - Descrição": número e nome quando o arquivo não
'      segue o padrão.
'   3. Pasta do estado (pai da pasta da tabela): só para a validação do RF-16.
' Prioridade (spec-012, D3): se o número do arquivo diverge do número da pasta
' da tabela, a sugestão "numero" usa o da pasta; nome e UF continuam do arquivo.
' Parâmetros:
'   - fullName: caminho completo do arquivo
'   - sep     : separador de pasta (Application.PathSeparator no adapter)
' Retorno: Scripting.Dictionary (vbTextCompare) com as chaves do Input Contract
'          01B (numero, uf, nome, revisao, numero_pasta, estado_pasta,
'          pasta_tabela) e mais numero_arquivo. Toda chave existe sempre; parte
'          fora do padrão fica "". Arquivo nunca salvo (sem separador no
'          caminho) devolve todas as chaves vazias. Nunca gera erro de parsing.
' Observação: estado_pasta só é preenchido quando a pasta da tabela segue o
'             padrão "NÚMERO - Descrição", para não comparar a faixa com uma
'             pasta qualquer (por exemplo, Documentos).
' ==============================================================================
Public Function PriceTable_DerivarIdentificacao(ByVal fullName As String, ByVal sep As String) As Object
    Dim d As Object
    Dim caminho As String
    Dim pos As Long
    Dim pasta As String
    Dim arquivo As String
    Dim baseArquivo As String
    Dim nomePastaTabela As String
    Dim pastaPai As String
    Dim estadoPasta As String
    Dim numeroPasta As String
    Dim descricaoPasta As String
    Dim numeroArq As String
    Dim ufArq As String
    Dim nomeArq As String
    Dim revisaoArq As String

    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbTextCompare
    d(CH_NUMERO) = vbNullString
    d(CH_UF) = vbNullString
    d(CH_NOME) = vbNullString
    d(CH_REVISAO) = vbNullString
    d(CH_NUMERO_PASTA) = vbNullString
    d(CH_ESTADO_PASTA) = vbNullString
    d(CH_PASTA_TABELA) = vbNullString
    d(CH_NUMERO_ARQUIVO) = vbNullString
    Set PriceTable_DerivarIdentificacao = d

    If Len(sep) = 0 Then Exit Function
    caminho = Trim$(fullName)
    pos = InStrRev(caminho, sep)
    If pos = 0 Then Exit Function                      ' arquivo nunca salvo

    pasta = Left$(caminho, pos - 1)
    arquivo = Mid$(caminho, pos + Len(sep))
    d(CH_PASTA_TABELA) = pasta

    ' --- Pasta da tabela ("NÚMERO - Descrição") e pasta do estado (pai) ---
    pos = InStrRev(pasta, sep)
    If pos > 0 Then
        nomePastaTabela = Mid$(pasta, pos + Len(sep))
        pastaPai = Left$(pasta, pos - 1)
    Else
        nomePastaTabela = pasta
        pastaPai = vbNullString
    End If

    If DecomporPastaTabela(nomePastaTabela, numeroPasta, descricaoPasta) Then
        d(CH_NUMERO_PASTA) = numeroPasta
        If Len(pastaPai) > 0 Then
            pos = InStrRev(pastaPai, sep)
            estadoPasta = Trim$(Mid$(pastaPai, pos + Len(sep)))
            If InStr(1, estadoPasta, ":", vbBinaryCompare) > 0 Then estadoPasta = vbNullString  ' raiz de unidade
            d(CH_ESTADO_PASTA) = estadoPasta
        End If
    End If

    ' --- Nome do arquivo ("NÚMERO - UF - NOME - REVn") ---
    pos = InStrRev(arquivo, ".")
    If pos > 1 Then baseArquivo = Left$(arquivo, pos - 1) Else baseArquivo = arquivo

    If DecomporNomeArquivo(baseArquivo, numeroArq, ufArq, nomeArq, revisaoArq) Then
        d(CH_NUMERO_ARQUIVO) = numeroArq
        d(CH_UF) = ufArq
        d(CH_NOME) = nomeArq
        d(CH_REVISAO) = revisaoArq
        If Len(numeroPasta) > 0 And numeroPasta <> numeroArq Then
            d(CH_NUMERO) = numeroPasta                 ' spec-012 D3: vale a pasta
        Else
            d(CH_NUMERO) = numeroArq
        End If
    ElseIf Len(numeroPasta) > 0 Then
        d(CH_NUMERO) = numeroPasta
        d(CH_NOME) = descricaoPasta
    End If
End Function

' ==============================================================================
' Função: PriceTable_ValidarIdentificacao
' Finalidade: Avisos do RF-16 para o número digitado, na ordem da spec:
'   1. número fora das faixas;
'   2. estado da faixa diferente do nome da pasta do estado;
'   3. UF do nome do arquivo diferente da UF da faixa;
'   4. número digitado diferente do número do arquivo ou da pasta da tabela;
'   5. estado de destino (AreaCartoes!E9) diferente do estado da faixa
'      (não se aplica à faixa de Exportações).
' Nomes de estado são comparados sem acento (RemoverAcentos) e sem diferenciar
' maiúsculas; para o aviso 5, a sigla da UF da faixa também é aceita em E9.
' Parâmetros:
'   - numero       : número digitado (vazio não gera aviso: o Salvar já fica
'                    desabilitado pelo PriceTable_IdentificacaoValida)
'   - derivacao    : dicionário de PriceTable_DerivarIdentificacao (Nothing ok)
'   - estadoDestino: valor de AreaCartoes!E9 ("" quando não houver)
' Retorno: Collection de String (vazia quando não há avisos).
' ==============================================================================
Public Function PriceTable_ValidarIdentificacao(ByVal numero As String, ByVal derivacao As Object, _
                                                ByVal estadoDestino As String) As Collection
    Dim avisos As New Collection
    Dim n As String
    Dim ufFaixa As String
    Dim estadoFaixa As String
    Dim estadoPasta As String
    Dim ufArquivo As String
    Dim numeroArquivo As String
    Dim numeroPasta As String
    Dim destino As String

    Set PriceTable_ValidarIdentificacao = avisos

    n = Trim$(numero)
    If Len(n) = 0 Then Exit Function

    numeroArquivo = CampoDerivacao(derivacao, CH_NUMERO_ARQUIVO)
    numeroPasta = CampoDerivacao(derivacao, CH_NUMERO_PASTA)

    If Not PriceTable_RegiaoDoNumero(n, ufFaixa, estadoFaixa) Then
        avisos.Add MsgForaDasFaixas()
    Else
        estadoPasta = CampoDerivacao(derivacao, CH_ESTADO_PASTA)
        If Len(estadoPasta) > 0 Then
            If Not MesmoEstado(estadoPasta, estadoFaixa) Then
                avisos.Add MsgEstadoDaPasta(n, estadoFaixa, estadoPasta)
            End If
        End If

        ufArquivo = CampoDerivacao(derivacao, CH_UF)
        If Len(ufArquivo) > 0 Then
            If StrComp(ufArquivo, ufFaixa, vbTextCompare) <> 0 Then
                avisos.Add MsgUfDoArquivo(n, ufArquivo, ufFaixa)
            End If
        End If
    End If

    ' Número digitado x número do arquivo e da pasta (um aviso por número distinto)
    If Len(numeroArquivo) > 0 And numeroArquivo <> n Then
        avisos.Add MsgNumeroDiferente(n, numeroArquivo)
    End If
    If Len(numeroPasta) > 0 And numeroPasta <> n And numeroPasta <> numeroArquivo Then
        avisos.Add MsgNumeroDiferente(n, numeroPasta)
    End If

    If Len(estadoFaixa) > 0 And ufFaixa <> UF_EXPORTACAO Then
        destino = Trim$(estadoDestino)
        If Len(destino) > 0 Then
            If Not MesmoEstado(destino, estadoFaixa) And StrComp(destino, ufFaixa, vbTextCompare) <> 0 Then
                avisos.Add MsgEstadoDestino(n, destino, estadoFaixa)
            End If
        End If
    End If
End Function

' ==============================================================================
' Função: PriceTable_TextoIdentificacao
' Finalidade: Texto da caixa caixaIdentificacaoPrecificacao (RF-05, RF-14):
'     <NOME>
'     Tabela nº <NÚMERO> · <UF> · <FRETE> · US$ <COTAÇÃO> · <REVn>
'     (confirme a identificação)              <- só quando herdada
' Cada parte vazia é omitida junto com o seu separador " · "; a cotação entra
' só quando maior que zero; linhas vazias também são omitidas.
' ==============================================================================
Public Function PriceTable_TextoIdentificacao(ByVal nome As String, ByVal numero As String, ByVal uf As String, ByVal tipoFrete As String, _
                                              ByVal revisao As String, Optional ByVal herdada As Boolean = False, _
                                              Optional ByVal cotacao As Double = 0) As String
    Dim sepPartes As String
    Dim linha2 As String
    Dim texto As String

    sepPartes = " " & ChrW(183) & " "

    If Len(Trim$(numero)) > 0 Then
        linha2 = "Tabela n" & ChrW(186) & " " & Trim$(numero)
    End If
    linha2 = JuntarParte(linha2, Trim$(uf), sepPartes)
    linha2 = JuntarParte(linha2, Trim$(tipoFrete), sepPartes)
    If cotacao > 0 Then
        linha2 = JuntarParte(linha2, "US$ " & PriceTable_FormatarCotacao(cotacao), sepPartes)
    End If
    linha2 = JuntarParte(linha2, Trim$(revisao), sepPartes)

    texto = JuntarParte(Trim$(nome), linha2, vbLf)
    If herdada Then
        texto = JuntarParte(texto, "(confirme a identifica" & ChrW(231) & ChrW(227) & "o)", vbLf)
    End If
    PriceTable_TextoIdentificacao = texto
End Function

' ==============================================================================
' Função: PriceTable_CotacaoValida
' Finalidade: Validar a cotação do dólar digitada (RF-20): R$ por US$ 1,00,
'             maior que zero, com até 4 casas decimais, separador vírgula ou
'             ponto (um só, com dígitos dos dois lados), sem milhar nem sinal.
'             Espaços nas pontas são ignorados.
' Parâmetros:
'   - texto   : valor digitado ("5,15", "5.15")
'   - outValor: valor convertido (independente da localidade); 0 se inválido
' ==============================================================================
Public Function PriceTable_CotacaoValida(ByVal texto As String, ByRef outValor As Double) As Boolean
    Dim s As String
    Dim pos As Long
    Dim parteInteira As String
    Dim parteDecimal As String
    Dim valor As Double

    outValor = 0#
    s = Trim$(texto)
    If Len(s) = 0 Then Exit Function

    s = Replace(s, ",", ".")
    pos = InStr(1, s, ".", vbBinaryCompare)
    If pos > 0 Then
        parteInteira = Left$(s, pos - 1)
        parteDecimal = Mid$(s, pos + 1)
        If Len(parteDecimal) = 0 Or Len(parteDecimal) > COTACAO_CASAS Then Exit Function
        If parteDecimal Like "*[!0-9]*" Then Exit Function      ' inclui um segundo separador
    Else
        parteInteira = s
    End If
    If Len(parteInteira) = 0 Or Len(parteInteira) > 9 Then Exit Function
    If parteInteira Like "*[!0-9]*" Then Exit Function

    valor = Val(s)                                     ' Val usa sempre o ponto
    If valor <= 0# Then Exit Function

    outValor = valor
    PriceTable_CotacaoValida = True
End Function

' ==============================================================================
' Função: PriceTable_FormatarCotacao
' Finalidade: Exibir a cotação com vírgula e 4 casas ("5,1500"), sem separador
'             de milhar e independente da localidade do Windows.
' ==============================================================================
Public Function PriceTable_FormatarCotacao(ByVal valor As Double) As String
    Dim sinal As String
    Dim escalado As Double
    Dim inteiro As Double
    Dim fracao As Double

    If valor < 0# Then
        sinal = "-"
        valor = -valor
    End If

    escalado = Fix(valor * 10 ^ COTACAO_CASAS + 0.5)   ' arredonda meio para cima
    inteiro = Fix(escalado / 10 ^ COTACAO_CASAS)
    fracao = escalado - inteiro * 10 ^ COTACAO_CASAS
    If escalado = 0# Then sinal = vbNullString

    PriceTable_FormatarCotacao = sinal & Format$(inteiro, "0") & "," & _
                                 Format$(fracao, String$(COTACAO_CASAS, "0"))
End Function

' ==============================================================================
' Função: PriceTable_PastaDoCaminho
' Finalidade: Pasta de um caminho completo (tudo antes do último separador).
'             Sem separador, devolve "".
' ==============================================================================
Public Function PriceTable_PastaDoCaminho(ByVal caminho As String, ByVal sep As String) As String
    Dim pos As Long

    If Len(sep) = 0 Then Exit Function
    pos = InStrRev(caminho, sep)
    If pos > 0 Then PriceTable_PastaDoCaminho = Left$(caminho, pos - 1)
End Function

' ==============================================================================
' Função: PriceTable_MesmaPasta
' Finalidade: True quando a origem gravada (cfg_OrigemIdentificacao) e o
'             arquivo atual estão na mesma pasta, sem diferenciar maiúsculas
'             (RF-03: identificada x herdada). Pasta vazia em qualquer um dos
'             lados devolve False.
' ==============================================================================
Public Function PriceTable_MesmaPasta(ByVal origemGravada As String, ByVal caminhoAtual As String, ByVal sep As String) As Boolean
    Dim pastaOrigem As String
    Dim pastaAtual As String

    pastaOrigem = PriceTable_PastaDoCaminho(Trim$(origemGravada), sep)
    pastaAtual = PriceTable_PastaDoCaminho(Trim$(caminhoAtual), sep)
    If Len(pastaOrigem) = 0 Or Len(pastaAtual) = 0 Then Exit Function

    PriceTable_MesmaPasta = (StrComp(pastaOrigem, pastaAtual, vbTextCompare) = 0)
End Function

' ==============================================================================
' Função: PriceTable_OrdenarPorDataDesc
' Finalidade: Ordenar a lista do Integration Contract 02 (Variant(1 To n,
'             1 To 5), data e hora na 4ª coluna) da mais recente para a mais
'             antiga. Empates mantêm a ordem de origem (ordenação estável).
' Retorno: nova matriz com os mesmos limites. Empty, matriz que não seja 2D ou
'          com menos de 4 colunas devolvem a entrada sem alteração.
'          Datas inválidas vão para o fim.
' ==============================================================================
Public Function PriceTable_OrdenarPorDataDesc(ByVal lista As Variant) As Variant
    Dim lin1 As Long, linN As Long
    Dim col1 As Long, colN As Long
    Dim colData As Long
    Dim n As Long
    Dim ordem() As Long
    Dim chaves() As Double
    Dim i As Long, j As Long, c As Long
    Dim idxAtual As Long
    Dim chaveAtual As Double
    Dim saida() As Variant

    PriceTable_OrdenarPorDataDesc = lista
    If Not IsArray(lista) Then Exit Function
    If Not LimitesDaMatriz(lista, lin1, linN, col1, colN) Then Exit Function

    colData = col1 + COL_DATA_LISTA - 1
    If colData > colN Or linN < lin1 Then Exit Function
    n = linN - lin1 + 1

    ReDim ordem(1 To n)
    ReDim chaves(1 To n)
    For i = 1 To n
        ordem(i) = lin1 + i - 1
        chaves(i) = ChaveDeData(lista(ordem(i), colData))
    Next i

    ' Inserção estável, decrescente (n é pequeno: salvamentos de uma tabela)
    For i = 2 To n
        idxAtual = ordem(i)
        chaveAtual = chaves(i)
        j = i - 1
        Do While j >= 1
            If chaves(j) >= chaveAtual Then Exit Do
            ordem(j + 1) = ordem(j)
            chaves(j + 1) = chaves(j)
            j = j - 1
        Loop
        ordem(j + 1) = idxAtual
        chaves(j + 1) = chaveAtual
    Next i

    ReDim saida(lin1 To linN, col1 To colN)
    For i = 1 To n
        For c = col1 To colN
            saida(lin1 + i - 1, c) = lista(ordem(i), c)
        Next c
    Next i
    PriceTable_OrdenarPorDataDesc = saida
End Function

' ==============================================================================
' Auxiliares privados
' ==============================================================================

' "NÚMERO - Descrição": número só com dígitos e descrição não vazia.
Private Function DecomporPastaTabela(ByVal nomePasta As String, ByRef outNumero As String, _
                                     ByRef outDescricao As String) As Boolean
    Dim pos As Long
    Dim numero As String
    Dim descricao As String

    outNumero = vbNullString
    outDescricao = vbNullString

    pos = InStr(1, nomePasta, SEP_BLOCOS, vbBinaryCompare)
    If pos <= 1 Then Exit Function
    numero = Trim$(Left$(nomePasta, pos - 1))
    descricao = Trim$(Mid$(nomePasta, pos + Len(SEP_BLOCOS)))
    If Not SoDigitos(numero) Or Len(descricao) = 0 Then Exit Function

    outNumero = numero
    outDescricao = descricao
    DecomporPastaTabela = True
End Function

' "NÚMERO - UF - NOME - REVn" (sem extensão). O nome pode ter " - " interno.
Private Function DecomporNomeArquivo(ByVal baseArquivo As String, ByRef outNumero As String, _
                                     ByRef outUf As String, ByRef outNome As String, _
                                     ByRef outRevisao As String) As Boolean
    Dim blocos() As String
    Dim ultimo As Long
    Dim numero As String
    Dim uf As String
    Dim revisao As String
    Dim nome As String
    Dim i As Long

    outNumero = vbNullString
    outUf = vbNullString
    outNome = vbNullString
    outRevisao = vbNullString

    blocos = Split(baseArquivo, SEP_BLOCOS)
    ultimo = UBound(blocos)
    If ultimo - LBound(blocos) < 3 Then Exit Function  ' menos de 4 blocos (Split("") dá UBound -1)

    numero = Trim$(blocos(LBound(blocos)))
    uf = UCase$(Trim$(blocos(LBound(blocos) + 1)))
    revisao = UCase$(Trim$(blocos(ultimo)))

    If Not SoDigitos(numero) Then Exit Function
    If Len(uf) <> 2 Or uf Like "*[!A-Z]*" Then Exit Function
    If Len(revisao) <= Len(PREFIXO_REVISAO) Then Exit Function
    If Left$(revisao, Len(PREFIXO_REVISAO)) <> PREFIXO_REVISAO Then Exit Function
    If Not SoDigitos(Mid$(revisao, Len(PREFIXO_REVISAO) + 1)) Then Exit Function

    nome = Trim$(blocos(LBound(blocos) + 2))
    For i = LBound(blocos) + 3 To ultimo - 1
        nome = nome & SEP_BLOCOS & Trim$(blocos(i))
    Next i
    If Len(nome) = 0 Then Exit Function

    outNumero = numero
    outUf = uf
    outNome = nome
    outRevisao = revisao
    DecomporNomeArquivo = True
End Function

Private Function SoDigitos(ByVal s As String) As Boolean
    If Len(s) = 0 Then Exit Function
    SoDigitos = Not (s Like "*[!0-9]*")
End Function

' Valor de uma chave da derivação; "" para Nothing, chave ausente ou não texto.
Private Function CampoDerivacao(ByVal derivacao As Object, ByVal chave As String) As String
    If derivacao Is Nothing Then Exit Function
    If Not derivacao.Exists(chave) Then Exit Function
    If IsObject(derivacao(chave)) Then Exit Function
    If IsNull(derivacao(chave)) Or IsError(derivacao(chave)) Then Exit Function
    CampoDerivacao = Trim$(CStr(derivacao(chave)))
End Function

Private Function MesmoEstado(ByVal a As String, ByVal b As String) As Boolean
    MesmoEstado = (StrComp(RemoverAcentos(Trim$(a)), RemoverAcentos(Trim$(b)), vbTextCompare) = 0)
End Function

' Acrescenta uma parte não vazia ao texto, com o separador só entre partes.
Private Function JuntarParte(ByVal texto As String, ByVal parte As String, ByVal separador As String) As String
    If Len(parte) = 0 Then
        JuntarParte = texto
    ElseIf Len(texto) = 0 Then
        JuntarParte = parte
    Else
        JuntarParte = texto & separador & parte
    End If
End Function

' Limites de uma matriz 2D; False se não for 2D.
Private Function LimitesDaMatriz(ByVal m As Variant, ByRef lin1 As Long, ByRef linN As Long, _
                                 ByRef col1 As Long, ByRef colN As Long) As Boolean
    On Error GoTo NaoEh2D
    lin1 = LBound(m, 1)
    linN = UBound(m, 1)
    col1 = LBound(m, 2)
    colN = UBound(m, 2)
    LimitesDaMatriz = True
    Exit Function
NaoEh2D:
    LimitesDaMatriz = False
End Function

' Data da lista como número (Date, serial numérico ou texto de data); valores
' inválidos ficam com a menor chave possível, para irem ao fim da lista.
Private Function ChaveDeData(ByVal v As Variant) As Double
    ChaveDeData = -1E+300
    If IsObject(v) Then Exit Function
    Select Case VarType(v)
        Case vbDate, vbDouble, vbSingle, vbLong, vbInteger, vbCurrency, vbDecimal, vbByte
            ChaveDeData = CDbl(v)
        Case vbString
            If IsDate(v) Then ChaveDeData = CDbl(CDate(v))
    End Select
End Function

' ------------------------------------------------------------------------------
' Mensagens dos avisos do RF-16 (acentos via ChrW)
' ------------------------------------------------------------------------------
Private Function MsgForaDasFaixas() As String
    MsgForaDasFaixas = "N" & ChrW(250) & "mero fora das faixas de tabela conhecidas."
End Function

Private Function MsgEstadoDaPasta(ByVal numero As String, ByVal estadoFaixa As String, ByVal estadoPasta As String) As String
    MsgEstadoDaPasta = "A tabela " & numero & " pertence a " & estadoFaixa & _
                       ", mas o arquivo est" & ChrW(225) & " na pasta " & estadoPasta & "."
End Function

Private Function MsgUfDoArquivo(ByVal numero As String, ByVal ufArquivo As String, ByVal ufFaixa As String) As String
    MsgUfDoArquivo = "O nome do arquivo indica " & ufArquivo & ", mas a tabela " & numero & _
                     " " & ChrW(233) & " de " & ufFaixa & "."
End Function

Private Function MsgNumeroDiferente(ByVal numeroDigitado As String, ByVal numeroReferencia As String) As String
    MsgNumeroDiferente = "O n" & ChrW(250) & "mero digitado (" & numeroDigitado & ") " & ChrW(233) & _
                         " diferente do n" & ChrW(250) & "mero do arquivo/pasta (" & numeroReferencia & ")."
End Function

Private Function MsgEstadoDestino(ByVal numero As String, ByVal destino As String, ByVal estadoFaixa As String) As String
    MsgEstadoDestino = "A UF de destino da precifica" & ChrW(231) & ChrW(227) & "o " & ChrW(233) & " " & destino & _
                       ", mas a tabela " & numero & " " & ChrW(233) & " de " & estadoFaixa & "."
End Function
