Attribute VB_Name = "mod_Engine_NomenclaturaService"
' ==============================================================================
' Módulo: mod_Engine_NomenclaturaService                 [spec-012, Module 1]
' Camada: Application Service / Core (PURA - pronta para DLL)
' Finalidade: Fonte única das regras de nome de pastas e arquivos do Nano Cores
'             (RF-04, RF-05 e RF-06 da spec-012):
'   - Engine_SanitizarNome              : troca \ / : * ? " < > | por "-",
'                                         junta espaços repetidos e apara
'   - Engine_NomePastaTabela            : "NÚMERO - Descrição"
'   - Engine_NomeArquivoDemonstrativo   : "NÚMERO - UF - NOME - REVn.xlsm"
'   - Engine_DecomporNomeDemonstrativo  : número, UF, nome e n do arquivo
'   - Engine_DecomporNomePastaTabela    : número e descrição da pasta
'   - Engine_ProximaRevisao             : max(n) + 1 entre os arquivos do número
'   - Engine_ProximoNumeroLivre         : menor número livre da faixa
'   - Engine_NomeArquivoOrcamento /
'     Engine_DecomporNomeOrcamento      : "ORC-AAAA-SSSS - CLIENTE.xlsm"
'   - Engine_TextoRegistroEngine        : valor de cfg_RegistroEngine (RF-11)
' Regra DLL: nenhum Range/Worksheet/Workbook/Application/ThisWorkbook/MsgBox/
'            UserForm/Dir/MkDir/FSO; nada de disco. Quem lista a pasta entrega
'            os nomes por parâmetro.
' Consumidores: Engine (spec-012) e o demonstrativo, que importa este mesmo
'               módulo para o botão Nova revisão (spec-010, RF-19; spec-012 D2).
' Conformidade: encoding-rules (strings funcionais 100% ASCII).
' ==============================================================================

Option Explicit

Public Const CAMINHO_MAX As Long = 218
Public Const DESCRICAO_MAX As Long = 80

' Separador entre os blocos dos nomes (RF-04)
Private Const SEP_BLOCOS As String = " - "

' Prefixo do bloco de revisão (REVn) e extensão dos arquivos criados
Private Const PREFIXO_REVISAO As String = "REV"
Private Const EXTENSAO_ARQUIVO As String = ".xlsm"

' Prefixo do arquivo de orçamento (ORC-AAAA-SSSS)
Private Const PREFIXO_ORCAMENTO As String = "ORC-"

' Tamanho de cada faixa de numeração (spec-010, RF-16): inicio a inicio + 999
Private Const TAMANHO_FAIXA As Long = 1000

' Maior quantidade de dígitos aceita num número de revisão ou de tabela lido
' de um nome (evita estouro do Long)
Private Const DIGITOS_MAX As Long = 9

' ==============================================================================
' Função: Engine_SanitizarNome
' Finalidade: Preparar descrição, nome ou cliente para virar parte de um nome de
'             pasta ou arquivo (RF-04): os caracteres \ / : * ? " < > | viram
'             "-", espaços repetidos viram um só e as pontas são aparadas.
'             " - " dentro do texto é mantido (NORTE - PIONEIRO). Um resultado
'             que comece ou termine com "-" é erro da validação do plano
'             (spec-012, RF-08), não desta função.
' Exemplo: "A/B: C?" -> "A-B- C-" (Critério 5).
' ==============================================================================
Public Function Engine_SanitizarNome(ByVal texto As String) As String
    Dim invalidos As Variant
    Dim i As Long
    Dim s As String

    invalidos = Array("\", "/", ":", "*", "?", Chr$(34), "<", ">", "|")
    s = texto
    For i = LBound(invalidos) To UBound(invalidos)
        s = Replace(s, invalidos(i), "-")
    Next i

    Do While InStr(1, s, "  ", vbBinaryCompare) > 0
        s = Replace(s, "  ", " ")
    Loop

    Engine_SanitizarNome = Trim$(s)
End Function

' ==============================================================================
' Função: Engine_NomePastaTabela
' Finalidade: Nome da pasta da tabela, "NÚMERO - Descrição" (RF-04), com a
'             descrição sanitizada. Número ou descrição vazios devolvem "".
' ==============================================================================
Public Function Engine_NomePastaTabela(ByVal numero As String, ByVal descricao As String) As String
    Dim n As String
    Dim d As String

    n = Trim$(numero)
    d = Engine_SanitizarNome(descricao)
    If Len(n) = 0 Or Len(d) = 0 Then Exit Function

    Engine_NomePastaTabela = n & SEP_BLOCOS & d
End Function

' ==============================================================================
' Função: Engine_NomeArquivoDemonstrativo
' Finalidade: Nome do arquivo do demonstrativo, "NÚMERO - UF - NOME - REVn.xlsm"
'             (RF-04), com o nome sanitizado, a UF em maiúsculas e n sem zeros
'             à esquerda. Número, UF ou nome vazios, ou revisão menor que 1,
'             devolvem "".
' Exemplo: ("1002", "PR", "DEMAIS REGIÕES", 11) -> "1002 - PR - DEMAIS REGIÕES - REV11.xlsm"
' ==============================================================================
Public Function Engine_NomeArquivoDemonstrativo(ByVal numero As String, ByVal uf As String, _
                                                ByVal nome As String, ByVal revisao As Long) As String
    Dim n As String
    Dim u As String
    Dim nm As String

    n = Trim$(numero)
    u = UCase$(Trim$(uf))
    nm = Engine_SanitizarNome(nome)
    If Len(n) = 0 Or Len(u) = 0 Or Len(nm) = 0 Or revisao < 1 Then Exit Function

    Engine_NomeArquivoDemonstrativo = n & SEP_BLOCOS & u & SEP_BLOCOS & nm & SEP_BLOCOS & _
                                      PREFIXO_REVISAO & CStr(revisao) & EXTENSAO_ARQUIVO
End Function

' ==============================================================================
' Função: Engine_DecomporNomeDemonstrativo
' Finalidade: Reconhecer o padrão "NÚMERO - UF - NOME - REVn" (RF-05), com ou
'             sem extensão: 4 blocos ou mais separados por " - "; o 1º só com
'             dígitos, o 2º com 2 letras, o último REV seguido de dígitos (sem
'             diferenciar maiúsculas, n >= 1) e os do meio, reunidos com " - ",
'             formam o nome. Mesma regra da derivação da spec-010 (RF-15).
' Retorno: True no padrão; fora dele, False e todas as saídas vazias (0).
' Exemplos: "1010 - PR - NORTE - PIONEIRO - REV4.xlsm" -> 1010, PR,
'           "NORTE - PIONEIRO", 4; "... - rev12.xlsm" -> 12;
'           "1002 - PR - X.xlsm" -> False.
' ==============================================================================
Public Function Engine_DecomporNomeDemonstrativo(ByVal nomeArquivo As String, ByRef outNumero As String, ByRef outUf As String, _
                                                 ByRef outNome As String, ByRef outRevisao As Long) As Boolean
    Dim base As String
    Dim blocos() As String
    Dim ultimo As Long
    Dim numero As String
    Dim uf As String
    Dim revisao As String
    Dim digitosRevisao As String
    Dim nome As String
    Dim i As Long

    outNumero = vbNullString
    outUf = vbNullString
    outNome = vbNullString
    outRevisao = 0

    base = SemExtensao(Trim$(nomeArquivo))
    blocos = Split(base, SEP_BLOCOS)
    ultimo = UBound(blocos)
    If ultimo - LBound(blocos) < 3 Then Exit Function      ' menos de 4 blocos (Split("") dá UBound -1)

    numero = Trim$(blocos(LBound(blocos)))
    uf = UCase$(Trim$(blocos(LBound(blocos) + 1)))
    revisao = UCase$(Trim$(blocos(ultimo)))

    If Not SoDigitos(numero) Or Len(numero) > DIGITOS_MAX Then Exit Function
    If Len(uf) <> 2 Or uf Like "*[!A-Z]*" Then Exit Function
    If Len(revisao) <= Len(PREFIXO_REVISAO) Then Exit Function
    If Left$(revisao, Len(PREFIXO_REVISAO)) <> PREFIXO_REVISAO Then Exit Function
    digitosRevisao = Mid$(revisao, Len(PREFIXO_REVISAO) + 1)
    If Not SoDigitos(digitosRevisao) Or Len(digitosRevisao) > DIGITOS_MAX Then Exit Function
    If CLng(digitosRevisao) < 1 Then Exit Function

    nome = Trim$(blocos(LBound(blocos) + 2))
    For i = LBound(blocos) + 3 To ultimo - 1
        nome = nome & SEP_BLOCOS & Trim$(blocos(i))
    Next i
    If Len(nome) = 0 Then Exit Function

    outNumero = numero
    outUf = uf
    outNome = nome
    outRevisao = CLng(digitosRevisao)
    Engine_DecomporNomeDemonstrativo = True
End Function

' ==============================================================================
' Função: Engine_DecomporNomePastaTabela
' Finalidade: Reconhecer "NÚMERO - Descrição" (RF-04): número só com dígitos
'             antes do primeiro " - " e descrição não vazia depois dele.
' Retorno: True no padrão; fora dele, False e saídas vazias.
' ==============================================================================
Public Function Engine_DecomporNomePastaTabela(ByVal nomePasta As String, ByRef outNumero As String, _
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
    If Not SoDigitos(numero) Or Len(numero) > DIGITOS_MAX Or Len(descricao) = 0 Then Exit Function

    outNumero = numero
    outDescricao = descricao
    Engine_DecomporNomePastaTabela = True
End Function

' ==============================================================================
' Função: Engine_ProximaRevisao
' Finalidade: max(n) + 1 entre os arquivos do número informado (RF-05), ou 1 se
'             não houver nenhum. Arquivos fora do padrão ou de outro número são
'             ignorados. Os números são comparados como inteiros ("01002" e
'             "1002" são o mesmo).
' Parâmetros: nomesArquivos - Collection de nomes de arquivo (só o nome, com ou
'             sem extensão); Nothing equivale a vazia.
' Exemplo: REV1, REV3 e REV10 -> 11 (Critério 12).
' ==============================================================================
Public Function Engine_ProximaRevisao(ByVal nomesArquivos As Collection, ByVal numero As String) As Long
    Dim item As Variant
    Dim alvo As String
    Dim nArq As String, ufArq As String, nomeArq As String
    Dim revArq As Long
    Dim maior As Long

    alvo = NumeroNormalizado(numero)
    If Not nomesArquivos Is Nothing And Len(alvo) > 0 Then
        For Each item In nomesArquivos
            If Not IsObject(item) Then
                If VarType(item) = vbString Then
                    If Engine_DecomporNomeDemonstrativo(CStr(item), nArq, ufArq, nomeArq, revArq) Then
                        If NumeroNormalizado(nArq) = alvo Then
                            If revArq > maior Then maior = revArq
                        End If
                    End If
                End If
            End If
        Next item
    End If

    Engine_ProximaRevisao = maior + 1
End Function

' ==============================================================================
' Função: Engine_ProximoNumeroLivre
' Finalidade: Menor número da faixa [inicioFaixa, inicioFaixa + 999] que não
'             está em ocupados (RF-06), ou "" se a faixa estiver cheia. A
'             primeira posição da faixa é um número comum.
' Parâmetros: ocupados - Scripting.Dictionary cujas chaves são os números
'             ocupados, como texto ("1002") ou número (1002); Nothing equivale
'             a vazio.
' ==============================================================================
Public Function Engine_ProximoNumeroLivre(ByVal ocupados As Object, ByVal inicioFaixa As Long) As String
    Dim usados As Object
    Dim chave As Variant
    Dim n As Long

    ' Normaliza as chaves para Long, para que "1002", "01002" e 1002 coincidam
    Set usados = CreateObject("Scripting.Dictionary")
    If Not ocupados Is Nothing Then
        For Each chave In ocupados.Keys
            n = NumeroComoLong(chave)
            If n > 0 Then usados(n) = True
        Next chave
    End If

    For n = inicioFaixa To inicioFaixa + TAMANHO_FAIXA - 1
        If Not usados.Exists(n) Then
            Engine_ProximoNumeroLivre = CStr(n)
            Exit Function
        End If
    Next n
End Function

' ==============================================================================
' Função: Engine_NomeArquivoOrcamento
' Finalidade: "ORC-AAAA-SSSS - CLIENTE.xlsm" (RF-04), com SSSS de 4 dígitos com
'             zeros à esquerda e o cliente sanitizado. Ano fora de 1900-9999,
'             sequência fora de 1-9999 ou cliente vazio devolvem "".
' ==============================================================================
Public Function Engine_NomeArquivoOrcamento(ByVal ano As Long, ByVal sequencia As Long, ByVal cliente As String) As String
    Dim c As String

    c = Engine_SanitizarNome(cliente)
    If ano < 1900 Or ano > 9999 Or sequencia < 1 Or sequencia > 9999 Or Len(c) = 0 Then Exit Function

    Engine_NomeArquivoOrcamento = PREFIXO_ORCAMENTO & Format$(ano, "0000") & "-" & Format$(sequencia, "0000") & _
                                  SEP_BLOCOS & c & EXTENSAO_ARQUIVO
End Function

' ==============================================================================
' Função: Engine_DecomporNomeOrcamento
' Finalidade: Reconhecer "ORC-AAAA-SSSS - CLIENTE", com ou sem extensão (sem
'             diferenciar maiúsculas no prefixo), e devolver ano e sequência.
' Retorno: True no padrão; fora dele, False e saídas 0.
' ==============================================================================
Public Function Engine_DecomporNomeOrcamento(ByVal nomeArquivo As String, ByRef outAno As Long, _
                                             ByRef outSequencia As Long) As Boolean
    Dim base As String
    Dim codigo As String
    Dim cliente As String
    Dim pos As Long
    Dim partes() As String

    outAno = 0
    outSequencia = 0

    base = SemExtensao(Trim$(nomeArquivo))
    pos = InStr(1, base, SEP_BLOCOS, vbBinaryCompare)
    If pos = 0 Then Exit Function
    codigo = UCase$(Trim$(Left$(base, pos - 1)))
    cliente = Trim$(Mid$(base, pos + Len(SEP_BLOCOS)))
    If Len(cliente) = 0 Then Exit Function

    If Left$(codigo, Len(PREFIXO_ORCAMENTO)) <> PREFIXO_ORCAMENTO Then Exit Function
    partes = Split(Mid$(codigo, Len(PREFIXO_ORCAMENTO) + 1), "-")
    If UBound(partes) <> 1 Then Exit Function
    If Len(partes(0)) <> 4 Or Not SoDigitos(partes(0)) Then Exit Function
    If Len(partes(1)) <> 4 Or Not SoDigitos(partes(1)) Then Exit Function
    If CLng(partes(1)) < 1 Then Exit Function

    outAno = CLng(partes(0))
    outSequencia = CLng(partes(1))
    Engine_DecomporNomeOrcamento = True
End Function

' ==============================================================================
' Função: Engine_TextoRegistroEngine
' Finalidade: Valor do nome definido cfg_RegistroEngine (RF-11):
'             CRIADO|<yyyy-mm-dd hh:nn:ss>|<usuario>|<tipo>|<versao_modelo>,
'             com tipo NOVO ou HERANCA:<numero origem>. Data com separadores
'             literais, independente da localidade do Windows.
' ==============================================================================
Public Function Engine_TextoRegistroEngine(ByVal momento As Date, ByVal usuario As String, _
                                           ByVal tipo As String, ByVal versaoModelo As String) As String
    Engine_TextoRegistroEngine = "CRIADO|" & Format$(momento, "yyyy\-mm\-dd hh\:nn\:ss") & "|" & _
                                 usuario & "|" & tipo & "|" & versaoModelo
End Function

' ==============================================================================
' Auxiliares privados
' ==============================================================================
Private Function SoDigitos(ByVal s As String) As Boolean
    If Len(s) = 0 Then Exit Function
    SoDigitos = Not (s Like "*[!0-9]*")
End Function

' Tira a extensão ("x.xlsm" -> "x"); um ponto no início não conta como extensão.
Private Function SemExtensao(ByVal nomeArquivo As String) As String
    Dim pos As Long
    pos = InStrRev(nomeArquivo, ".")
    If pos > 1 Then
        SemExtensao = Left$(nomeArquivo, pos - 1)
    Else
        SemExtensao = nomeArquivo
    End If
End Function

' Número de tabela como texto sem zeros à esquerda ("01002" -> "1002"); "" se
' não for só dígitos.
Private Function NumeroNormalizado(ByVal numero As String) As String
    Dim n As Long
    n = NumeroComoLong(Trim$(numero))
    If n > 0 Then NumeroNormalizado = CStr(n)
End Function

' Chave de número (texto só com dígitos ou número inteiro) como Long; 0 se não
' for um número inteiro positivo.
Private Function NumeroComoLong(ByVal v As Variant) As Long
    Dim s As String
    If IsObject(v) Then Exit Function
    If IsNull(v) Or IsEmpty(v) Or IsError(v) Then Exit Function
    s = Trim$(CStr(v))
    If Not SoDigitos(s) Or Len(s) > DIGITOS_MAX Then Exit Function
    NumeroComoLong = CLng(s)
End Function
