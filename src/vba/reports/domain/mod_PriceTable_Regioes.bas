Attribute VB_Name = "mod_PriceTable_Regioes"
' ==============================================================================
' Módulo: mod_PriceTable_Regioes
' Camada: Domínio Puro (pronto para DLL)                [spec-010, Module 1B]
' Finalidade: Fonte única da tabela de faixas de numeração por estado (RF-16).
'   - PriceTable_RegiaoDoNumero : UF e estado da faixa de um número de tabela
'   - PriceTable_EstadoDaUf     : nome do estado (nome da pasta) de uma UF
'   - PriceTable_EhExportacao   : True para a faixa de Exportações (28000-28999)
'   - RemoverAcentos            : tira acentos para comparar nomes de estado
' Cada faixa cobre 1.000 números: de <início> a <início> + 999.
' Consumidores: spec-010 (formulário e caixa), spec-011 (metadados e catálogo),
'               spec-008 (nome do PDF e tabelas em US$) e spec-012 (Engine).
'               O mesmo .bas é importado no Engine e nos demonstrativos.
' Regra DLL: nenhum Range/Worksheet/Application/ThisWorkbook/MsgBox.
' Conformidade: encoding-rules (strings funcionais 100% ASCII, acentos via ChrW).
' ==============================================================================

Option Explicit

Public Const UF_EXPORTACAO As String = "EX"

' Tamanho de cada faixa (início até início + 999)
Private Const TAMANHO_FAIXA As Long = 1000

' Posições dentro de cada item da tabela de faixas
Private Const POS_INICIO As Long = 0
Private Const POS_UF As Long = 1
Private Const POS_ESTADO As Long = 2

' Tabela de faixas montada uma única vez (o formulário consulta a cada tecla)
Private mFaixas As Variant

' ==============================================================================
' Função: PriceTable_RegiaoDoNumero
' Finalidade: Encontrar a faixa do RF-16 que contém o número da tabela
'             (inicio <= n <= inicio + 999).
' Parâmetros:
'   - numero   : texto do número (espaços nas pontas são ignorados; só dígitos)
'   - outUf    : UF da faixa ("" quando não encontrada)
'   - outEstado: nome do estado / nome da pasta ("" quando não encontrada)
' Retorno: True se o número pertence a alguma faixa. Texto vazio, não numérico
'          ou fora de todas as faixas devolve False, com outUf e outEstado vazios.
' ==============================================================================
Public Function PriceTable_RegiaoDoNumero(ByVal numero As String, ByRef outUf As String, _
                                          ByRef outEstado As String) As Boolean
    Dim s As String
    Dim n As Long
    Dim faixas As Variant
    Dim i As Long
    Dim inicio As Long

    outUf = vbNullString
    outEstado = vbNullString

    s = Trim$(numero)
    If Len(s) = 0 Or Len(s) > 9 Then Exit Function      ' 9 dígitos cabem em Long
    If s Like "*[!0-9]*" Then Exit Function
    n = CLng(s)

    faixas = TabelaDeFaixas()
    For i = LBound(faixas) To UBound(faixas)
        inicio = faixas(i)(POS_INICIO)
        If n >= inicio And n <= inicio + TAMANHO_FAIXA - 1 Then
            outUf = faixas(i)(POS_UF)
            outEstado = faixas(i)(POS_ESTADO)
            PriceTable_RegiaoDoNumero = True
            Exit Function
        End If
    Next i
End Function

' ==============================================================================
' Função: PriceTable_EstadoDaUf
' Finalidade: Nome do estado (nome da pasta do estado) de uma UF do RF-16,
'             sem diferenciar maiúsculas. UF desconhecida ou vazia devolve "".
' ==============================================================================
Public Function PriceTable_EstadoDaUf(ByVal uf As String) As String
    Dim alvo As String
    Dim faixas As Variant
    Dim i As Long

    alvo = Trim$(uf)
    If Len(alvo) = 0 Then Exit Function

    faixas = TabelaDeFaixas()
    For i = LBound(faixas) To UBound(faixas)
        If StrComp(faixas(i)(POS_UF), alvo, vbTextCompare) = 0 Then
            PriceTable_EstadoDaUf = faixas(i)(POS_ESTADO)
            Exit Function
        End If
    Next i
End Function

' ==============================================================================
' Função: PriceTable_EhExportacao
' Finalidade: True quando o número pertence à faixa de Exportações
'             (28000-28999, UF_EXPORTACAO).
' ==============================================================================
Public Function PriceTable_EhExportacao(ByVal numero As String) As Boolean
    Dim uf As String
    Dim estado As String

    If PriceTable_RegiaoDoNumero(numero, uf, estado) Then
        PriceTable_EhExportacao = (uf = UF_EXPORTACAO)
    End If
End Function

' ==============================================================================
' Função: PriceTable_ListarRegioes
' Finalidade: Todas as faixas do RF-16, na ordem da spec, para quem precisa
'             percorrer os estados (por exemplo, o Engine da spec-012).
' Retorno: Variant(1 To n, 1 To 4) com (1) início, (2) fim, (3) UF e
'          (4) estado (nome da pasta no servidor).
' ==============================================================================
Public Function PriceTable_ListarRegioes() As Variant
    Dim faixas As Variant
    Dim resultado() As Variant
    Dim i As Long
    Dim n As Long

    faixas = TabelaDeFaixas()
    n = UBound(faixas) - LBound(faixas) + 1
    ReDim resultado(1 To n, 1 To 4)
    For i = 1 To n
        resultado(i, 1) = faixas(LBound(faixas) + i - 1)(0)
        resultado(i, 2) = faixas(LBound(faixas) + i - 1)(0) + 999
        resultado(i, 3) = faixas(LBound(faixas) + i - 1)(1)
        resultado(i, 4) = faixas(LBound(faixas) + i - 1)(2)
    Next i
    PriceTable_ListarRegioes = resultado
End Function

' ==============================================================================
' Função: RemoverAcentos
' Finalidade: Trocar letras acentuadas do Latin-1 pela letra base, mantendo
'             maiúsculas e minúsculas ("Paraná" -> "Parana", "SÃO" -> "SAO").
'             Usada para comparar nomes de estado sem acento e, junto com
'             StrComp(..., vbTextCompare), sem diferenciar maiúsculas.
' ==============================================================================
Public Function RemoverAcentos(ByVal s As String) As String
    Dim resultado As String
    Dim i As Long
    Dim codigo As Long

    If Len(s) = 0 Then Exit Function

    resultado = s
    For i = 1 To Len(resultado)
        codigo = AscW(Mid$(resultado, i, 1))
        If codigo >= 192 And codigo <= 255 Then
            Mid$(resultado, i, 1) = LetraBase(codigo)
        End If
    Next i
    RemoverAcentos = resultado
End Function

' ------------------------------------------------------------------------------
' Letra sem acento para um código Unicode entre 192 e 255 (Latin-1).
' Códigos sem letra base (por exemplo, x de multiplicação) voltam inalterados.
' ------------------------------------------------------------------------------
Private Function LetraBase(ByVal codigo As Long) As String
    Select Case codigo
        Case 192 To 197: LetraBase = "A"
        Case 199:        LetraBase = "C"
        Case 200 To 203: LetraBase = "E"
        Case 204 To 207: LetraBase = "I"
        Case 209:        LetraBase = "N"
        Case 210 To 214, 216: LetraBase = "O"
        Case 217 To 220: LetraBase = "U"
        Case 221:        LetraBase = "Y"
        Case 224 To 229: LetraBase = "a"
        Case 231:        LetraBase = "c"
        Case 232 To 235: LetraBase = "e"
        Case 236 To 239: LetraBase = "i"
        Case 241:        LetraBase = "n"
        Case 242 To 246, 248: LetraBase = "o"
        Case 249 To 252: LetraBase = "u"
        Case 253, 255:   LetraBase = "y"
        Case Else:       LetraBase = ChrW(codigo)
    End Select
End Function

' ------------------------------------------------------------------------------
' Tabela de faixas do RF-16: Array de Array(inicio, uf, estado), na ordem da
' spec. Os nomes de estado são os nomes das pastas no servidor.
' ------------------------------------------------------------------------------
Private Function TabelaDeFaixas() As Variant
    Dim t(0 To 27) As Variant

    If IsEmpty(mFaixas) Then
        ' Uma atribuição por faixa: um Array() único passaria do limite de
        ' 24 continuações de linha do VBA.
        t(0) = Array(1000&, "PR", "Paran" & ChrW(225))
        t(1) = Array(2000&, "SC", "Santa Catarina")
        t(2) = Array(3000&, "RS", "Rio Grande do Sul")
        t(3) = Array(4000&, "SP", "S" & ChrW(227) & "o Paulo")
        t(4) = Array(5000&, "MS", "Mato Grosso do Sul")
        t(5) = Array(6000&, "MT", "Mato Grosso")
        t(6) = Array(7000&, "RO", "Rond" & ChrW(244) & "nia")
        t(7) = Array(8000&, "AC", "Acre")
        t(8) = Array(9000&, "AM", "Amazonas")
        t(9) = Array(10000&, "GO", "Goi" & ChrW(225) & "s")
        t(10) = Array(11000&, "TO", "Tocantins")
        t(11) = Array(12000&, "PA", "Par" & ChrW(225))
        t(12) = Array(13000&, "MG", "Minas Gerais")
        t(13) = Array(14000&, "RJ", "Rio de Janeiro")
        t(14) = Array(15000&, "ES", "Esp" & ChrW(237) & "rito Santo")
        t(15) = Array(16000&, "BA", "Bahia")
        t(16) = Array(17000&, "AL", "Alagoas")
        t(17) = Array(18000&, "PE", "Pernambuco")
        t(18) = Array(19000&, "PB", "Para" & ChrW(237) & "ba")
        t(19) = Array(20000&, "MA", "Maranh" & ChrW(227) & "o")
        t(20) = Array(21000&, "DF", "Distrito Federal")
        t(21) = Array(22000&, "SE", "Sergipe")
        t(22) = Array(23000&, "RN", "Rio Grande do Norte")
        t(23) = Array(24000&, "CE", "Cear" & ChrW(225))
        t(24) = Array(25000&, "AP", "Amap" & ChrW(225))
        t(25) = Array(26000&, "RR", "Roraima")
        t(26) = Array(27000&, "PI", "Piau" & ChrW(237))
        t(27) = Array(28000&, UF_EXPORTACAO, "Exporta" & ChrW(231) & ChrW(245) & "es")
        mFaixas = t
    End If
    TabelaDeFaixas = mFaixas
End Function
