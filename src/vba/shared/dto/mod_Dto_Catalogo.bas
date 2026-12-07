Attribute VB_Name = "mod_Dto_Catalogo"
' ==============================================================================
' Módulo: mod_Dto_Catalogo                                          [spec-013]
' Camada: Serviço Puro (pronto para DLL)
' Finalidade: Catálogo versionado de contratos de DTO (RF-03, RF-04, RF-06):
'             carregar a matriz de TabelaContratosDto, validar Parametros /
'             PayloadResponse contra o catálogo, comparar versões MAIOR.MENOR
'             e exportar o catálogo como JSON.
' Regra DLL: nenhum objeto do Excel e nenhuma MsgBox. A matriz chega pronta
'             (DataBodyRange.Value2) do adapter (mod_Engine_SetupInfra /
'             mod_Engine_Despachante).
' Dependências: mod_Dto_Envelope (Dto_Serializar, constantes),
'               mod_DataUtils (Util_Texto).
' Estrutura do catálogo (Dictionary, CompareMode texto):
'   "nome@versao" -> Dictionary { "Nome", "Versao",
'                                 "Parametros":      Collection de campos,
'                                 "PayloadResponse": Collection de campos }
'   campo         -> Dictionary { "Campo", "Tipo", "Obrigatorio", "Descricao" }
' Encoding: textos acentuados via ChrW (skill encoding-rules).
' ==============================================================================

Option Explicit

Public Const DIRECAO_PARAMETROS As String = "Parametros"
Public Const DIRECAO_PAYLOAD As String = "PayloadResponse"

' Colunas da matriz (ordem do Input Contract 01; deslocamento a partir do LBound)
Private Const COL_CONTRATO As Long = 0
Private Const COL_VERSAO As Long = 1
Private Const COL_DIRECAO As Long = 2
Private Const COL_CAMPO As Long = 3
Private Const COL_TIPO As Long = 4
Private Const COL_OBRIGATORIO As Long = 5
Private Const COL_DESCRICAO As Long = 6
Private Const QTD_COLUNAS As Long = 7

Private Const TIPOS_VALIDOS As String = "|string|number|boolean|date|object|array|"
Private Const MODULO As String = "mod_Dto_Catalogo"

' ==============================================================================
' Função: Dto_CarregarCatalogo (Input Contract 01)
' Parâmetros:
'   - matriz: 2D Variant (DataBodyRange.Value2) com as 7 colunas do contrato:
'             Contrato, Versao, Direcao, Campo, Tipo, Obrigatorio, Descricao.
'             Vazia (não vetor) = catálogo vazio. Linhas sem Contrato são
'             ignoradas.
' Retorno: Dictionary "nome@versao" -> contrato (ver cabeçalho).
' Erro: vbObjectError + 1312 para linha inválida (versão fora de MAIOR.MENOR,
'       direção ou tipo desconhecido, campo vazio ou repetido).
' ==============================================================================
Public Function Dto_CarregarCatalogo(ByVal matriz As Variant) As Object
    Dim catalogo As Object
    Dim contrato As Object
    Dim campo As Object
    Dim campos As Collection
    Dim r As Long, c0 As Long
    Dim nome As String, versao As String, direcao As String, nomeCampo As String, tipo As String
    Dim chave As String

    Set catalogo = CreateObject("Scripting.Dictionary")
    catalogo.CompareMode = vbTextCompare
    Set Dto_CarregarCatalogo = catalogo
    If Not IsArray(matriz) Then Exit Function

    c0 = LBound(matriz, 2)
    If UBound(matriz, 2) - c0 + 1 < QTD_COLUNAS Then
        Err.Raise vbObjectError + ERR_CATALOGO_INVALIDO, MODULO, _
                  "Cat" & ChrW(225) & "logo de contratos inv" & ChrW(225) & "lido: s" & ChrW(227) & "o esperadas " & _
                  QTD_COLUNAS & " colunas (Contrato, Versao, Direcao, Campo, Tipo, Obrigatorio, Descricao)."
    End If

    For r = LBound(matriz, 1) To UBound(matriz, 1)
        nome = LCase$(Util_Texto(matriz(r, c0 + COL_CONTRATO)))
        If Len(nome) > 0 Then
            versao = VersaoDaCelula(matriz(r, c0 + COL_VERSAO))
            direcao = DirecaoCanonica(Util_Texto(matriz(r, c0 + COL_DIRECAO)))
            nomeCampo = Util_Texto(matriz(r, c0 + COL_CAMPO))
            tipo = LCase$(Util_Texto(matriz(r, c0 + COL_TIPO)))

            If Not VersaoValida(versao) Then
                FalhaLinha r, nome, "vers" & ChrW(227) & "o '" & versao & "' fora do formato MAIOR.MENOR"
            ElseIf Len(direcao) = 0 Then
                FalhaLinha r, nome, "dire" & ChrW(231) & ChrW(227) & "o '" & Util_Texto(matriz(r, c0 + COL_DIRECAO)) & _
                                    "' (use Parametros ou PayloadResponse)"
            ElseIf Len(nomeCampo) = 0 Then
                FalhaLinha r, nome, "campo vazio"
            ElseIf InStr(1, TIPOS_VALIDOS, "|" & tipo & "|", vbBinaryCompare) = 0 Or Len(tipo) = 0 Then
                FalhaLinha r, nome, "tipo '" & tipo & "' (use string, number, boolean, date, object ou array)"
            End If

            chave = nome & "@" & versao
            If Not catalogo.Exists(chave) Then
                Set contrato = CreateObject("Scripting.Dictionary")
                contrato("Nome") = nome
                contrato("Versao") = versao
                Set contrato(DIRECAO_PARAMETROS) = New Collection
                Set contrato(DIRECAO_PAYLOAD) = New Collection
                Set catalogo(chave) = contrato
            End If
            Set campos = catalogo(chave)(direcao)
            If Not BuscarCampo(campos, nomeCampo) Is Nothing Then
                FalhaLinha r, nome, "campo '" & nomeCampo & "' repetido em " & direcao
            End If

            Set campo = CreateObject("Scripting.Dictionary")
            campo("Campo") = nomeCampo
            campo("Tipo") = tipo
            campo("Obrigatorio") = ParaBooleano(matriz(r, c0 + COL_OBRIGATORIO))
            campo("Descricao") = Util_Texto(matriz(r, c0 + COL_DESCRICAO))
            campos.Add campo
        End If
    Next r
End Function

' ==============================================================================
' Função: Dto_Validar (RF-03, RF-05)
' Parâmetros:
'   - dto: o objeto a validar, isto é, o Dictionary de Parametros ou de
'          PayloadResponse (Nothing = objeto vazio)
'   - contrato, versao: nome e versão MAIOR.MENOR
'   - direcao: "Parametros" ou "PayloadResponse"
'   - catalogo: resultado de Dto_CarregarCatalogo
' Retorno: Collection de textos com as violações; vazia = válido. Campos
'          extras são aceitos (compatibilidade para frente); valor null conta
'          como ausente.
' Erro: vbObjectError + 1308 se o contrato não estiver no catálogo.
' ==============================================================================
Public Function Dto_Validar(ByVal dto As Object, ByVal contrato As String, ByVal versao As String, _
                            ByVal direcao As String, ByVal catalogo As Object) As Collection
    Dim violacoes As Collection
    Dim entrada As Object
    Dim campo As Variant
    Dim chave As String
    Dim nomeDirecao As String
    Dim nomeCampo As String
    Dim tipo As String

    Set violacoes = New Collection
    chave = LCase$(Trim$(contrato)) & "@" & Trim$(versao)

    If catalogo Is Nothing Then
        RaiseContratoAusente contrato, versao
    ElseIf Not catalogo.Exists(chave) Then
        RaiseContratoAusente contrato, versao
    End If

    nomeDirecao = DirecaoCanonica(direcao)
    If Len(nomeDirecao) = 0 Then
        Err.Raise 5, MODULO, "Dire" & ChrW(231) & ChrW(227) & "o inv" & ChrW(225) & "lida: '" & direcao & _
                             "' (use Parametros ou PayloadResponse)."
    End If

    Set entrada = catalogo(chave)
    For Each campo In entrada(nomeDirecao)
        nomeCampo = campo("Campo")
        tipo = campo("Tipo")
        If Not CampoPresente(dto, nomeCampo) Then
            If campo("Obrigatorio") Then
                violacoes.Add "campo obrigat" & ChrW(243) & "rio ausente: " & nomeCampo
            End If
        ElseIf Not TipoConfere(dto, nomeCampo, tipo) Then
            violacoes.Add "campo " & nomeCampo & " deveria ser " & tipo
        End If
    Next campo

    Set Dto_Validar = violacoes
End Function

' ==============================================================================
' Função: Dto_VersaoCompativel (RF-04)
' Regra: compatível quando o MAIOR é igual e o MENOR aceito é maior ou igual
'        ao pedido. Formato inválido = incompatível.
'   ("1.2", "1.3") = True | ("1.3", "1.2") = False | ("2.0", "1.9") = False
' ==============================================================================
Public Function Dto_VersaoCompativel(ByVal pedida As String, ByVal aceita As String) As Boolean
    Dim maiorP As Long, menorP As Long
    Dim maiorA As Long, menorA As Long

    If Not PartesDaVersao(pedida, maiorP, menorP) Then Exit Function
    If Not PartesDaVersao(aceita, maiorA, menorA) Then Exit Function
    Dto_VersaoCompativel = (maiorP = maiorA) And (menorA >= menorP)
End Function

' ==============================================================================
' Função: Dto_MensagemVersaoIncompativel (RF-04)
' Finalidade: texto padrão do erro 1302, para que o chamado (macro, DLL ou
'             fallback VBA) devolva sempre a mesma mensagem:
'   "O contrato <nome> <versão pedida> não é compatível com a versão
'    <versão aceita> de <alvo>."
' ==============================================================================
Public Function Dto_MensagemVersaoIncompativel(ByVal contrato As String, ByVal pedida As String, _
                                               ByVal aceita As String, ByVal alvo As String) As String
    Dto_MensagemVersaoIncompativel = "O contrato " & contrato & " " & pedida & " n" & ChrW(227) & "o " & ChrW(233) & _
                                     " compat" & ChrW(237) & "vel com a vers" & ChrW(227) & "o " & aceita & " de " & alvo & "."
End Function

' ==============================================================================
' Função: Dto_CatalogoParaJson (RF-06)
' Retorno: { "CatalogoVersao": "...", "Contratos": [ { "Nome", "Versao",
'            "Parametros": [campos], "PayloadResponse": [campos] } ] }
'          agrupado por contrato e versão, na ordem da tabela.
' ==============================================================================
Public Function Dto_CatalogoParaJson(ByVal catalogo As Object, ByVal versaoCatalogo As String) As String
    Dim raiz As Object
    Dim lista As Collection
    Dim chave As Variant

    Set raiz = CreateObject("Scripting.Dictionary")
    Set lista = New Collection
    If Not catalogo Is Nothing Then
        For Each chave In catalogo.Keys
            lista.Add catalogo(chave)
        Next chave
    End If
    raiz("CatalogoVersao") = versaoCatalogo
    Set raiz("Contratos") = lista
    Dto_CatalogoParaJson = Dto_Serializar(raiz)
End Function

' ------------------------------------------------------------------------------
' Auxiliares privados
' ------------------------------------------------------------------------------
Private Sub RaiseContratoAusente(ByVal contrato As String, ByVal versao As String)
    Err.Raise vbObjectError + ERR_CONTRATO_AUSENTE, MODULO, _
              "Contrato " & contrato & " " & versao & " n" & ChrW(227) & "o est" & ChrW(225) & _
              " no cat" & ChrW(225) & "logo do Engine."
End Sub

Private Sub FalhaLinha(ByVal indiceLinha As Long, ByVal contrato As String, ByVal motivo As String)
    Err.Raise vbObjectError + ERR_CATALOGO_INVALIDO, MODULO, _
              "Cat" & ChrW(225) & "logo de contratos inv" & ChrW(225) & "lido (linha " & indiceLinha & _
              " da tabela, contrato " & contrato & "): " & motivo & "."
End Sub

Private Function DirecaoCanonica(ByVal texto As String) As String
    If StrComp(Trim$(texto), DIRECAO_PARAMETROS, vbTextCompare) = 0 Then
        DirecaoCanonica = DIRECAO_PARAMETROS
    ElseIf StrComp(Trim$(texto), DIRECAO_PAYLOAD, vbTextCompare) = 0 Then
        DirecaoCanonica = DIRECAO_PAYLOAD
    End If
End Function

' Versão lida da célula: texto "1.0" como está; número (1 ou 1,1 digitado
' numa célula sem formato texto) vira "1.0" / "1.1".
Private Function VersaoDaCelula(ByVal valor As Variant) As String
    Dim s As String

    If IsError(valor) Or IsEmpty(valor) Or IsNull(valor) Then Exit Function
    Select Case VarType(valor)
        Case vbDouble, vbSingle, vbLong, vbInteger, vbCurrency, vbDecimal
            s = Replace(CStr(valor), ",", ".")
            If InStr(1, s, ".") = 0 Then s = s & ".0"
        Case Else
            s = Util_Texto(valor)
    End Select
    VersaoDaCelula = s
End Function

Private Function VersaoValida(ByVal versao As String) As Boolean
    Dim maior As Long, menor As Long
    VersaoValida = PartesDaVersao(versao, maior, menor)
End Function

' "MAIOR.MENOR" com dois inteiros não negativos
Private Function PartesDaVersao(ByVal versao As String, ByRef maior As Long, ByRef menor As Long) As Boolean
    Dim partes() As String

    versao = Trim$(versao)
    If Len(versao) = 0 Then Exit Function
    partes = Split(versao, ".")
    If UBound(partes) <> 1 Then Exit Function
    If Not SoDigitos(partes(0)) Or Not SoDigitos(partes(1)) Then Exit Function
    If Len(partes(0)) > 6 Or Len(partes(1)) > 6 Then Exit Function
    maior = CLng(partes(0))
    menor = CLng(partes(1))
    PartesDaVersao = True
End Function

Private Function SoDigitos(ByVal s As String) As Boolean
    If Len(s) = 0 Then Exit Function
    SoDigitos = Not (s Like "*[!0-9]*")
End Function

Private Function ParaBooleano(ByVal valor As Variant) As Boolean
    Dim s As String

    If IsError(valor) Or IsEmpty(valor) Or IsNull(valor) Then Exit Function
    If VarType(valor) = vbBoolean Then
        ParaBooleano = valor
        Exit Function
    End If
    If IsNumeric(valor) Then
        ParaBooleano = (CDbl(valor) <> 0)
        Exit Function
    End If
    s = UCase$(Util_Texto(valor))
    ParaBooleano = (s = "VERDADEIRO" Or s = "TRUE" Or s = "SIM" Or s = "S" Or s = "X")
End Function

Private Function BuscarCampo(ByVal campos As Collection, ByVal nomeCampo As String) As Object
    Dim campo As Variant
    For Each campo In campos
        If StrComp(campo("Campo"), nomeCampo, vbBinaryCompare) = 0 Then
            Set BuscarCampo = campo
            Exit Function
        End If
    Next campo
End Function

Private Function CampoPresente(ByVal dto As Object, ByVal nomeCampo As String) As Boolean
    If dto Is Nothing Then Exit Function
    If Not dto.Exists(nomeCampo) Then Exit Function
    If IsObject(dto(nomeCampo)) Then
        CampoPresente = Not (dto(nomeCampo) Is Nothing)
    Else
        CampoPresente = Not (IsNull(dto(nomeCampo)) Or IsEmpty(dto(nomeCampo)))
    End If
End Function

Private Function TipoConfere(ByVal dto As Object, ByVal nomeCampo As String, ByVal tipo As String) As Boolean
    Dim valor As Variant

    If IsObject(dto(nomeCampo)) Then
        Select Case tipo
            Case "object": TipoConfere = (TypeName(dto(nomeCampo)) = "Dictionary")
            Case "array":  TipoConfere = (TypeName(dto(nomeCampo)) = "Collection")
        End Select
        Exit Function
    End If

    valor = dto(nomeCampo)
    Select Case tipo
        Case "string"
            TipoConfere = (VarType(valor) = vbString)
        Case "number"
            Select Case VarType(valor)
                Case vbDouble, vbSingle, vbLong, vbInteger, vbCurrency, vbDecimal, vbByte
                    TipoConfere = True
            End Select
        Case "boolean"
            TipoConfere = (VarType(valor) = vbBoolean)
        Case "date"
            If VarType(valor) = vbDate Then
                TipoConfere = True
            ElseIf VarType(valor) = vbString Then
                TipoConfere = EhDataIso(CStr(valor))
            End If
        Case "array"
            TipoConfere = IsArray(valor)
    End Select
End Function

' "yyyy-mm-dd" ou "yyyy-mm-ddThh:nn:ss" (com frações e fuso opcionais)
Private Function EhDataIso(ByVal s As String) As Boolean
    If Not (s Like "####-##-##*") Then Exit Function
    If Len(s) = 10 Then
        EhDataIso = True
    Else
        EhDataIso = (Mid$(s, 11, 9) Like "T##:##:##")
    End If
End Function
