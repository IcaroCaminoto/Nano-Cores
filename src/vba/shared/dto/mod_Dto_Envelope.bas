Attribute VB_Name = "mod_Dto_Envelope"
' ==============================================================================
' Módulo: mod_Dto_Envelope                                          [spec-013]
' Camada: Serviço Puro (pronto para DLL)
' Finalidade: Montar e ler os envelopes JSON de requisição (RF-01) e de
'             resposta (RF-02), gerar o CorrelationId (GUID) e guardar as
'             constantes de status e a tabela de faixas de erro (RF-11).
' Regra DLL: nenhum objeto do Excel e nenhuma MsgBox. Fonte única: o mesmo
'             módulo vai para o Engine, para os modelos centrais e para as DLLs.
' Dependências: JsonConverter (VBA-JSON, MIT). Este é o ÚNICO módulo que
'             chama JsonConverter (Dto_Serializar / Dto_Desserializar).
'             O JsonConverter exige a referência "Microsoft Scripting Runtime".
' Erros: Err.Raise vbObjectError + n, com n da faixa 1300-1399.
' Encoding: textos acentuados via ChrW (skill encoding-rules).
' ==============================================================================

Option Explicit

' ------------------------------------------------------------------------------
' Status da resposta (RF-02)
' ------------------------------------------------------------------------------
Public Const STATUS_OK As String = "OK"
Public Const STATUS_CANCELADO As String = "CANCELADO"
Public Const STATUS_ERRO As String = "ERRO"

' ------------------------------------------------------------------------------
' Códigos da spec-013 (somar vbObjectError ao levantar; ErrorCode = n)
' ------------------------------------------------------------------------------
Public Const ERR_RESPOSTA_INVALIDA As Long = 1301         ' resposta não é JSON, sem Status ou CorrelationId trocado
Public Const ERR_CONTRATO_INCOMPATIVEL As Long = 1302     ' MAIOR.MENOR incompatível (RF-04)
Public Const ERR_PARAMETROS_INVALIDOS As Long = 1303      ' Parametros violam o catálogo (RF-05)
Public Const ERR_PAYLOAD_INVALIDO As Long = 1304          ' PayloadResponse viola o catálogo (RF-05)
Public Const ERR_VERSAO_JA_PUBLICADA As Long = 1305       ' publicação imutável (RF-07)
Public Const ERR_DLL_VERSAO_DIVERGENTE As Long = 1306     ' GetEngineVersion <> manifesto (RF-08)
Public Const ERR_DLL_FALHA_CATASTROFICA As Long = 1307    ' Executar devolveu <> 0 (RF-09)
Public Const ERR_CONTRATO_AUSENTE As Long = 1308          ' contrato fora do catálogo (Input Contract 01)
Public Const ERR_MANIFESTO_INDISPONIVEL As Long = 1309    ' manifesto ausente ou inválido (Input Contract 02)
Public Const ERR_MANIFESTO_CONCORRENTE As Long = 1310     ' manifesto mudou entre leitura e gravação
Public Const ERR_DLL_CARGA As Long = 1311                 ' LoadLibraryW devolveu 0
Public Const ERR_CATALOGO_INVALIDO As Long = 1312         ' linha inválida em TabelaContratosDto

' ------------------------------------------------------------------------------
' Faixas de códigos de erro (RF-11): vbObjectError + n
' ------------------------------------------------------------------------------
Public Const ERR_FAIXA_SPEC008_INI As Long = 1000         ' spec-008: tabela de preços em PDF
Public Const ERR_FAIXA_SPEC008_FIM As Long = 1099
Public Const ERR_FAIXA_SPEC011_INI As Long = 1100         ' spec-011: CSV e catálogo de tabelas
Public Const ERR_FAIXA_SPEC011_FIM As Long = 1199
Public Const ERR_FAIXA_SPEC010_INI As Long = 1200         ' spec-010: identificação
Public Const ERR_FAIXA_SPEC010_FIM As Long = 1249
Public Const ERR_FAIXA_SPEC012_INI As Long = 1250         ' spec-012: demonstrativos e orçamentos
Public Const ERR_FAIXA_SPEC012_FIM As Long = 1299
Public Const ERR_FAIXA_SPEC013_INI As Long = 1300         ' spec-013: envelope, catálogo, DLLs, log
Public Const ERR_FAIXA_SPEC013_FIM As Long = 1399
Public Const ERR_FAIXA_SPEC014_INI As Long = 1400         ' spec-014: regime tributário
Public Const ERR_FAIXA_SPEC014_FIM As Long = 1449
Public Const ERR_FAIXA_DLL_INI As Long = 2000             ' DLLs de negócio (100 por DLL)
Public Const ERR_FAIXA_DLL_FIM As Long = 2999
Public Const ERR_FAIXA_ADO_INI As Long = 7100             ' mod_AdoExcel
Public Const ERR_FAIXA_ADO_FIM As Long = 7199

' ------------------------------------------------------------------------------
' GUID (CoCreateGuid, ole32)
' ------------------------------------------------------------------------------
Private Type GuidBytes
    Data1 As Long
    Data2 As Integer
    Data3 As Integer
    Data4(0 To 7) As Byte
End Type

#If VBA7 Then
Private Declare PtrSafe Function CoCreateGuid Lib "ole32.dll" (ByRef pguid As GuidBytes) As Long
#Else
Private Declare Function CoCreateGuid Lib "ole32.dll" (ByRef pguid As GuidBytes) As Long
#End If

Private Const MODULO As String = "mod_Dto_Envelope"

' ==============================================================================
' Função: Dto_NovaGuid
' Retorno: GUID em maiúsculas no formato 8-4-4-4-12
'          (ex.: 6F1C2A9E-3B7D-4E0A-9C55-1D2E3F4A5B6C).
' ==============================================================================
Public Function Dto_NovaGuid() As String
    Dim g As GuidBytes
    Dim i As Long
    Dim s As String
    Dim ok As Boolean

    On Error Resume Next
    ok = (CoCreateGuid(g) = 0)
    If Err.Number <> 0 Then ok = False
    On Error GoTo 0

    If Not ok Then
        ' Contingência (API indisponível): GUID versão 4 pseudoaleatório
        Randomize
        g.Data1 = CLng(Int(Rnd() * 65536) - 32768) * 65536 + CLng(Int(Rnd() * 65536))
        g.Data2 = CInt(Int(Rnd() * 65536) - 32768)
        g.Data3 = CInt((Int(Rnd() * 4096)) Or &H4000)
        For i = 0 To 7
            g.Data4(i) = CByte(Int(Rnd() * 256))
        Next i
        g.Data4(0) = (g.Data4(0) And &H3F) Or &H80
    End If

    s = Right$("00000000" & Hex$(g.Data1), 8) & "-" & _
        Right$("0000" & Hex$(g.Data2), 4) & "-" & _
        Right$("0000" & Hex$(g.Data3), 4) & "-" & _
        Right$("00" & Hex$(g.Data4(0)), 2) & Right$("00" & Hex$(g.Data4(1)), 2) & "-"
    For i = 2 To 7
        s = s & Right$("00" & Hex$(g.Data4(i)), 2)
    Next i
    Dto_NovaGuid = s
End Function

' ==============================================================================
' Função: Dto_NovaRequisicao (RF-01)
' Parâmetros:
'   - contrato, versao: nome (dominio.acao) e versão MAIOR.MENOR do contrato
'   - actionId: ActionID do botão ou atalho que originou a chamada
'   - parametros: Scripting.Dictionary com os Parametros (Nothing = {})
'   - usuario, maquina, engineVersao: Contexto (o adapter lê do Windows/Engine)
' Retorno: requisição JSON com CorrelationId novo e Timestamp ISO-8601 local.
' ==============================================================================
Public Function Dto_NovaRequisicao(ByVal contrato As String, ByVal versao As String, ByVal actionId As String, _
                                   ByVal parametros As Object, ByVal usuario As String, ByVal maquina As String, _
                                   ByVal engineVersao As String) As String
    Dim raiz As Object
    Dim cabecalho As Object
    Dim contexto As Object

    Set cabecalho = NovoDicionario()
    cabecalho("Nome") = contrato
    cabecalho("Versao") = versao

    Set contexto = NovoDicionario()
    contexto("CorrelationId") = Dto_NovaGuid()
    contexto("ActionID") = actionId
    contexto("Timestamp") = IsoLocal(Now)
    contexto("Usuario") = usuario
    contexto("Maquina") = maquina
    contexto("EngineVersao") = engineVersao

    Set raiz = NovoDicionario()
    Set raiz("Contrato") = cabecalho
    Set raiz("Contexto") = contexto
    If parametros Is Nothing Then
        Set raiz("Parametros") = NovoDicionario()
    Else
        Set raiz("Parametros") = parametros
    End If

    Dto_NovaRequisicao = Dto_Serializar(raiz)
End Function

' ==============================================================================
' Respostas (RF-02). Success só é True quando Status = OK. DuracaoMs sai 0:
' quem mede a duração é o Engine (Engine_Executar), que sobrescreve o campo.
' ==============================================================================
Public Function Dto_RespostaOk(ByVal correlationId As String, Optional ByVal payload As Object = Nothing) As String
    Dto_RespostaOk = Dto_Serializar(NovaResposta(STATUS_OK, correlationId, 0, vbNullString, vbNullString, payload))
End Function

Public Function Dto_RespostaCancelada(ByVal correlationId As String) As String
    Dto_RespostaCancelada = Dto_Serializar(NovaResposta(STATUS_CANCELADO, correlationId, 0, vbNullString, vbNullString, Nothing))
End Function

Public Function Dto_RespostaErro(ByVal correlationId As String, ByVal errorCode As Long, ByVal mensagem As String, _
                                 Optional ByVal etapa As String = vbNullString) As String
    Dto_RespostaErro = Dto_Serializar(NovaResposta(STATUS_ERRO, correlationId, errorCode, mensagem, etapa, Nothing))
End Function

' ==============================================================================
' Função: Dto_LerRequisicao
' Retorno: Dictionary da requisição. Garante Contrato.Nome, Contrato.Versao,
'          Contexto.CorrelationId e Parametros (objeto; {} se ausente).
' Erro: vbObjectError + 1301 se o texto não for uma requisição válida.
' ==============================================================================
Public Function Dto_LerRequisicao(ByVal json As String) As Object
    Dim req As Object
    Dim motivo As String

    Set req = Dto_Desserializar(json)

    If TypeName(req) <> "Dictionary" Then
        motivo = "o JSON n" & ChrW(227) & "o " & ChrW(233) & " um objeto"
    ElseIf Not EhObjetoFilho(req, "Contrato") Then
        motivo = "falta o objeto Contrato"
    ElseIf Not req("Contrato").Exists("Nome") Or Not req("Contrato").Exists("Versao") Then
        motivo = "falta Contrato.Nome ou Contrato.Versao"
    ElseIf Not EhObjetoFilho(req, "Contexto") Then
        motivo = "falta o objeto Contexto"
    ElseIf Not req("Contexto").Exists("CorrelationId") Then
        motivo = "falta Contexto.CorrelationId"
    ElseIf req.Exists("Parametros") Then
        If IsNull(req("Parametros")) Then
            Set req("Parametros") = NovoDicionario()
        ElseIf Not EhObjetoFilho(req, "Parametros") Then
            motivo = "Parametros deve ser um objeto"
        End If
    Else
        Set req("Parametros") = NovoDicionario()
    End If

    If Len(motivo) > 0 Then
        Err.Raise vbObjectError + ERR_RESPOSTA_INVALIDA, MODULO, _
                  "Requisi" & ChrW(231) & ChrW(227) & "o inv" & ChrW(225) & "lida: " & motivo & "."
    End If
    Set Dto_LerRequisicao = req
End Function

' ==============================================================================
' Função: Dto_LerResposta (RF-02, Input Contract 03)
' Parâmetros:
'   - json: texto devolvido pelo alvo
'   - correlationIdEsperado: CorrelationId enviado ("" = não conferir)
' Retorno: Dictionary normalizado: Success = (Status = OK); ErrorCode,
'          ErrorMessage, Etapa, DuracaoMs e PayloadResponse ({}) preenchidos
'          quando ausentes.
' Erro: vbObjectError + 1301 se vazio, JSON inválido, sem Status válido,
'       PayloadResponse que não é objeto ou CorrelationId diferente.
' ==============================================================================
Public Function Dto_LerResposta(ByVal json As String, ByVal correlationIdEsperado As String) As Object
    Dim resp As Object
    Dim motivo As String
    Dim status As String

    If Len(Trim$(json)) = 0 Then
        motivo = "resposta vazia"
    Else
        On Error Resume Next
        Set resp = Dto_Desserializar(json)
        If Err.Number <> 0 Then motivo = "a resposta n" & ChrW(227) & "o " & ChrW(233) & " JSON v" & ChrW(225) & "lido"
        On Error GoTo 0
    End If

    If Len(motivo) = 0 Then
        If TypeName(resp) <> "Dictionary" Then
            motivo = "a resposta n" & ChrW(227) & "o " & ChrW(233) & " um objeto JSON"
        ElseIf Not resp.Exists("Status") Then
            motivo = "falta o campo Status"
        Else
            status = UCase$(TextoDe(resp, "Status"))
            If status <> STATUS_OK And status <> STATUS_CANCELADO And status <> STATUS_ERRO Then
                motivo = "Status desconhecido: " & TextoDe(resp, "Status")
            End If
        End If
    End If

    If Len(motivo) = 0 And Len(correlationIdEsperado) > 0 Then
        If StrComp(TextoDe(resp, "CorrelationId"), correlationIdEsperado, vbTextCompare) <> 0 Then
            motivo = "CorrelationId diferente do enviado"
        End If
    End If

    If Len(motivo) = 0 Then
        If resp.Exists("PayloadResponse") Then
            If IsObject(resp("PayloadResponse")) Then
                If TypeName(resp("PayloadResponse")) <> "Dictionary" Then motivo = "PayloadResponse deve ser um objeto"
            ElseIf IsNull(resp("PayloadResponse")) Then
                Set resp("PayloadResponse") = NovoDicionario()
            Else
                motivo = "PayloadResponse deve ser um objeto"
            End If
        Else
            Set resp("PayloadResponse") = NovoDicionario()
        End If
    End If

    If Len(motivo) > 0 Then
        Err.Raise vbObjectError + ERR_RESPOSTA_INVALIDA, MODULO, "Resposta inv" & ChrW(225) & "lida: " & motivo & "."
    End If

    resp("Status") = status
    resp("Success") = (status = STATUS_OK)
    resp("ErrorCode") = CLng(Val(TextoDe(resp, "ErrorCode")))
    resp("ErrorMessage") = TextoDe(resp, "ErrorMessage")
    resp("Etapa") = TextoDe(resp, "Etapa")
    resp("CorrelationId") = TextoDe(resp, "CorrelationId")
    resp("DuracaoMs") = CLng(Val(TextoDe(resp, "DuracaoMs")))
    Set Dto_LerResposta = resp
End Function

' ==============================================================================
' Função: Dto_Serializar
' Finalidade: único ponto que chama JsonConverter.ConvertToJson. Antes, faz
'             uma cópia do objeto trocando Date por texto ISO-8601 local
'             (sem fuso: "yyyy-mm-dd" ou "yyyy-mm-ddThh:nn:ss"), porque o
'             VBA-JSON converteria a data para UTC. Vetores 1D viram listas.
' Observação: o VBA-JSON grava caracteres fora do ASCII como \uXXXX, então o
'             texto devolvido é ASCII puro (seguro em qualquer arquivo).
' ==============================================================================
Public Function Dto_Serializar(ByVal dto As Object) As String
    JsonConverter.JsonOptions.UseDoubleForLargeNumbers = True
    Dto_Serializar = JsonConverter.ConvertToJson(CopiaNormalizada(dto))
End Function

' ==============================================================================
' Função: Dto_Desserializar
' Finalidade: único ponto que chama JsonConverter.ParseJson.
' Retorno: Dictionary (objeto) ou Collection (lista).
' Erro: vbObjectError + 1301 para texto vazio ou JSON inválido.
' ==============================================================================
Public Function Dto_Desserializar(ByVal json As String) As Object
    Dim errDesc As String

    If Len(Trim$(json)) = 0 Then
        Err.Raise vbObjectError + ERR_RESPOSTA_INVALIDA, MODULO, "JSON vazio."
    End If

    JsonConverter.JsonOptions.UseDoubleForLargeNumbers = True
    On Error GoTo Falha
    Set Dto_Desserializar = JsonConverter.ParseJson(json)
    Exit Function

Falha:
    errDesc = Err.Description
    On Error GoTo 0
    Err.Raise vbObjectError + ERR_RESPOSTA_INVALIDA, MODULO, "JSON inv" & ChrW(225) & "lido: " & errDesc
End Function

' ==============================================================================
' Função: Dto_CodigoErro (RF-02)
' Finalidade: ErrorCode a partir de Err.Number: Err.Number - vbObjectError
'             quando cai numa faixa própria do RF-11; senão o número cru
'             (erros do VBA/Excel, ex.: 1004, 53).
' ==============================================================================
Public Function Dto_CodigoErro(ByVal numeroErro As Long) As Long
    Dim n As Long

    ' vbObjectError + n é sempre negativo; positivos são erros do VBA/Excel
    If numeroErro >= 0 Then
        Dto_CodigoErro = numeroErro
        Exit Function
    End If

    n = numeroErro - vbObjectError
    If (n >= ERR_FAIXA_SPEC008_INI And n <= ERR_FAIXA_SPEC014_FIM) Or _
       (n >= ERR_FAIXA_DLL_INI And n <= ERR_FAIXA_DLL_FIM) Or _
       (n >= ERR_FAIXA_ADO_INI And n <= ERR_FAIXA_ADO_FIM) Then
        Dto_CodigoErro = n
    Else
        Dto_CodigoErro = numeroErro
    End If
End Function

' ------------------------------------------------------------------------------
' Auxiliares privados
' ------------------------------------------------------------------------------
Private Function NovaResposta(ByVal status As String, ByVal correlationId As String, ByVal errorCode As Long, _
                              ByVal mensagem As String, ByVal etapa As String, ByVal payload As Object) As Object
    Dim resp As Object

    Set resp = NovoDicionario()
    resp("Status") = status
    resp("Success") = (status = STATUS_OK)
    resp("ErrorCode") = errorCode
    resp("ErrorMessage") = mensagem
    If status = STATUS_ERRO Then resp("Etapa") = etapa Else resp("Etapa") = vbNullString
    resp("CorrelationId") = correlationId
    resp("DuracaoMs") = 0&
    If payload Is Nothing Then
        Set resp("PayloadResponse") = NovoDicionario()
    Else
        Set resp("PayloadResponse") = payload
    End If
    Set NovaResposta = resp
End Function

Private Function NovoDicionario() As Object
    Set NovoDicionario = CreateObject("Scripting.Dictionary")
End Function

Private Function EhObjetoFilho(ByVal pai As Object, ByVal chave As String) As Boolean
    If Not pai.Exists(chave) Then Exit Function
    If Not IsObject(pai(chave)) Then Exit Function
    EhObjetoFilho = (TypeName(pai(chave)) = "Dictionary")
End Function

' Texto de um campo escalar do dicionário ("" se ausente, nulo ou objeto)
Private Function TextoDe(ByVal d As Object, ByVal chave As String) As String
    If d Is Nothing Then Exit Function
    If Not d.Exists(chave) Then Exit Function
    If IsObject(d(chave)) Then Exit Function
    If IsNull(d(chave)) Or IsEmpty(d(chave)) Then Exit Function
    TextoDe = CStr(d(chave))
End Function

' Data local em ISO-8601 sem fuso, independente da localidade do Windows
Private Function IsoLocal(ByVal momento As Date) As String
    IsoLocal = Format$(Year(momento), "0000") & "-" & Format$(Month(momento), "00") & "-" & Format$(Day(momento), "00") & _
               "T" & Format$(Hour(momento), "00") & ":" & Format$(Minute(momento), "00") & ":" & Format$(Second(momento), "00")
End Function

Private Function IsoData(ByVal valor As Date) As String
    If valor = Int(valor) Then
        IsoData = Left$(IsoLocal(valor), 10)
    Else
        IsoData = IsoLocal(valor)
    End If
End Function

' Cópia profunda: Dictionary/Collection copiados, Date vira texto ISO,
' vetor 1D vira Collection. Demais valores passam como estão.
Private Function CopiaNormalizada(ByVal valor As Variant) As Variant
    Dim d As Object
    Dim c As Collection
    Dim chave As Variant
    Dim item As Variant
    Dim i As Long

    If IsObject(valor) Then
        If valor Is Nothing Then
            Set CopiaNormalizada = Nothing
        ElseIf TypeName(valor) = "Dictionary" Then
            Set d = NovoDicionario()
            d.CompareMode = valor.CompareMode
            For Each chave In valor.Keys
                If IsObject(valor(chave)) Then
                    Set d(chave) = CopiaNormalizada(valor(chave))
                Else
                    d(chave) = CopiaNormalizada(valor(chave))
                End If
            Next chave
            Set CopiaNormalizada = d
        ElseIf TypeName(valor) = "Collection" Then
            Set c = New Collection
            For Each item In valor
                c.Add CopiaNormalizada(item)
            Next item
            Set CopiaNormalizada = c
        Else
            Set CopiaNormalizada = valor
        End If
    ElseIf IsArray(valor) Then
        If DimensoesDoVetor(valor) = 1 Then
            Set c = New Collection
            For i = LBound(valor) To UBound(valor)
                c.Add CopiaNormalizada(valor(i))
            Next i
            Set CopiaNormalizada = c
        Else
            CopiaNormalizada = valor
        End If
    ElseIf VarType(valor) = vbDate Then
        CopiaNormalizada = IsoData(valor)
    Else
        CopiaNormalizada = valor
    End If
End Function

Private Function DimensoesDoVetor(ByVal vetor As Variant) As Long
    Dim n As Long
    Dim limite As Long

    On Error GoTo Fim
    Do
        n = n + 1
        limite = UBound(vetor, n)
    Loop
Fim:
    DimensoesDoVetor = n - 1
End Function
