Attribute VB_Name = "mod_Engine_Despachante"
' ==============================================================================
' Módulo: mod_Engine_Despachante                                    [spec-013]
' Camada: Adapter (Excel: Application.Run, Workbooks, Names, MsgBox)
' Finalidade: Engine_Executar, a única porta de saída do Engine (RF-10):
'   monta a requisição (RF-01), valida os Parametros no catálogo (RF-05),
'   chama o alvo, lê a resposta (RF-02), valida o PayloadResponse, mede a
'   duração, grava o log (RF-13) e mostra a mensagem do RF-12 quando o erro
'   não foi tratado pelo alvo. Devolve SEMPRE uma resposta RF-02; nenhum erro
'   de execução escapa.
' Alvos:
'   - Macro: "'arquivo.xlsm'!Macro" (ou "Macro" para o próprio Engine).
'     A macro é Function(ByVal requisicaoJson As String) As String.
'   - DLL:   "dll:Nome". PENDENTE dos Steps 1 e 4 (mod_Dll_Manifesto e
'     mod_Dll_Gerenciador): enquanto eles não existem, ExecutarDll devolve
'     ERRO 1309 (manifesto indisponível). A troca acontece só dentro de
'     ExecutarDll, sem mudar nenhuma assinatura pública.
' Dependências: mod_Dto_Envelope, mod_Dto_Catalogo, mod_Engine_Log,
'   mod_Engine_SetupInfra (tabela de contratos), mod_Config, mod_AppExecution,
'   mod_DataUtils.
' Encoding: textos acentuados via ChrW (skill encoding-rules).
' ==============================================================================

Option Explicit

Public Const MODO_MACRO As String = "MACRO"
Public Const MODO_DLL As String = "DLL"
Public Const MODO_VBA As String = "VBA"

Private Const PREFIXO_DLL As String = "dll:"
Private Const ETAPA_DESPACHO As String = "despacho"
Private Const ETAPA_VALIDACAO As String = "validacao"
Private Const ETAPA_VALIDACAO_RESPOSTA As String = "validacao_resposta"
Private Const ETAPA_RESPOSTA As String = "resposta"
Private Const VERSAO_ENGINE_PADRAO As String = "0.0.0"
Private Const TITULO_MENSAGEM As String = "Nano Cores Engine"

' Catálogo de contratos em cache na sessão (renovado por Engine_RecarregarCatalogo)
Private m_Catalogo As Object

' ==============================================================================
' Função: Engine_Executar (RF-10)
' Parâmetros:
'   - actionId: ActionID do botão (vai para Contexto.ActionID e para o log)
'   - alvo: "'arquivo.xlsm'!Macro" ou "dll:Nome"
'   - contrato: "nome@versao" (ex.: "precos.criar_demonstrativo@1.0")
'   - parametros: Scripting.Dictionary com os Parametros (Nothing = {})
' Retorno: resposta JSON do RF-02 (DuracaoMs medido pelo Engine).
' ==============================================================================
Public Function Engine_Executar(ByVal actionId As String, ByVal alvo As String, ByVal contrato As String, _
                                ByVal parametros As Object) As String
    Dim catalogo As Object
    Dim caminhoBase As String
    Dim caminhoPendente As String

    On Error Resume Next
    Set catalogo = CatalogoDaSessao()
    If Err.Number <> 0 Then
        Debug.Print "[Engine_Executar] cat" & ChrW(225) & "logo de contratos indispon" & ChrW(237) & "vel (" & _
                    Err.Number & "): " & Err.Description
        Set catalogo = Nothing
    End If
    Err.Clear
    caminhoBase = Config_ResolveDatabaseFile(DB_FILE_LOG)
    caminhoPendente = Config_ArquivoLogPendente()
    Err.Clear
    On Error GoTo 0

    Engine_Executar = Engine_ExecutarCom(actionId, alvo, contrato, parametros, catalogo, _
                                         caminhoBase, caminhoPendente, True)
End Function

' ==============================================================================
' Função: Engine_ExecutarCom
' Finalidade: núcleo de Engine_Executar com as dependências injetadas, para
'             os testes de contrato (catálogo em memória, log numa pasta
'             temporária e sem MsgBox). Mesmo pipeline da seção 3.1.
' Parâmetros extras:
'   - catalogo: Dto_CarregarCatalogo (Nothing = nenhum contrato: 1308)
'   - caminhoBaseLog, caminhoPendente: destino do log (RF-13)
'   - mostrarMensagens: False suprime a MsgBox do RF-12
' Retorno: resposta JSON do RF-02. Nunca levanta erro.
' ==============================================================================
Public Function Engine_ExecutarCom(ByVal actionId As String, ByVal alvo As String, ByVal contrato As String, _
                                   ByVal parametros As Object, ByVal catalogo As Object, _
                                   ByVal caminhoBaseLog As String, ByVal caminhoPendente As String, _
                                   ByVal mostrarMensagens As Boolean) As String
    Dim t0 As Double
    Dim nome As String, versao As String
    Dim reqJson As String
    Dim req As Object
    Dim resp As Object
    Dim payloadRecebido As Object
    Dim violacoes As Collection
    Dim corrId As String
    Dim modo As String, versaoDll As String
    Dim retorno As String
    Dim respJson As String
    Dim mensagem As String
    Dim etapa As String
    Dim errNum As Long, errDesc As String

    t0 = StartStopwatch()
    On Error GoTo Falha

    ' Reenvio silencioso do log pendente (RF-13); nunca levanta erro
    Log_ReenviarPendentes caminhoBaseLog, caminhoPendente

    ' 1. Requisição
    etapa = ETAPA_DESPACHO
    SepararContrato contrato, nome, versao
    If EhAlvoDll(alvo) Then modo = MODO_DLL Else modo = MODO_MACRO
    reqJson = Dto_NovaRequisicao(nome, versao, actionId, parametros, UsuarioAtual(), MaquinaAtual(), Engine_Versao())
    Set req = Dto_LerRequisicao(reqJson)
    corrId = req("Contexto")("CorrelationId")

    ' 2. Parametros contra o catálogo (1308 sobe como erro e cai em Falha)
    etapa = ETAPA_VALIDACAO
    Set violacoes = Dto_Validar(req("Parametros"), nome, versao, DIRECAO_PARAMETROS, catalogo)
    If violacoes.Count > 0 Then
        Set resp = RespostaDeErro(corrId, ERR_PARAMETROS_INVALIDOS, _
                   "Par" & ChrW(226) & "metros inv" & ChrW(225) & "lidos para o contrato " & nome & " " & versao & _
                   ": " & Util_JuntarLista(violacoes) & ".", ETAPA_VALIDACAO)
        GoTo Concluir
    End If

    ' 3 e 4. Despacho (erros do alvo viram ERRO com Etapa = "despacho")
    etapa = ETAPA_DESPACHO
    If modo = MODO_DLL Then
        retorno = ExecutarDll(NomeDaDll(alvo), reqJson, corrId, modo, versaoDll)
    Else
        retorno = ExecutarMacro(alvo, reqJson, corrId)
    End If

    ' 5. Leitura da resposta (1301 para resposta inválida)
    etapa = ETAPA_RESPOSTA
    Set resp = LerRespostaSegura(retorno, corrId, alvo)

    ' 6. PayloadResponse contra o catálogo, só em OK (1304 mantém o payload)
    If resp("Status") = STATUS_OK Then
        etapa = ETAPA_VALIDACAO_RESPOSTA
        Set violacoes = Dto_Validar(resp("PayloadResponse"), nome, versao, DIRECAO_PAYLOAD, catalogo)
        If violacoes.Count > 0 Then
            Set payloadRecebido = resp("PayloadResponse")
            Set resp = RespostaDeErro(corrId, ERR_PAYLOAD_INVALIDO, _
                       "Resposta de " & alvo & " fora do contrato " & nome & " " & versao & ": " & _
                       Util_JuntarLista(violacoes) & ".", ETAPA_VALIDACAO_RESPOSTA)
            Set resp("PayloadResponse") = payloadRecebido
        End If
    End If

Concluir:
    ' 7 a 9. Duração, log, mensagem e devolução
    On Error GoTo FalhaFinal
    resp("DuracaoMs") = CLng(GetElapsedTime(t0) * 1000)
    respJson = Dto_Serializar(resp)
    Log_Registrar caminhoBaseLog, caminhoPendente, MontarLinhaLog(req, corrId, actionId, nome, versao, alvo, _
                                                                  modo, versaoDll, resp)
    If mostrarMensagens Then
        mensagem = Engine_MensagemAoUsuario(respJson, actionId)
        If Len(mensagem) > 0 Then MsgBox mensagem, vbExclamation, TITULO_MENSAGEM
    End If
    Engine_ExecutarCom = respJson
    Exit Function

Falha:
    ' Erro inesperado no próprio Engine (catálogo, requisição etc.)
    errNum = Err.Number
    errDesc = Err.Description
    Resume ErroInterno

ErroInterno:
    On Error GoTo FalhaFinal
    If Len(corrId) = 0 Then corrId = Dto_NovaGuid()
    If Len(modo) = 0 Then modo = MODO_MACRO
    Set resp = RespostaDeErro(corrId, Dto_CodigoErro(errNum), errDesc, etapa)
    GoTo Concluir

FalhaFinal:
    ' Último recurso (ex.: JsonConverter ausente): resposta montada à mão
    Engine_ExecutarCom = "{""Status"":""ERRO"",""Success"":false,""ErrorCode"":" & CodigoErroSeguro(Err.Number) & _
                         ",""ErrorMessage"":""Falha interna do Engine"",""Etapa"":""" & ETAPA_DESPACHO & _
                         """,""CorrelationId"":""" & corrId & """,""DuracaoMs"":0,""PayloadResponse"":{}}"
End Function

' ==============================================================================
' Função: Engine_MensagemAoUsuario (RF-12, seção 3.1 passo 8)
' Retorno: "Não foi possível executar <ação>: <ErrorMessage>" quando a
'          resposta é ERRO com código da faixa 1300-1399 ou com Etapa =
'          "despacho" (erro que o alvo não tratou); "" nos demais casos
'          (OK, CANCELADO e ERRO que o próprio alvo já mostrou).
' ==============================================================================
Public Function Engine_MensagemAoUsuario(ByVal respostaJson As String, ByVal actionId As String) As String
    Dim resp As Object
    Dim codigo As Long

    On Error GoTo Fim
    Set resp = Dto_LerResposta(respostaJson, vbNullString)
    If resp("Status") <> STATUS_ERRO Then Exit Function

    codigo = resp("ErrorCode")
    If (codigo >= ERR_FAIXA_SPEC013_INI And codigo <= ERR_FAIXA_SPEC013_FIM) Or _
       StrComp(resp("Etapa"), ETAPA_DESPACHO, vbTextCompare) = 0 Then
        Engine_MensagemAoUsuario = "N" & ChrW(227) & "o foi poss" & ChrW(237) & "vel executar " & actionId & _
                                   ": " & resp("ErrorMessage")
    End If
Fim:
End Function

' ==============================================================================
' Procedimento: Engine_RecarregarCatalogo
' Finalidade: descartar o catálogo em cache; a próxima execução relê
'             TabelaContratosDto. Chamado por Setup_CriarAbaContratosDto e
'             Setup_PublicarCatalogoDto (e manualmente após editar sys_dto).
' ==============================================================================
Public Sub Engine_RecarregarCatalogo()
    Set m_Catalogo = Nothing
End Sub

' ==============================================================================
' Função: Engine_Versao
' Retorno: valor do nome definido cfg_VersaoEngine; "0.0.0" se ausente.
' ==============================================================================
Public Function Engine_Versao() As String
    Dim v As String

    On Error Resume Next
    v = Util_Texto(ThisWorkbook.Names("cfg_VersaoEngine").RefersToRange.Value2)
    On Error GoTo 0
    If Len(v) = 0 Then v = VERSAO_ENGINE_PADRAO
    Engine_Versao = v
End Function

' ------------------------------------------------------------------------------
' Auxiliares privados
' ------------------------------------------------------------------------------
Private Function CatalogoDaSessao() As Object
    If m_Catalogo Is Nothing Then
        Set m_Catalogo = Dto_CarregarCatalogo(Setup_LerTabelaContratosDto())
    End If
    Set CatalogoDaSessao = m_Catalogo
End Function

' Chamada de macro por Application.Run. Erros (arquivo ausente, macro
' inexistente, erro não tratado dentro da macro) viram resposta ERRO com
' Etapa = "despacho" e ErrorCode pelo RF-02 (Dto_CodigoErro).
Private Function ExecutarMacro(ByVal alvo As String, ByVal reqJson As String, ByVal corrId As String) As String
    Dim arquivo As String
    Dim macro As String
    Dim wb As Workbook
    Dim retorno As Variant

    On Error GoTo Falha
    SepararAlvo alvo, arquivo, macro
    If Len(macro) = 0 Then
        Err.Raise 5, "Engine_Executar", "Alvo inv" & ChrW(225) & "lido: '" & alvo & _
                                        "' (use 'arquivo.xlsm'!Macro ou dll:Nome)."
    End If

    Set wb = PastaDoAlvo(arquivo)
    retorno = Application.Run("'" & Replace(wb.Name, "'", "''") & "'!" & macro, reqJson)
    If VarType(retorno) = vbString Then ExecutarMacro = retorno
    Exit Function

Falha:
    ExecutarMacro = Dto_RespostaErro(corrId, Dto_CodigoErro(Err.Number), Err.Description, ETAPA_DESPACHO)
End Function

' Caminho por DLL (RF-08/RF-10). PENDENTE dos Steps 1 e 4: aqui entram
' Dll_Garantir (mod_Dll_Gerenciador), a chamada a Executar da DLL, a
' conferência do contrato no manifesto (Dto_VersaoCompativel) e o fallback
' FallbackVba (modo = "VBA"). Até lá: ERRO 1309, como manifesto indisponível
' sem fallback (Input Contract 02).
Private Function ExecutarDll(ByVal nomeDll As String, ByVal reqJson As String, ByVal corrId As String, _
                             ByRef modo As String, ByRef versaoDll As String) As String
    modo = MODO_DLL
    versaoDll = vbNullString
    ExecutarDll = Dto_RespostaErro(corrId, ERR_MANIFESTO_INDISPONIVEL, _
                  "Manifesto de DLLs indispon" & ChrW(237) & "vel: o gerenciador de DLLs ainda n" & ChrW(227) & _
                  "o est" & ChrW(225) & " instalado neste Engine (DLL " & nomeDll & ").", ETAPA_DESPACHO)
End Function

' Pasta de trabalho do alvo: o próprio Engine, uma pasta já aberta ou o
' arquivo aberto em modo silencioso (sem tela e sem alertas; eventos ligados
' para que o arquivo se inicialize normalmente). O estado é restaurado em
' qualquer saída.
Private Function PastaDoAlvo(ByVal arquivo As String) As Workbook
    Dim nomeArquivo As String
    Dim caminho As String
    Dim wb As Workbook
    Dim telaAntes As Boolean, alertasAntes As Boolean
    Dim estadoSalvo As Boolean
    Dim errNum As Long, errDesc As String

    If Len(arquivo) = 0 Then
        Set PastaDoAlvo = ThisWorkbook
        Exit Function
    End If

    nomeArquivo = Mid$(arquivo, InStrRev(arquivo, Application.PathSeparator) + 1)
    If StrComp(nomeArquivo, ThisWorkbook.Name, vbTextCompare) = 0 Then
        Set PastaDoAlvo = ThisWorkbook
        Exit Function
    End If

    On Error Resume Next
    Set wb = Application.Workbooks(nomeArquivo)
    On Error GoTo 0
    If Not wb Is Nothing Then
        Set PastaDoAlvo = wb
        Exit Function
    End If

    If InStr(1, arquivo, Application.PathSeparator) > 0 Then
        caminho = arquivo
    Else
        caminho = ThisWorkbook.Path & Application.PathSeparator & arquivo
    End If
    If Not Util_ArquivoExiste(caminho) Then
        Err.Raise 53, "Engine_Executar", "Arquivo do alvo n" & ChrW(227) & "o encontrado: " & caminho
    End If

    On Error GoTo Falha
    telaAntes = Application.ScreenUpdating
    alertasAntes = Application.DisplayAlerts
    estadoSalvo = True
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Set wb = Application.Workbooks.Open(Filename:=caminho, UpdateLinks:=0)
    Application.ScreenUpdating = telaAntes
    Application.DisplayAlerts = alertasAntes
    Set PastaDoAlvo = wb
    Exit Function

Falha:
    errNum = Err.Number: errDesc = Err.Description
    If estadoSalvo Then
        Application.ScreenUpdating = telaAntes
        Application.DisplayAlerts = alertasAntes
    End If
    On Error GoTo 0
    Err.Raise errNum, "Engine_Executar", errDesc
End Function

Private Function LerRespostaSegura(ByVal retorno As String, ByVal corrId As String, ByVal alvo As String) As Object
    Dim errDesc As String

    On Error GoTo Falha
    Set LerRespostaSegura = Dto_LerResposta(retorno, corrId)
    Exit Function

Falha:
    errDesc = Err.Description
    On Error GoTo 0
    Set LerRespostaSegura = RespostaDeErro(corrId, ERR_RESPOSTA_INVALIDA, errDesc & " (alvo: " & alvo & ")", ETAPA_RESPOSTA)
End Function

Private Function RespostaDeErro(ByVal corrId As String, ByVal codigo As Long, ByVal mensagem As String, _
                                ByVal etapa As String) As Object
    Set RespostaDeErro = Dto_LerResposta(Dto_RespostaErro(corrId, codigo, mensagem, etapa), corrId)
End Function

Private Function MontarLinhaLog(ByVal req As Object, ByVal corrId As String, ByVal actionId As String, _
                                ByVal nome As String, ByVal versao As String, ByVal alvo As String, _
                                ByVal modo As String, ByVal versaoDll As String, ByVal resp As Object) As Object
    Dim linha As Object
    Dim ctx As Object

    Set linha = CreateObject("Scripting.Dictionary")
    linha("correlation_id") = corrId
    If Not req Is Nothing Then
        Set ctx = req("Contexto")
        linha("momento") = Replace(CStr(ctx("Timestamp")), "T", " ")
        linha("usuario") = ctx("Usuario")
        linha("maquina") = ctx("Maquina")
        linha("engine_versao") = ctx("EngineVersao")
    Else
        linha("momento") = Format$(Now, "yyyy-mm-dd hh:nn:ss")
        linha("usuario") = UsuarioAtual()
        linha("maquina") = MaquinaAtual()
        linha("engine_versao") = Engine_Versao()
    End If
    linha("acao") = actionId
    linha("contrato") = nome
    linha("versao_contrato") = versao
    linha("alvo") = alvo
    linha("modo") = modo
    linha("versao_dll") = versaoDll
    linha("status") = resp("Status")
    linha("error_code") = CStr(resp("ErrorCode"))
    linha("error_message") = resp("ErrorMessage")
    linha("etapa") = resp("Etapa")
    linha("duracao_ms") = CStr(resp("DuracaoMs"))
    Set MontarLinhaLog = linha
End Function

' "nome@versao" -> nome (minúsculas) e versão
Private Sub SepararContrato(ByVal contrato As String, ByRef nome As String, ByRef versao As String)
    Dim p As Long

    contrato = Trim$(contrato)
    p = InStrRev(contrato, "@")
    If p > 0 Then
        nome = LCase$(Trim$(Left$(contrato, p - 1)))
        versao = Trim$(Mid$(contrato, p + 1))
    Else
        nome = LCase$(contrato)
        versao = vbNullString
    End If
End Sub

' "'arquivo.xlsm'!Macro" -> arquivo e macro; "Macro" -> ("", Macro)
Private Sub SepararAlvo(ByVal alvo As String, ByRef arquivo As String, ByRef macro As String)
    Dim p As Long

    alvo = Trim$(alvo)
    p = InStrRev(alvo, "!")
    If p = 0 Then
        arquivo = vbNullString
        macro = alvo
    Else
        arquivo = Trim$(Left$(alvo, p - 1))
        macro = Trim$(Mid$(alvo, p + 1))
    End If
    If Len(arquivo) >= 2 Then
        If Left$(arquivo, 1) = "'" And Right$(arquivo, 1) = "'" Then
            arquivo = Replace(Mid$(arquivo, 2, Len(arquivo) - 2), "''", "'")
        End If
    End If
End Sub

Private Function EhAlvoDll(ByVal alvo As String) As Boolean
    EhAlvoDll = (StrComp(Left$(Trim$(alvo), Len(PREFIXO_DLL)), PREFIXO_DLL, vbTextCompare) = 0)
End Function

Private Function NomeDaDll(ByVal alvo As String) As String
    NomeDaDll = Trim$(Mid$(Trim$(alvo), Len(PREFIXO_DLL) + 1))
End Function

Private Function UsuarioAtual() As String
    Dim dominio As String
    dominio = Environ$("USERDOMAIN")
    If Len(dominio) > 0 Then
        UsuarioAtual = dominio & "\" & Environ$("USERNAME")
    Else
        UsuarioAtual = Environ$("USERNAME")
    End If
End Function

Private Function MaquinaAtual() As String
    MaquinaAtual = Environ$("COMPUTERNAME")
End Function

Private Function CodigoErroSeguro(ByVal numeroErro As Long) As Long
    On Error Resume Next
    CodigoErroSeguro = numeroErro
    CodigoErroSeguro = Dto_CodigoErro(numeroErro)
End Function
