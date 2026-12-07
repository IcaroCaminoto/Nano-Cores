Attribute VB_Name = "tst_Engine_InfraContractTests"
' ==============================================================================
' Módulo de Testes: tst_Engine_InfraContractTests                  [spec-013]
' Finalidade: Auditoria dos contratos dos Steps 2, 3 e 5 da spec-013 (envelope,
'             catálogo, despachante e log), conforme a skill code-spec-validator.
'   Critérios cobertos: 1, 2 (em VBA), 3, 4, 8, 9, 10, 13 (parcial: montar,
'   validar e serializar) e 14. Os Critérios 5, 6, 7, 11 e 12 dependem dos
'   Steps 1, 4 e 6 (DLL, manifesto, modelos) e ficam fora desta entrega.
' Isolamento:
'   - o catálogo é uma matriz em memória (sys_dto não é tocado);
'   - o despachante é chamado por Engine_ExecutarCom, sem MsgBox, com o log
'     numa pasta temporária %TEMP%\tmp_test_spec013_<data> apagada no fim;
'   - os alvos de teste são as Functions TesteEco_* deste módulo;
'   - a base sintética tests\fixtures\mock_Cerulean_DB_Log.xlsx (gerada por
'     gen_mock_log.py) é COPIADA para a pasta temporária antes de ser usada.
' Execução: Editor VBA > Janela Imediata (Ctrl+G) >
'             RunEngineInfraContractTests
'             RunEngineInfraContractTests "C:\caminho\mock_Cerulean_DB_Log.xlsx"
' Pré-requisitos: referência "Microsoft Scripting Runtime" (JsonConverter) e
'   provedor Microsoft.ACE.OLEDB.12.0 (testes de log).
' Encoding: textos acentuados via ChrW (skill encoding-rules).
' ==============================================================================

Option Explicit

Private Const FIXTURE_LOG As String = "mock_Cerulean_DB_Log.xlsx"
Private Const ID_FIXTURE_EXISTENTE As String = "00000000-0000-4000-8000-000000000001"
Private Const LINHAS_FIXTURE As Long = 6

Private m_Total As Long
Private m_Passou As Long
Private m_Falhou As Long
Private m_Pasta As String
Private m_ChamadasEco As Long

' ==============================================================================
' Ponto de entrada
' ==============================================================================
Public Sub RunEngineInfraContractTests(Optional ByVal caminhoFixture As String = vbNullString)
    Dim errNum As Long, errDesc As String

    Zerar
    Debug.Print "Iniciando testes de contrato da spec-013 (Steps 2, 3 e 5)..."
    On Error GoTo Falha
    PrepararPastaTemporaria

    Test_01_Envelope
    Test_02_AcentosIdaEVolta
    Test_03_ValidacaoPura
    Test_04_VersaoCompativel
    Test_05_CatalogoInvalidoEJson
    Test_06_DespachoValidacao
    Test_07_DespachoContratoIncompativel
    Test_08_RespostaInvalida
    Test_09_Cancelado
    Test_10_ErroDeDespachoEEstado
    Test_11_AlvoDllPendente
    Test_12_LogResiliente
    Test_13_LogFixtureSemDuplicar caminhoFixture
    Test_14_Desempenho

Fim:
    On Error GoTo 0
    ApagarPasta m_Pasta
    Resumo "spec-013 / Steps 2, 3 e 5"
    Exit Sub

Falha:
    errNum = Err.Number: errDesc = Err.Description
    Verificar False, "Erro inesperado no teste (" & errNum & "): " & errDesc
    Resume Fim
End Sub

' ==============================================================================
' Critério 1: envelope de requisição e respostas
' ==============================================================================
Private Sub Test_01_Envelope()
    Dim json As String, json2 As String
    Dim req As Object, req2 As Object
    Dim resp As Object
    Dim g As String

    json = Dto_NovaRequisicao("precos.criar_demonstrativo", "1.0", "BTN_NOVO_DEMONSTRATIVO", _
                              Dic("Texto", "x"), "DOMINIO\usuario", "PC-COMERCIAL-01", "1.0.0")
    json2 = Dto_NovaRequisicao("precos.criar_demonstrativo", "1.0", "BTN_NOVO_DEMONSTRATIVO", _
                               Nothing, "DOMINIO\usuario", "PC-COMERCIAL-01", "1.0.0")
    Set req = Dto_Desserializar(json)
    Set req2 = Dto_LerRequisicao(json2)

    VerificarIgual req("Contrato")("Nome"), "precos.criar_demonstrativo", "C1 Contrato.Nome"
    VerificarIgual req("Contrato")("Versao"), "1.0", "C1 Contrato.Versao"
    VerificarIgual req("Contexto")("ActionID"), "BTN_NOVO_DEMONSTRATIVO", "C1 Contexto.ActionID"
    VerificarIgual req("Contexto")("Usuario"), "DOMINIO\usuario", "C1 Contexto.Usuario (barra invertida)"
    VerificarIgual req("Contexto")("Maquina"), "PC-COMERCIAL-01", "C1 Contexto.Maquina"
    VerificarIgual req("Contexto")("EngineVersao"), "1.0.0", "C1 Contexto.EngineVersao"
    Verificar EhGuid(req("Contexto")("CorrelationId")), "C1 CorrelationId em formato GUID"
    Verificar req("Contexto")("CorrelationId") <> req2("Contexto")("CorrelationId"), "C1 CorrelationId diferente a cada chamada"
    Verificar req("Contexto")("Timestamp") Like "####-##-##T##:##:##", "C1 Timestamp ISO-8601"
    VerificarIgual req("Parametros")("Texto"), "x", "C1 Parametros preservados"
    VerificarIgual TypeName(req2("Parametros")), "Dictionary", "C1 Parametros Nothing vira {}"

    g = Dto_NovaGuid()
    Set resp = Dto_LerResposta(Dto_RespostaOk(g, Dic("Caminho", "C:\x.xlsm")), g)
    VerificarIgual resp("Status"), STATUS_OK, "C1 RespostaOk: Status"
    Verificar resp("Success") = True, "C1 RespostaOk: Success = true"
    VerificarIgual resp("ErrorCode"), 0, "C1 RespostaOk: ErrorCode = 0"
    VerificarIgual resp("PayloadResponse")("Caminho"), "C:\x.xlsm", "C1 RespostaOk: PayloadResponse"
    Verificar InStr(1, Dto_RespostaOk(g), """Success"":true") > 0, "C1 RespostaOk: JSON com ""Success"":true"

    Set resp = Dto_LerResposta(Dto_RespostaCancelada(g), g)
    VerificarIgual resp("Status"), STATUS_CANCELADO, "C1 RespostaCancelada: Status"
    Verificar resp("Success") = False, "C1 RespostaCancelada: Success = false"

    Set resp = Dto_LerResposta(Dto_RespostaErro(g, 1255, "falhou", "copiar"), g)
    VerificarIgual resp("Status"), STATUS_ERRO, "C1 RespostaErro: Status"
    Verificar resp("Success") = False, "C1 RespostaErro: Success = false"
    VerificarIgual resp("ErrorCode"), 1255, "C1 RespostaErro: ErrorCode"
    VerificarIgual resp("ErrorMessage"), "falhou", "C1 RespostaErro: ErrorMessage"
    VerificarIgual resp("Etapa"), "copiar", "C1 RespostaErro: Etapa"
    VerificarIgual TypeName(resp("PayloadResponse")), "Dictionary", "C1 RespostaErro: PayloadResponse {}"

    VerificarIgual Dto_CodigoErro(vbObjectError + 1301), 1301, "RF-02 ErrorCode de faixa pr" & ChrW(243) & "pria"
    VerificarIgual Dto_CodigoErro(1004), 1004, "RF-02 ErrorCode cru do Excel"
    VerificarIgual Dto_CodigoErro(vbObjectError + 7101), 7101, "RF-02 ErrorCode da faixa mod_AdoExcel"
End Sub

' ==============================================================================
' Critério 2 (VBA): acentos, travessão, cedilha e aspas na ida e volta
' ==============================================================================
Private Sub Test_02_AcentosIdaEVolta()
    Dim nome As String
    Dim json As String
    Dim req As Object
    Dim resp As Object
    Dim g As String
    Dim i As Long
    Dim soAscii As Boolean

    nome = "CURITIBA E REGI" & ChrW(195) & "O " & ChrW(8211) & " " & ChrW(199) & " " & Chr$(34) & "aspas" & Chr$(34)
    json = Dto_NovaRequisicao("teste.eco", "1.0", "TST", Dic("Nome", nome), "u", "m", "1.0.0")
    Set req = Dto_LerRequisicao(json)
    Verificar StrComp(req("Parametros")("Nome"), nome, vbBinaryCompare) = 0, "C2 requisi" & ChrW(231) & ChrW(227) & "o: Nome id" & ChrW(234) & "ntico"

    soAscii = True
    For i = 1 To Len(json)
        If AscW(Mid$(json, i, 1)) < 0 Or AscW(Mid$(json, i, 1)) > 127 Then soAscii = False: Exit For
    Next i
    Verificar soAscii, "C2 JSON serializado em ASCII puro (\uXXXX)"

    g = Dto_NovaGuid()
    Set resp = Dto_LerResposta(Dto_RespostaOk(g, Dic("Nome", nome)), g)
    Verificar StrComp(resp("PayloadResponse")("Nome"), nome, vbBinaryCompare) = 0, "C2 resposta: Nome id" & ChrW(234) & "ntico"
End Sub

' ==============================================================================
' Critério 3 (puro): Dto_Validar contra teste.eco@1.0
' ==============================================================================
Private Sub Test_03_ValidacaoPura()
    Dim cat As Object
    Dim v As Collection

    Set cat = Dto_CarregarCatalogo(MatrizCatalogo())
    VerificarIgual cat.Count, 2, "C3 cat" & ChrW(225) & "logo: 2 contratos (teste.eco 1.0 e 1.1)"

    Set v = Dto_Validar(Dic(), "teste.eco", "1.0", DIRECAO_PARAMETROS, cat)
    VerificarIgual v.Count, 1, "C3 sem Texto: 1 viola" & ChrW(231) & ChrW(227) & "o"
    Set v = Dto_Validar(Dic("Texto", "a", "Numero", "abc"), "teste.eco", "1.0", DIRECAO_PARAMETROS, cat)
    VerificarIgual v.Count, 1, "C3 Numero = ""abc"": 1 viola" & ChrW(231) & ChrW(227) & "o"
    Set v = Dto_Validar(Dic("Texto", "a", "Numero", 5#, "Extra", True), "teste.eco", "1.0", DIRECAO_PARAMETROS, cat)
    VerificarIgual v.Count, 0, "C3 campo extra aceito"
    Set v = Dto_Validar(Dic("Texto", "a"), "teste.eco", "1.0", DIRECAO_PARAMETROS, cat)
    VerificarIgual v.Count, 0, "C3 Numero opcional ausente"
    Set v = Dto_Validar(Dic("Texto", Null), "teste.eco", "1.0", DIRECAO_PARAMETROS, cat)
    VerificarIgual v.Count, 1, "C3 Texto null conta como ausente"
    Set v = Dto_Validar(Dic("Texto", 10#), "teste.eco", "1.0", DIRECAO_PARAMETROS, cat)
    VerificarIgual v.Count, 1, "C3 Texto num" & ChrW(233) & "rico barrado"
    Set v = Dto_Validar(Dic(), "teste.eco", "1.0", DIRECAO_PAYLOAD, cat)
    VerificarIgual v.Count, 1, "C3 PayloadResponse sem Texto: 1 viola" & ChrW(231) & ChrW(227) & "o"
    Set v = Dto_Validar(Nothing, "TESTE.ECO", "1.0", DIRECAO_PARAMETROS, cat)
    VerificarIgual v.Count, 1, "C3 dto Nothing e nome em mai" & ChrW(250) & "sculas"

    VerificarIgual ErroAoValidar(cat, "teste.inexistente", "1.0"), vbObjectError + ERR_CONTRATO_AUSENTE, "C3 contrato fora do cat" & ChrW(225) & "logo: 1308"
    VerificarIgual ErroAoValidar(Nothing, "teste.eco", "1.0"), vbObjectError + ERR_CONTRATO_AUSENTE, "C3 cat" & ChrW(225) & "logo Nothing: 1308"
End Sub

' ==============================================================================
' Critério 4 (puro): compatibilidade MAIOR.MENOR
' ==============================================================================
Private Sub Test_04_VersaoCompativel()
    Verificar Dto_VersaoCompativel("1.2", "1.3"), "C4 (1.2, 1.3) = True"
    Verificar Not Dto_VersaoCompativel("1.3", "1.2"), "C4 (1.3, 1.2) = False"
    Verificar Not Dto_VersaoCompativel("2.0", "1.9"), "C4 (2.0, 1.9) = False"
    Verificar Dto_VersaoCompativel("1.0", "1.0"), "C4 (1.0, 1.0) = True"
    Verificar Not Dto_VersaoCompativel("1", "1.0"), "C4 formato inv" & ChrW(225) & "lido = False"
    Verificar Not Dto_VersaoCompativel("1.x", "1.0"), "C4 MENOR n" & ChrW(227) & "o num" & ChrW(233) & "rico = False"
    VerificarIgual Dto_MensagemVersaoIncompativel("teste.eco", "1.1", "1.0", "TesteEco"), _
                   "O contrato teste.eco 1.1 n" & ChrW(227) & "o " & ChrW(233) & " compat" & ChrW(237) & _
                   "vel com a vers" & ChrW(227) & "o 1.0 de TesteEco.", "C4 mensagem do RF-04"
End Sub

' ==============================================================================
' RF-03 / RF-06: linhas inválidas no catálogo e exportação JSON
' ==============================================================================
Private Sub Test_05_CatalogoInvalidoEJson()
    Dim m As Variant
    Dim cat As Object
    Dim json As Object

    m = MatrizCatalogo(): m(1, 5) = "texto"
    VerificarIgual ErroAoCarregar(m), vbObjectError + ERR_CATALOGO_INVALIDO, "RF-03 tipo desconhecido: 1312"
    m = MatrizCatalogo(): m(1, 2) = "1"
    VerificarIgual ErroAoCarregar(m), vbObjectError + ERR_CATALOGO_INVALIDO, "RF-03 vers" & ChrW(227) & "o sem MENOR: 1312"
    m = MatrizCatalogo(): m(1, 3) = "Entrada"
    VerificarIgual ErroAoCarregar(m), vbObjectError + ERR_CATALOGO_INVALIDO, "RF-03 dire" & ChrW(231) & ChrW(227) & "o desconhecida: 1312"
    m = MatrizCatalogo(): m(2, 4) = "Texto"
    VerificarIgual ErroAoCarregar(m), vbObjectError + ERR_CATALOGO_INVALIDO, "RF-03 campo repetido: 1312"
    m = MatrizCatalogo(): m(1, 2) = 1#: m(2, 2) = 1#: m(3, 2) = 1#
    Set cat = Dto_CarregarCatalogo(m)
    Verificar cat.Exists("teste.eco@1.0"), "RF-03 vers" & ChrW(227) & "o num" & ChrW(233) & "rica 1 lida como 1.0"
    Set cat = Dto_CarregarCatalogo(Empty)
    VerificarIgual cat.Count, 0, "RF-03 tabela vazia: cat" & ChrW(225) & "logo vazio"

    Set cat = Dto_CarregarCatalogo(MatrizCatalogo())
    Set json = Dto_Desserializar(Dto_CatalogoParaJson(cat, "2026.11.1"))
    VerificarIgual json("CatalogoVersao"), "2026.11.1", "RF-06 CatalogoVersao"
    VerificarIgual json("Contratos").Count, 2, "RF-06 agrupado por contrato e vers" & ChrW(227) & "o"
    VerificarIgual json("Contratos")(1)("Nome"), "teste.eco", "RF-06 Nome do contrato"
    VerificarIgual json("Contratos")(1)("Parametros").Count, 2, "RF-06 campos de Parametros"
    VerificarIgual json("Contratos")(1)("PayloadResponse")(1)("Campo"), "Texto", "RF-06 campo de PayloadResponse"
    Verificar json("Contratos")(1)("Parametros")(1)("Obrigatorio") = True, "RF-06 Obrigatorio booleano"
End Sub

' ==============================================================================
' Critério 3 pelo despachante: 1303 sem chamar o alvo, extra aceito, 1304
' ==============================================================================
Private Sub Test_06_DespachoValidacao()
    Dim cat As Object
    Dim resp As Object
    Dim chamadas As Long

    Set cat = Dto_CarregarCatalogo(MatrizCatalogo())

    chamadas = m_ChamadasEco
    Set resp = ExecutarTeste(AlvoTeste("TesteEco_ExecutarVba"), "teste.eco@1.0", Dic("Numero", 1#), cat)
    VerificarIgual resp("ErrorCode"), ERR_PARAMETROS_INVALIDOS, "C3 despacho sem Texto: 1303"
    VerificarIgual m_ChamadasEco, chamadas, "C3 despacho sem Texto: alvo n" & ChrW(227) & "o chamado"

    Set resp = ExecutarTeste(AlvoTeste("TesteEco_ExecutarVba"), "teste.eco@1.0", Dic("Texto", "a", "Numero", "abc"), cat)
    VerificarIgual resp("ErrorCode"), ERR_PARAMETROS_INVALIDOS, "C3 despacho Numero = ""abc"": 1303"
    VerificarIgual m_ChamadasEco, chamadas, "C3 despacho Numero = ""abc"": alvo n" & ChrW(227) & "o chamado"

    Set resp = ExecutarTeste(AlvoTeste("TesteEco_ExecutarVba"), "teste.eco@1.0", Dic("Texto", "a", "Extra", "z"), cat)
    VerificarIgual resp("Status"), STATUS_OK, "C3 despacho com campo extra: OK"
    VerificarIgual m_ChamadasEco, chamadas + 1, "C3 despacho com campo extra: alvo chamado"
    VerificarIgual resp("PayloadResponse")("Extra"), "z", "C3 eco do PayloadResponse"
    Verificar resp("DuracaoMs") >= 0, "RF-02 DuracaoMs preenchido pelo Engine"

    Set resp = ExecutarTeste(AlvoTeste("TesteEco_RespostaSemPayload"), "teste.eco@1.0", Dic("Texto", "a"), cat)
    VerificarIgual resp("ErrorCode"), ERR_PAYLOAD_INVALIDO, "C3 resposta sem campo obrigat" & ChrW(243) & "rio: 1304"
    VerificarIgual resp("Status"), STATUS_ERRO, "C3 resposta sem campo obrigat" & ChrW(243) & "rio: ERRO"
    VerificarIgual TypeName(resp("PayloadResponse")), "Dictionary", "C3 1304 mant" & ChrW(233) & "m o PayloadResponse recebido"

    Set resp = ExecutarTeste(AlvoTeste("TesteEco_ExecutarVba"), "teste.inexistente@1.0", Dic("Texto", "a"), cat)
    VerificarIgual resp("ErrorCode"), ERR_CONTRATO_AUSENTE, "Input Contract 01: contrato fora do cat" & ChrW(225) & "logo: 1308"
End Sub

' ==============================================================================
' Critério 4 pelo despachante: o alvo aceita 1.0 e recebe 1.1 -> 1302
' ==============================================================================
Private Sub Test_07_DespachoContratoIncompativel()
    Dim cat As Object
    Dim resp As Object
    Dim respJson As String

    Set cat = Dto_CarregarCatalogo(MatrizCatalogo())
    respJson = Engine_ExecutarCom("TST_C4", AlvoTeste("TesteEco_ExecutarVba"), "teste.eco@1.1", Dic("Texto", "a"), _
                                  cat, BaseInexistente(), Pendente(), False)
    Set resp = Dto_LerResposta(respJson, vbNullString)
    VerificarIgual resp("ErrorCode"), ERR_CONTRATO_INCOMPATIVEL, "C4 chamada incompat" & ChrW(237) & "vel: 1302"
    VerificarIgual resp("ErrorMessage"), Dto_MensagemVersaoIncompativel("teste.eco", "1.1", "1.0", "TesteEco_ExecutarVba"), _
                   "C4 chamada incompat" & ChrW(237) & "vel: mensagem do RF-04"
    Verificar Len(Engine_MensagemAoUsuario(respJson, "TST_C4")) > 0, "C4 1302 gera a mensagem do Engine (faixa 1300-1399)"
End Sub

' ==============================================================================
' Critério 8: respostas inválidas -> 1301 e mensagem do RF-12
' ==============================================================================
Private Sub Test_08_RespostaInvalida()
    Dim cat As Object
    Dim respJson As String
    Dim resp As Object
    Dim alvos As Variant
    Dim i As Long
    Dim esperado As String

    Set cat = Dto_CarregarCatalogo(MatrizCatalogo())
    alvos = Array("TesteEco_RespostaOkTexto", "TesteEco_RespostaSemStatus", "TesteEco_RespostaOutroId")
    For i = LBound(alvos) To UBound(alvos)
        respJson = Engine_ExecutarCom("TST_C8", AlvoTeste(CStr(alvos(i))), "teste.eco@1.0", Dic("Texto", "a"), _
                                      cat, BaseInexistente(), Pendente(), False)
        Set resp = Dto_LerResposta(respJson, vbNullString)
        VerificarIgual resp("ErrorCode"), ERR_RESPOSTA_INVALIDA, "C8 " & alvos(i) & ": 1301"
        esperado = "N" & ChrW(227) & "o foi poss" & ChrW(237) & "vel executar TST_C8: "
        Verificar Left$(Engine_MensagemAoUsuario(respJson, "TST_C8"), Len(esperado)) = esperado, _
                  "C8 " & alvos(i) & ": mensagem do RF-12"
    Next i

    respJson = Engine_ExecutarCom("TST_C8", AlvoTeste("TesteEco_RespostaErroTratado"), "teste.eco@1.0", Dic("Texto", "a"), _
                                  cat, BaseInexistente(), Pendente(), False)
    Set resp = Dto_LerResposta(respJson, vbNullString)
    VerificarIgual resp("ErrorCode"), 1255, "RF-12 erro tratado pela macro chega intacto"
    VerificarIgual Engine_MensagemAoUsuario(respJson, "TST_C8"), vbNullString, "RF-12 erro tratado pela macro: Engine n" & ChrW(227) & "o repete a mensagem"
End Sub

' ==============================================================================
' Critério 9: CANCELADO sem mensagem e registrado no log
' ==============================================================================
Private Sub Test_09_Cancelado()
    Dim cat As Object
    Dim respJson As String
    Dim resp As Object
    Dim linha As Object

    Set cat = Dto_CarregarCatalogo(MatrizCatalogo())
    respJson = Engine_ExecutarCom("TST_C9", AlvoTeste("TesteEco_RespostaCancelada"), "teste.eco@1.0", Dic("Texto", "a"), _
                                  cat, BaseInexistente(), Pendente(), False)
    Set resp = Dto_LerResposta(respJson, vbNullString)
    VerificarIgual resp("Status"), STATUS_CANCELADO, "C9 Status CANCELADO"
    Verificar resp("Success") = False, "C9 Success = false"
    VerificarIgual Engine_MensagemAoUsuario(respJson, "TST_C9"), vbNullString, "C9 nenhuma mensagem do Engine"

    Set linha = UltimaLinhaPendente(Pendente())
    If linha Is Nothing Then
        Verificar False, "C9 linha de log no arquivo pendente"
    Else
        VerificarIgual linha("status"), STATUS_CANCELADO, "C9 log: status = CANCELADO"
        VerificarIgual linha("acao"), "TST_C9", "C9 log: acao"
        VerificarIgual linha("modo"), MODO_MACRO, "C9 log: modo = MACRO"
        VerificarIgual linha("correlation_id"), resp("CorrelationId"), "C9 log: correlation_id da resposta"
        VerificarIgual linha("contrato"), "teste.eco", "C9 log: contrato"
        VerificarIgual linha("versao_contrato"), "1.0", "C9 log: versao_contrato"
        Verificar linha("momento") Like "####-##-## ##:##:##", "C9 log: momento yyyy-mm-dd hh:nn:ss"
    End If
End Sub

' ==============================================================================
' Critério 14 e RF-12: erros de despacho viram ERRO "despacho", estado intacto
' ==============================================================================
Private Sub Test_10_ErroDeDespachoEEstado()
    Dim cat As Object
    Dim resp As Object
    Dim suAntes As Boolean, evAntes As Boolean, calcAntes As Long

    Set cat = Dto_CarregarCatalogo(MatrizCatalogo())
    suAntes = Application.ScreenUpdating
    evAntes = Application.EnableEvents
    calcAntes = Application.Calculation

    Set resp = ExecutarTeste("'tmp_test_inexistente_spec013.xlsm'!Qualquer", "teste.eco@1.0", Dic("Texto", "a"), cat)
    VerificarIgual resp("Status"), STATUS_ERRO, "C14 arquivo do alvo ausente: ERRO"
    VerificarIgual resp("ErrorCode"), 53, "C14 arquivo do alvo ausente: ErrorCode 53"
    VerificarIgual resp("Etapa"), "despacho", "C14 arquivo do alvo ausente: Etapa despacho"

    Set resp = ExecutarTeste(AlvoTeste("MacroInexistente_tmp_test_spec013"), "teste.eco@1.0", Dic("Texto", "a"), cat)
    VerificarIgual resp("ErrorCode"), 1004, "C14 macro inexistente: ErrorCode 1004"
    VerificarIgual resp("Etapa"), "despacho", "C14 macro inexistente: Etapa despacho"

    Set resp = ExecutarTeste(AlvoTeste("TesteEco_AlvoQueFalha"), "teste.eco@1.0", Dic("Texto", "a"), cat)
    VerificarIgual resp("Etapa"), "despacho", "C14 erro n" & ChrW(227) & "o tratado no alvo: Etapa despacho"
    Debug.Print "   C14 ErrorCode recebido do alvo que falha: " & resp("ErrorCode") & " (" & resp("ErrorMessage") & ")"
    Verificar resp("ErrorCode") = 1250 Or resp("ErrorCode") = 1004, _
              "C14 erro n" & ChrW(227) & "o tratado no alvo: ErrorCode 1250 (ou 1004, se o Application.Run trocar o n" & ChrW(250) & "mero)"

    VerificarIgual Application.ScreenUpdating, suAntes, "C14 ScreenUpdating restaurado"
    VerificarIgual Application.EnableEvents, evAntes, "C14 EnableEvents restaurado"
    VerificarIgual Application.Calculation, calcAntes, "C14 Calculation restaurado"
End Sub

' ==============================================================================
' RF-10 (pendente dos Steps 1 e 4): alvo DLL sem gerenciador -> 1309
' ==============================================================================
Private Sub Test_11_AlvoDllPendente()
    Dim cat As Object
    Dim resp As Object
    Dim linha As Object

    Set cat = Dto_CarregarCatalogo(MatrizCatalogo())
    Set resp = ExecutarTeste("dll:TesteEco", "teste.eco@1.0", Dic("Texto", "a"), cat)
    VerificarIgual resp("ErrorCode"), ERR_MANIFESTO_INDISPONIVEL, "RF-10 alvo DLL sem gerenciador: 1309"
    Set linha = UltimaLinhaPendente(Pendente())
    If Not linha Is Nothing Then VerificarIgual linha("modo"), MODO_DLL, "RF-13 log: modo = DLL"
End Sub

' ==============================================================================
' Critério 10: base indisponível -> 3 linhas pendentes; restaurada a base,
' a próxima execução reenvia as 3 sem duplicar e esvazia o arquivo.
' ==============================================================================
Private Sub Test_12_LogResiliente()
    Dim pasta As String, base As String, pend As String
    Dim cat As Object
    Dim i As Long
    Dim copiaPendente As String

    pasta = m_Pasta & "\log10"
    MkDir pasta
    base = pasta & "\Cerulean_DB_Log.xlsx"
    pend = pasta & "\log_pendente.jsonl"
    Set cat = Dto_CarregarCatalogo(MatrizCatalogo())

    For i = 1 To 3
        Engine_ExecutarCom "TST_C10_" & i, AlvoTeste("TesteEco_ExecutarVba"), "teste.eco@1.0", Dic("Texto", "a"), _
                           cat, base, pend, False
    Next i
    VerificarIgual ContarLinhas(pend), 3, "C10 base ausente: 3 linhas em log_pendente.jsonl"
    copiaPendente = LerTexto(pend)

    Log_CriarBase base
    Verificar Util_ArquivoExiste(base), "Setup_CriarBaseLog/Log_CriarBase: base criada"
    VerificarIgual LinhasNaBase(base), 0, "Log_CriarBase: base vazia"

    Engine_ExecutarCom "TST_C10_4", AlvoTeste("TesteEco_ExecutarVba"), "teste.eco@1.0", Dic("Texto", "a"), _
                       cat, base, pend, False
    Verificar Not Util_ArquivoExiste(pend), "C10 arquivo pendente esvaziado"
    VerificarIgual LinhasNaBase(base), 4, "C10 base com as 3 reenviadas + a 4" & ChrW(170)
    VerificarIgual IdsDistintosNaBase(base), 4, "C10 correlation_id sem duplicidade"

    GravarTexto pend, copiaPendente
    VerificarIgual Log_ReenviarPendentes(base, pend), 0, "C10 reenvio repetido: nada inclu" & ChrW(237) & "do"
    VerificarIgual LinhasNaBase(base), 4, "C10 reenvio repetido: base sem duplicar"
    Verificar Not Util_ArquivoExiste(pend), "C10 reenvio repetido: arquivo pendente apagado"
End Sub

' ==============================================================================
' Base sintética (gen_mock_log.py): reenvio com um id já existente
' ==============================================================================
Private Sub Test_13_LogFixtureSemDuplicar(ByVal caminhoFixture As String)
    Dim pasta As String, base As String, pend As String
    Dim existente As Object, nova As Object

    If Len(caminhoFixture) = 0 Then caminhoFixture = LocalizarFixture()
    If Len(caminhoFixture) = 0 Then
        Debug.Print " [SKIP] " & FIXTURE_LOG & " n" & ChrW(227) & "o encontrado (rode tests/fixtures/gen_mock_log.py " & _
                    "ou passe o caminho como argumento)."
        Exit Sub
    End If

    pasta = m_Pasta & "\fixture"
    MkDir pasta
    base = pasta & "\Cerulean_DB_Log.xlsx"
    pend = pasta & "\log_pendente.jsonl"
    FileCopy caminhoFixture, base
    VerificarIgual LinhasNaBase(base), LINHAS_FIXTURE, "Fixture: " & LINHAS_FIXTURE & " linhas na aba Execucoes"

    Set existente = LinhaDeLog(ID_FIXTURE_EXISTENTE, "TST_FIXTURE", "OK")
    Set nova = LinhaDeLog(Dto_NovaGuid(), "TST_FIXTURE", "ERRO")
    nova("error_message") = "Mensagem com acento: REGI" & ChrW(195) & "O " & ChrW(8211) & " " & String$(300, "x")
    GravarTexto pend, Dto_Serializar(existente) & vbCrLf & Dto_Serializar(nova) & vbCrLf & "isto nao e json" & vbCrLf
    VerificarIgual Log_ReenviarPendentes(base, pend), 1, "Fixture: s" & ChrW(243) & " a linha nova " & ChrW(233) & " inclu" & ChrW(237) & "da"
    VerificarIgual LinhasNaBase(base), LINHAS_FIXTURE + 1, "Fixture: id existente n" & ChrW(227) & "o duplica"
    Verificar Not Util_ArquivoExiste(pend), "Fixture: pendente apagado (linha inv" & ChrW(225) & "lida descartada)"

    Verificar Log_Registrar(base, pend, LinhaDeLog(Dto_NovaGuid(), "TST_FIXTURE", "OK")), "Log_Registrar grava direto na base"
    VerificarIgual LinhasNaBase(base), LINHAS_FIXTURE + 2, "Log_Registrar: linha inclu" & ChrW(237) & "da"
    Log_Registrar base, pend, existente
    VerificarIgual LinhasNaBase(base), LINHAS_FIXTURE + 2, "Log_Registrar: id repetido n" & ChrW(227) & "o duplica"
End Sub

' ==============================================================================
' Critério 13 (parcial): montar, validar e serializar 50 campos < 0,05 s
' ==============================================================================
Private Sub Test_14_Desempenho()
    Dim m() As Variant
    Dim params As Object
    Dim cat As Object
    Dim req As Object
    Dim json As String
    Dim i As Long, k As Long
    Dim t0 As Double, media As Double
    Const N_CAMPOS As Long = 50
    Const REPETICOES As Long = 20

    ReDim m(1 To N_CAMPOS, 1 To 7)
    Set params = CreateObject("Scripting.Dictionary")
    For i = 1 To N_CAMPOS
        m(i, 1) = "teste.desempenho": m(i, 2) = "1.0": m(i, 3) = DIRECAO_PARAMETROS
        m(i, 4) = "Campo" & Format$(i, "00"): m(i, 5) = "string": m(i, 6) = True: m(i, 7) = ""
        params("Campo" & Format$(i, "00")) = "Valor " & i & " REGI" & ChrW(195) & "O"
    Next i
    Set cat = Dto_CarregarCatalogo(m)

    t0 = Timer
    For k = 1 To REPETICOES
        json = Dto_NovaRequisicao("teste.desempenho", "1.0", "TST_C13", params, "u", "m", "1.0.0")
        Set req = Dto_LerRequisicao(json)
        If Dto_Validar(req("Parametros"), "teste.desempenho", "1.0", DIRECAO_PARAMETROS, cat).Count > 0 Then Exit For
    Next k
    media = (Timer - t0) / REPETICOES
    If media < 0 Then media = media + 86400# / REPETICOES
    Debug.Print "   C13 m" & ChrW(233) & "dia por requisi" & ChrW(231) & ChrW(227) & "o de 50 campos: " & Format$(media, "0.0000") & " s"
    VerificarIgual k, REPETICOES + 1, "C13 50 campos v" & ChrW(225) & "lidos em todas as repeti" & ChrW(231) & ChrW(245) & "es"
    Verificar media < 0.05, "C13 montar + validar + serializar 50 campos < 0,05 s"
End Sub

' ==============================================================================
' Alvos de teste (chamados por Application.Run pelo despachante)
' ==============================================================================

' Eco: aceita teste.eco 1.0 e devolve os Parametros como PayloadResponse.
' É também o fallback VBA de teste previsto pela spec (Module 9).
Public Function TesteEco_ExecutarVba(ByVal requisicaoJson As String) As String
    Dim req As Object
    Dim corrId As String

    m_ChamadasEco = m_ChamadasEco + 1
    Set req = Dto_LerRequisicao(requisicaoJson)
    corrId = req("Contexto")("CorrelationId")
    If Not Dto_VersaoCompativel(req("Contrato")("Versao"), "1.0") Then
        TesteEco_ExecutarVba = Dto_RespostaErro(corrId, ERR_CONTRATO_INCOMPATIVEL, _
                               Dto_MensagemVersaoIncompativel(req("Contrato")("Nome"), req("Contrato")("Versao"), _
                                                              "1.0", "TesteEco_ExecutarVba"), "versao")
        Exit Function
    End If
    TesteEco_ExecutarVba = Dto_RespostaOk(corrId, req("Parametros"))
End Function

Public Function TesteEco_RespostaSemPayload(ByVal requisicaoJson As String) As String
    TesteEco_RespostaSemPayload = Dto_RespostaOk(IdDaRequisicao(requisicaoJson))
End Function

Public Function TesteEco_RespostaOkTexto(ByVal requisicaoJson As String) As String
    TesteEco_RespostaOkTexto = "ok"
End Function

Public Function TesteEco_RespostaSemStatus(ByVal requisicaoJson As String) As String
    TesteEco_RespostaSemStatus = "{""CorrelationId"":""" & IdDaRequisicao(requisicaoJson) & """,""Success"":true}"
End Function

Public Function TesteEco_RespostaOutroId(ByVal requisicaoJson As String) As String
    TesteEco_RespostaOutroId = Dto_RespostaOk(Dto_NovaGuid())
End Function

Public Function TesteEco_RespostaCancelada(ByVal requisicaoJson As String) As String
    TesteEco_RespostaCancelada = Dto_RespostaCancelada(IdDaRequisicao(requisicaoJson))
End Function

Public Function TesteEco_RespostaErroTratado(ByVal requisicaoJson As String) As String
    TesteEco_RespostaErroTratado = Dto_RespostaErro(IdDaRequisicao(requisicaoJson), 1255, "erro mostrado pela macro", "copiar")
End Function

Public Function TesteEco_AlvoQueFalha(ByVal requisicaoJson As String) As String
    Err.Raise vbObjectError + 1250, "TesteEco_AlvoQueFalha", "erro n" & ChrW(227) & "o tratado no alvo de teste"
End Function

' ------------------------------------------------------------------------------
' Auxiliares de cenário
' ------------------------------------------------------------------------------

' teste.eco 1.0: Parametros Texto (string, obrig.), Numero (number, opc.);
'               PayloadResponse Texto (string, obrig.)
' teste.eco 1.1: Parametros Texto; PayloadResponse Texto
Private Function MatrizCatalogo() As Variant
    Dim m(1 To 5, 1 To 7) As Variant
    LinhaCatalogo m, 1, "teste.eco", "1.0", DIRECAO_PARAMETROS, "Texto", "string", True
    LinhaCatalogo m, 2, "teste.eco", "1.0", DIRECAO_PARAMETROS, "Numero", "number", False
    LinhaCatalogo m, 3, "teste.eco", "1.0", DIRECAO_PAYLOAD, "Texto", "string", True
    LinhaCatalogo m, 4, "teste.eco", "1.1", DIRECAO_PARAMETROS, "Texto", "string", True
    LinhaCatalogo m, 5, "teste.eco", "1.1", DIRECAO_PAYLOAD, "Texto", "string", True
    MatrizCatalogo = m
End Function

Private Sub LinhaCatalogo(ByRef m() As Variant, ByVal r As Long, ByVal contrato As String, ByVal versao As String, _
                          ByVal direcao As String, ByVal campo As String, ByVal tipo As String, ByVal obrigatorio As Boolean)
    m(r, 1) = contrato: m(r, 2) = versao: m(r, 3) = direcao: m(r, 4) = campo
    m(r, 5) = tipo: m(r, 6) = obrigatorio: m(r, 7) = "teste"
End Sub

Private Function ExecutarTeste(ByVal alvo As String, ByVal contrato As String, ByVal params As Object, _
                          ByVal cat As Object) As Object
    Set ExecutarTeste = Dto_LerResposta(Engine_ExecutarCom("TST", alvo, contrato, params, cat, _
                                                      BaseInexistente(), Pendente(), False), vbNullString)
End Function

Private Function AlvoTeste(ByVal macro As String) As String
    AlvoTeste = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!" & macro
End Function

Private Function IdDaRequisicao(ByVal requisicaoJson As String) As String
    IdDaRequisicao = Dto_LerRequisicao(requisicaoJson)("Contexto")("CorrelationId")
End Function

Private Function BaseInexistente() As String
    BaseInexistente = m_Pasta & "\sem_base\Cerulean_DB_Log.xlsx"
End Function

Private Function Pendente() As String
    Pendente = m_Pasta & "\log_pendente.jsonl"
End Function

Private Function LinhaDeLog(ByVal correlationId As String, ByVal acao As String, ByVal status As String) As Object
    Dim linha As Object
    Set linha = Dic("correlation_id", correlationId, "momento", Format$(Now, "yyyy-mm-dd hh:nn:ss"), _
                    "usuario", "TESTE\usuario", "maquina", "PC-TESTE", "engine_versao", "1.0.0", "acao", acao, _
                    "contrato", "teste.eco", "versao_contrato", "1.0", "alvo", "TesteEco_ExecutarVba", "modo", MODO_MACRO, _
                    "versao_dll", "", "status", status, "error_code", "0", "error_message", "", "etapa", "", _
                    "duracao_ms", "12")
    Set LinhaDeLog = linha
End Function

Private Function ErroAoValidar(ByVal cat As Object, ByVal contrato As String, ByVal versao As String) As Long
    On Error Resume Next
    Dto_Validar Dic("Texto", "a"), contrato, versao, DIRECAO_PARAMETROS, cat
    ErroAoValidar = Err.Number
    On Error GoTo 0
End Function

Private Function ErroAoCarregar(ByVal matriz As Variant) As Long
    On Error Resume Next
    Dto_CarregarCatalogo matriz
    ErroAoCarregar = Err.Number
    On Error GoTo 0
End Function

Private Function EhGuid(ByVal s As String) As Boolean
    Dim h As String
    h = "[0-9A-F]"
    EhGuid = s Like String8(h) & "-" & String4(h) & "-" & String4(h) & "-" & String4(h) & "-" & String4(h) & String8(h)
End Function

Private Function String4(ByVal p As String) As String
    String4 = p & p & p & p
End Function

Private Function String8(ByVal p As String) As String
    String8 = String4(p) & String4(p)
End Function

' Dictionary a partir de pares chave, valor
Private Function Dic(ParamArray pares() As Variant) As Object
    Dim d As Object
    Dim i As Long

    Set d = CreateObject("Scripting.Dictionary")
    For i = LBound(pares) To UBound(pares) - 1 Step 2
        d(CStr(pares(i))) = pares(i + 1)
    Next i
    Set Dic = d
End Function

' ------------------------------------------------------------------------------
' Auxiliares de arquivo e base
' ------------------------------------------------------------------------------
Private Sub PrepararPastaTemporaria()
    m_Pasta = Environ$("TEMP") & "\tmp_test_spec013_" & Format$(Now, "yyyymmdd_hhnnss")
    MkDir m_Pasta
End Sub

Private Function LocalizarFixture() As String
    Dim sep As String, base As String
    Dim cand(1 To 3) As String
    Dim i As Long

    sep = Application.PathSeparator
    base = ThisWorkbook.Path
    cand(1) = base & sep & "tests" & sep & "fixtures" & sep & FIXTURE_LOG
    cand(2) = base & sep & ".." & sep & "tests" & sep & "fixtures" & sep & FIXTURE_LOG
    cand(3) = base & sep & "data" & sep & FIXTURE_LOG
    For i = 1 To 3
        If Util_ArquivoExiste(cand(i)) Then
            LocalizarFixture = cand(i)
            Exit Function
        End If
    Next i
End Function

Private Function LinhasNaBase(ByVal base As String) As Long
    LinhasNaBase = IdsNaBase(base).Count
End Function

Private Function IdsDistintosNaBase(ByVal base As String) As Long
    Dim ids As Collection
    Dim d As Object
    Dim reg As Variant

    Set ids = IdsNaBase(base)
    Set d = CreateObject("Scripting.Dictionary")
    For Each reg In ids
        d(Util_Texto(Util_Campo(reg, "correlation_id"))) = True
    Next reg
    IdsDistintosNaBase = d.Count
End Function

Private Function IdsNaBase(ByVal base As String) As Collection
    Dim conn As Object
    Dim errNum As Long, errDesc As String

    On Error GoTo Falha
    Set conn = Ado_AbrirConexaoExcel(base)
    Set IdsNaBase = Ado_ConsultarRegistros(conn, "SELECT [correlation_id] FROM " & Ado_Aba(LOG_ABA))
    Ado_FecharConexao conn
    Exit Function

Falha:
    errNum = Err.Number: errDesc = Err.Description
    Ado_FecharConexao conn
    On Error GoTo 0
    Err.Raise errNum, "tst_Engine_InfraContractTests", errDesc
End Function

Private Function ContarLinhas(ByVal caminho As String) As Long
    Dim f As Integer
    Dim texto As String

    If Not Util_ArquivoExiste(caminho) Then Exit Function
    f = FreeFile
    Open caminho For Input Access Read As #f
    Do While Not EOF(f)
        Line Input #f, texto
        If Len(Trim$(texto)) > 0 Then ContarLinhas = ContarLinhas + 1
    Loop
    Close #f
End Function

Private Function UltimaLinhaPendente(ByVal caminho As String) As Object
    Dim f As Integer
    Dim texto As String, ultima As String

    If Not Util_ArquivoExiste(caminho) Then Exit Function
    f = FreeFile
    Open caminho For Input Access Read As #f
    Do While Not EOF(f)
        Line Input #f, texto
        If Len(Trim$(texto)) > 0 Then ultima = texto
    Loop
    Close #f
    If Len(ultima) > 0 Then Set UltimaLinhaPendente = Dto_Desserializar(ultima)
End Function

Private Function LerTexto(ByVal caminho As String) As String
    Dim f As Integer
    Dim s As String
    f = FreeFile
    Open caminho For Binary Access Read As #f
    s = Space$(LOF(f))
    Get #f, , s
    Close #f
    LerTexto = s
End Function

Private Sub GravarTexto(ByVal caminho As String, ByVal texto As String)
    Dim f As Integer
    If Util_ArquivoExiste(caminho) Then Kill caminho
    f = FreeFile
    Open caminho For Binary Access Write As #f
    Put #f, , texto
    Close #f
End Sub

' Apaga a pasta temporária do teste (arquivos e subpastas), em silêncio
Private Sub ApagarPasta(ByVal pasta As String)
    Dim nome As String
    Dim arquivos As New Collection
    Dim subpastas As New Collection
    Dim item As Variant

    If Len(pasta) = 0 Then Exit Sub
    On Error Resume Next
    nome = Dir(pasta & "\*.*", vbNormal Or vbHidden)
    Do While Len(nome) > 0
        arquivos.Add pasta & "\" & nome
        nome = Dir()
    Loop
    nome = Dir(pasta & "\*", vbDirectory)
    Do While Len(nome) > 0
        If nome <> "." And nome <> ".." Then
            If (GetAttr(pasta & "\" & nome) And vbDirectory) = vbDirectory Then subpastas.Add pasta & "\" & nome
        End If
        nome = Dir()
    Loop
    For Each item In arquivos
        Kill CStr(item)
    Next item
    For Each item In subpastas
        ApagarPasta CStr(item)
    Next item
    RmDir pasta
    On Error GoTo 0
End Sub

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
        Debug.Print " [PASS] " & nomeTeste
    Else
        m_Falhou = m_Falhou + 1
        Debug.Print "![FAIL] " & nomeTeste
    End If
End Sub

Private Sub VerificarIgual(ByVal obtido As Variant, ByVal esperado As Variant, ByVal nomeTeste As String)
    m_Total = m_Total + 1
    If IsObject(obtido) Or IsObject(esperado) Then
        m_Falhou = m_Falhou + 1
        Debug.Print "![FAIL] " & nomeTeste & " | objeto onde se esperava valor"
    ElseIf IsNull(obtido) Or IsNull(esperado) Then
        If IsNull(obtido) And IsNull(esperado) Then
            m_Passou = m_Passou + 1
            Debug.Print " [PASS] " & nomeTeste
        Else
            m_Falhou = m_Falhou + 1
            Debug.Print "![FAIL] " & nomeTeste & " | valor nulo"
        End If
    ElseIf CStr(obtido) = CStr(esperado) Then
        m_Passou = m_Passou + 1
        Debug.Print " [PASS] " & nomeTeste
    Else
        m_Falhou = m_Falhou + 1
        Debug.Print "![FAIL] " & nomeTeste & " | Esperado: [" & esperado & "] obtido: [" & obtido & "]"
    End If
End Sub

Private Sub Resumo(ByVal titulo As String)
    Debug.Print "=========================================================="
    Debug.Print titulo & ": " & m_Total & " asser" & ChrW(231) & ChrW(245) & "es | Aprovadas: " & m_Passou & " | Falhas: " & m_Falhou
    Debug.Print "=========================================================="
    If m_Falhou > 0 Then
        Err.Raise vbObjectError + 999, "tst_Engine_InfraContractTests", _
                  m_Falhou & " asser" & ChrW(231) & ChrW(227) & "o(" & ChrW(245) & "es) falharam. Veja a Janela Imediata."
    End If
End Sub
