Attribute VB_Name = "tst_RunAll"
' ==============================================================================
' Modulo de Testes: tst_RunAll                       [infra de testes - ambos]
' Finalidade: Rodar, de uma vez, todos os pontos de entrada de teste do arquivo
'             aberto (Nano_Cores_CoreEngine.xlsm ou Demonstrativo de
'             Precificacao.xlsm) e imprimir um resumo unico no fim.
'   - Cada teste e chamado por Application.Run, entao este modulo compila
'     mesmo que o modulo de teste de outra spec nao esteja importado; nesse
'     caso o teste aparece como AUSENTE no resumo.
'   - Depois de cada teste, confere se ScreenUpdating, EnableEvents e
'     Calculation voltaram ao valor de antes. Se nao voltaram, o teste conta
'     como FALHA e o estado e restaurado para nao contaminar o proximo.
' Execucao: Editor VBA > Janela Imediata (Ctrl+G) >
'             RunAllTests                      (host detectado pelo nome)
'             RunAllTests "ENGINE"             (forca o host)
'             RunAllTests "DEMONSTRATIVO"
'           ou pelo script tools\run_vba_tests.ps1, que passa tambem o
'           caminho de um arquivo de log (2o argumento) e a pasta
'           tests\fixtures do repositorio (3o argumento).
' Fixtures: TstCaminhoFixture("mock_X.xlsx") procura a base sintetica na pasta
'   recebida pelo RunAllTests e depois em <arquivo>\tests\fixtures,
'   <arquivo>\..\tests\fixtures e <arquivo>\data.
' Log: os modulos de teste imprimem por TstLog, que escreve na Janela
'   Imediata e, durante um RunAllTests com caminhoLog, tambem no arquivo
'   (acrescenta linhas, em ANSI). Por isso este modulo tem de estar
'   importado em todo arquivo que tenha modulos tst_*.
' Falhas: um erro levantado dentro de uma macro chamada por Application.Run
'   nao volta para quem chamou; o VBA para ali mesmo e interrompe o
'   RunAllTests. Por isso os modulos de teste sinalizam falha com TstFalhar:
'   sozinhos, ele levanta o erro como antes; dentro do RunAllTests, ele so
'   registra o erro, e o teste conta como FALHA no resumo. Linhas "[FAIL]"
'   impressas por TstLog tambem fazem o teste contar como FALHA.
' Pre-requisito: Ferramentas > Opcoes > Geral > "Interromper em erros nao
'   tratados". Com "Interromper em todos os erros" o depurador para dentro
'   do teste em vez de devolver o erro para este modulo.
' Manutencao: toda spec nova com testes acrescenta uma linha em
'   RegistroDeTestes (ver docs/technical/Guia de Testes.md).
' Encoding: ASCII puro; acentos nas mensagens via ChrW (skill encoding-rules).
' ==============================================================================

Option Explicit

Private Const HOST_ENGINE As String = "ENGINE"
Private Const HOST_DEMO As String = "DEMONSTRATIVO"            ' arquivo de 2026 (e testes comuns aos dois)
Private Const HOST_DEMO26 As String = "DEMONSTRATIVO26"        ' so no arquivo de 2026 (registro)
Private Const HOST_DEMO27 As String = "DEMONSTRATIVO27"        ' arquivo de 2027 (spec-015)
Private Const HOST_AMBOS As String = "AMBOS"

Private Const ST_OK As String = "OK"
Private Const ST_FALHA As String = "FALHA"
Private Const ST_AUSENTE As String = "AUSENTE"

Private Const ERR_MACRO_INEXISTENTE As Long = 1004

Private mCaminhoLog As String
Private mPastaFixtures As String
Private mSobRunAll As Boolean
Private mErroNum As Long
Private mErroDesc As String
Private mLinhasFail As Long

' ------------------------------------------------------------------------------
' Registro: uma linha por ponto de entrada de teste (Public Sub sem argumentos
' obrigatorios). Formato: "HOST|Macro|Spec|Descricao"
'   HOST = ENGINE, DEMONSTRATIVO, DEMONSTRATIVO26, DEMONSTRATIVO27 ou AMBOS
'     DEMONSTRATIVO   : os dois demonstrativos (2026 e 2027)
'     DEMONSTRATIVO26 : so o de 2026 (o nome do arquivo nao tem "2027")
'     DEMONSTRATIVO27 : so o de 2027 (nome do arquivo com "2027")
'     AMBOS           : modulo compartilhado presente em todos os arquivos
' Ordem: contratos (memoria) antes de integracao (base sintetica).
' ------------------------------------------------------------------------------
Private Function RegistroDeTestes() As Variant
    RegistroDeTestes = Array( _
        "AMBOS|Test_AppExecution_SafeZone|spec-003|Restauracao do estado do Application", _
        "ENGINE|RunAllCostEngineContractTests|spec-003|Motor de custos: contratos", _
        "ENGINE|Test_CostEngine_Persistence_SafeZone|spec-003|Motor de custos: trava de arquivo", _
        "DEMONSTRATIVO|RunCostPackageContractTests|spec-009|Pacote de custos: contratos", _
        "DEMONSTRATIVO|RunCostPackageIntegrationTests|spec-009|Pacote de custos: integracao (base sintetica)", _
        "AMBOS|RunPriceTablePureContractTests|spec-010|Tabela de precos: contratos puros", _
        "DEMONSTRATIVO|RunPriceTableUiContractTests|spec-010|Tabela de precos: identificacao, caixa, formularios e Nova revisao", _
        "AMBOS|RunEngineNomenclaturaContractTests|spec-012|Nomenclatura de pastas e arquivos (Step 1)", _
        "DEMONSTRATIVO|RunPriceTableCsvContractTests|spec-011|Precificacao salva: formato .csv (lote 1)", _
        "DEMONSTRATIVO|RunPriceTableCatalogContractTests|spec-011|Precificacao salva: ADO e catalogo (lote 2)", _
        "DEMONSTRATIVO|RunPriceTableAdapterContractTests|spec-011|Precificacao salva: adapter e contratos publicos (lote 3)", _
        "DEMONSTRATIVO|RunPdfCoreContractTests|spec-008|Nucleo de PDF: contratos", _
        "DEMONSTRATIVO26|RunPricing2026ParityTests|spec-015|Paridade do motor de 2026 (Criterio 14, base sintetica)", _
        "DEMONSTRATIVO27|RunPricing2027ContractTests|spec-015|Motor de 2027: camada pura (Criterios 1 a 12)", _
        "DEMONSTRATIVO27|RunPricing2027IntegrationTests|spec-015|Motor de 2027: integracao no Excel (Criterios 13 a 18)", _
        "ENGINE|RunEngineInfraContractTests|spec-013|Infra do Engine: envelope, catalogo, despachante e log")
End Function

' ==============================================================================
' Ponto de entrada
' ==============================================================================
Public Sub RunAllTests(Optional ByVal hostForcado As String = vbNullString, _
                       Optional ByVal caminhoLog As String = vbNullString, _
                       Optional ByVal pastaFixtures As String = vbNullString)
    Dim host As String
    Dim registro As Variant
    Dim partes() As String
    Dim i As Long
    Dim status As String
    Dim detalhe As String
    Dim linhas As String
    Dim nOk As Long, nFalha As Long, nAusente As Long, nIgnorado As Long

    mCaminhoLog = Trim$(caminhoLog)
    mPastaFixtures = Trim$(pastaFixtures)
    host = UCase$(Trim$(hostForcado))
    If Len(host) = 0 Then host = DetectarHost()
    If host <> HOST_ENGINE And host <> HOST_DEMO And host <> HOST_DEMO27 And host <> HOST_AMBOS Then
        mCaminhoLog = vbNullString
        mPastaFixtures = vbNullString
        Err.Raise vbObjectError + 998, "tst_RunAll", _
                  "Host invalido: '" & hostForcado & "'. Use ENGINE, DEMONSTRATIVO, DEMONSTRATIVO27 ou AMBOS."
    End If

    TstLog String$(58, "#")
    TstLog "RunAllTests | " & ThisWorkbook.Name & " | host: " & host & _
                " | " & Format$(Now, "yyyy-mm-dd hh:nn:ss")
    If host = HOST_AMBOS Then
        TstLog "(nome do arquivo nao indica o host: rodando o registro inteiro;" & _
                    " testes do outro arquivo vao aparecer como AUSENTE)"
    End If
    TstLog String$(58, "#")

    registro = RegistroDeTestes()
    For i = LBound(registro) To UBound(registro)
        partes = Split(registro(i), "|")
        If Not PertenceAoHost(partes(0), host) Then
            nIgnorado = nIgnorado + 1
        Else
            status = ExecutarTeste(partes(1), detalhe)
            Select Case status
                Case ST_OK:      nOk = nOk + 1
                Case ST_FALHA:   nFalha = nFalha + 1
                Case ST_AUSENTE: nAusente = nAusente + 1
            End Select
            linhas = linhas & vbCrLf & " " & Left$(status & Space$(8), 8) & _
                     Left$(partes(2) & Space$(9), 9) & partes(1) & " - " & partes(3) & _
                     " | " & detalhe
        End If
    Next i

    TstLog ""
    TstLog String$(58, "=")
    TstLog "RESUMO RunAllTests (" & host & ")" & linhas
    TstLog String$(58, "-")
    TstLog " OK: " & nOk & " | Falhas: " & nFalha & " | Ausentes: " & nAusente & _
                " | Fora deste arquivo: " & nIgnorado
    TstLog " Linhas [SKIP] / [WARN] acima indicam testes que rodaram sem base;" & _
                " confira antes de dar a spec por testada."
    TstLog String$(58, "=")
    mCaminhoLog = vbNullString
    mPastaFixtures = vbNullString

    If nFalha > 0 Or nAusente > 0 Then
        Err.Raise vbObjectError + 999, "tst_RunAll", _
                  nFalha & " teste(s) com falha e " & nAusente & _
                  " ausente(s). Veja o resumo na Janela Imediata."
    End If
End Sub

' ------------------------------------------------------------------------------
' Roda um ponto de entrada e devolve OK / FALHA / AUSENTE; detalhe recebe o
' tempo e, quando houver, o erro ou a alteracao de estado.
' ------------------------------------------------------------------------------
Private Function ExecutarTeste(ByVal macroNome As String, ByRef detalhe As String) As String
    Dim suAntes As Boolean, evAntes As Boolean, calcAntes As Long
    Dim t0 As Double, dur As Double
    Dim numErro As Long, descErro As String
    Dim estadoAlterado As String

    suAntes = Application.ScreenUpdating
    evAntes = Application.EnableEvents
    calcAntes = Application.Calculation

    TstLog ""
    TstLog ">>> " & macroNome
    t0 = Timer

    mErroNum = 0: mErroDesc = vbNullString: mLinhasFail = 0
    mSobRunAll = True
    On Error Resume Next
    Application.Run "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!" & macroNome
    numErro = Err.Number
    descErro = Err.Description
    Err.Clear
    On Error GoTo 0
    mSobRunAll = False
    If numErro = 0 And mErroNum <> 0 Then
        numErro = mErroNum
        descErro = mErroDesc
    End If
    If numErro = 0 And mLinhasFail > 0 Then
        numErro = vbObjectError + 999
        descErro = mLinhasFail & " linha(s) [FAIL]"
    End If

    dur = Timer - t0
    If dur < 0 Then dur = dur + 86400#             ' virada da meia-noite
    detalhe = Format$(dur, "0.00") & "s"

    If Application.ScreenUpdating <> suAntes Then estadoAlterado = estadoAlterado & " ScreenUpdating"
    If Application.EnableEvents <> evAntes Then estadoAlterado = estadoAlterado & " EnableEvents"
    If Application.Calculation <> calcAntes Then estadoAlterado = estadoAlterado & " Calculation"
    If Len(estadoAlterado) > 0 Then
        Application.ScreenUpdating = suAntes
        Application.EnableEvents = evAntes
        Application.Calculation = calcAntes
        Application.Cursor = xlDefault
        Application.StatusBar = False
    End If

    If numErro = ERR_MACRO_INEXISTENTE And InStr(1, descErro, macroNome, vbTextCompare) > 0 Then
        ExecutarTeste = ST_AUSENTE
        detalhe = "macro n" & ChrW(227) & "o executada (m" & ChrW(243) & "dulo ausente, rotina com nome repetido em outro m" & ChrW(243) & "dulo ou erro de compila" & ChrW(231) & ChrW(227) & "o)"
        TstLog "![AUSENTE] " & macroNome & " | " & descErro
    ElseIf numErro <> 0 Then
        ExecutarTeste = ST_FALHA
        detalhe = detalhe & " | erro " & numErro & ": " & descErro
    ElseIf Len(estadoAlterado) > 0 Then
        ExecutarTeste = ST_FALHA
        detalhe = detalhe & " | estado n" & ChrW(227) & "o restaurado:" & estadoAlterado
    Else
        ExecutarTeste = ST_OK
    End If
End Function

Private Function DetectarHost() As String
    Dim nome As String
    nome = LCase$(ThisWorkbook.Name)
    If InStr(1, nome, "coreengine") > 0 Then
        DetectarHost = HOST_ENGINE
    ElseIf InStr(1, nome, "demonstrativo") > 0 And InStr(1, nome, "2027") > 0 Then
        DetectarHost = HOST_DEMO27
    ElseIf InStr(1, nome, "demonstrativo") > 0 Then
        DetectarHost = HOST_DEMO
    Else
        DetectarHost = HOST_AMBOS
    End If
End Function

Private Function PertenceAoHost(ByVal hostTeste As String, ByVal hostAtual As String) As Boolean
    PertenceAoHost = (hostAtual = HOST_AMBOS) Or (hostTeste = HOST_AMBOS) Or (hostTeste = hostAtual)
    If hostTeste = HOST_DEMO And hostAtual = HOST_DEMO27 Then PertenceAoHost = True
    If hostTeste = HOST_DEMO26 And hostAtual = HOST_DEMO Then PertenceAoHost = True
End Function

' ------------------------------------------------------------------------------
' Saida dos testes: Janela Imediata e, quando houver, o arquivo de log.
' Abre, acrescenta e fecha a cada linha, para o log ficar completo mesmo que
' um teste derrube a execucao no meio. Falha ao gravar nao interrompe o teste.
' ------------------------------------------------------------------------------
Public Sub TstLog(Optional ByVal texto As String = vbNullString)
    Dim arq As Integer
    Debug.Print texto
    If mSobRunAll Then
        If InStr(1, texto, "[FAIL]", vbBinaryCompare) > 0 Then mLinhasFail = mLinhasFail + 1
    End If
    If Len(mCaminhoLog) = 0 Then Exit Sub
    On Error Resume Next
    arq = FreeFile
    Open mCaminhoLog For Append As #arq
    Print #arq, texto
    Close #arq
    On Error GoTo 0
End Sub

' ------------------------------------------------------------------------------
' Sinaliza a falha de um teste (mesmos argumentos de Err.Raise). Fora do
' RunAllTests, levanta o erro. Dentro dele, registra o primeiro erro e volta,
' para o erro nao atravessar o Application.Run e interromper a execucao.
' ------------------------------------------------------------------------------
Public Sub TstFalhar(ByVal numero As Long, ByVal fonte As String, ByVal descricao As String)
    If Not mSobRunAll Then Err.Raise numero, fonte, descricao
    TstLog "![ERRO] " & fonte & " (" & numero & "): " & descricao
    If mErroNum = 0 Then
        mErroNum = numero
        mErroDesc = descricao
    End If
End Sub

' ------------------------------------------------------------------------------
' Caminho completo de uma base sintetica (tests\fixtures), ou "" se nao achar.
' Ordem: pasta recebida pelo RunAllTests (o script passa a do repositorio),
' <arquivo>\tests\fixtures, <arquivo>\..\tests\fixtures e <arquivo>\data.
' ------------------------------------------------------------------------------
Public Function TstCaminhoFixture(ByVal nomeArquivo As String) As String
    Dim sep As String, base As String
    Dim cand(1 To 4) As String
    Dim i As Long

    sep = Application.PathSeparator
    On Error Resume Next
    base = ThisWorkbook.Path
    On Error GoTo 0

    If Len(mPastaFixtures) > 0 Then cand(1) = mPastaFixtures & sep & nomeArquivo
    If Len(base) > 0 Then
        cand(2) = base & sep & "tests" & sep & "fixtures" & sep & nomeArquivo
        cand(3) = base & sep & ".." & sep & "tests" & sep & "fixtures" & sep & nomeArquivo
        cand(4) = base & sep & "data" & sep & nomeArquivo
    End If
    For i = 1 To 4
        If Len(cand(i)) > 0 Then
            If ExisteArquivo(cand(i)) Then
                TstCaminhoFixture = cand(i)
                Exit Function
            End If
        End If
    Next i
End Function

Private Function ExisteArquivo(ByVal caminho As String) As Boolean
    On Error Resume Next
    ExisteArquivo = ((GetAttr(caminho) And vbDirectory) = 0)
    If Err.Number <> 0 Then ExisteArquivo = False
    Err.Clear
End Function
