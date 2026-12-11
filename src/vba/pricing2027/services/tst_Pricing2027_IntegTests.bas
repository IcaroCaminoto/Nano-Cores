Attribute VB_Name = "tst_Pricing2027_IntegTests"
' ==============================================================================
' Módulo de Testes: tst_Pricing2027_IntegTests                     [spec-015]
' Finalidade: Critérios 13 e 15 a 18 da spec-015 e o adapter do motor de 2027
'             (mod_Pricing2027_Engine) sobre uma CfPcfic SINTÉTICA, no Excel.
'   Nada toca em base ou tabela de produção:
'     - as alíquotas vêm de tests\fixtures\mock_Cerulean_DB_Impostos_2027.xlsx,
'       pelo gancho Pricing2027_AmbienteTeste (base, UF, vigência, município,
'       operações e custos); sem a base ou sem o provedor ACE, [SKIP];
'     - a CfPcfic verdadeira fica renomeada (tstpar27_CfPcfic) e a sintética
'       vive numa aba tmp_par2027_1, apagada no fim; o nome volta ao original;
'     - o teste do Setup (Critério 18) guarda e devolve os nomes cfg_* e as
'       células de AreaCartoes que o Setup toca.
'   Cobertura:
'     01 motor: linhas, impostos, âncora preservada, RF-11 (mensagem única)
'     02 ida e volta nos 4 modos de preço (Critério 5 no adapter)
'     03 Critério 13: Pricing_ImportarLinhasHerdadas
'     04 Critério 15: cache e troca de vigência
'     05 Critério 16: desempenho (2.000 linhas)
'     06 Critério 17: erros 1401, 1404, 1406 e base ausente restauram tudo
'     07 Critério 18: Setup2027_Preparar idempotente e recusa de LEGADO
'     08 porta pública: modos de 2026 normalizados e destaque da âncora
' Execução: Janela Imediata (Ctrl+G) > RunPricing2027IntegrationTests
' Encoding: strings funcionais em ASCII; acentos via ChrW (encoding-rules).
' ==============================================================================

Option Explicit

Private Const NOME_FIXTURE As String = "mock_Cerulean_DB_Impostos_2027.xlsx"
Private Const PREFIXO_ABA As String = "tmp_par2027_"
Private Const PREFIXO_TABELA As String = "tstpar27_"
Private Const TOL_RS As Double = 0.005
Private Const TOL_FR As Double = 0.000001

' Colunas da CfPcfic sintética (ordem fixa)
Private Const C_COD As Long = 1
Private Const C_QTD As Long = 2
Private Const C_CUSTO As Long = 3
Private Const C_FRETE As Long = 4
Private Const C_ACORDO As Long = 5
Private Const C_COMISSAO As Long = 6
Private Const C_OUTROS As Long = 7
Private Const C_OPERACAO As Long = 8
Private Const C_ICMS As Long = 9
Private Const C_CBSIBS As Long = 10
Private Const C_IPI As Long = 11
Private Const C_ST As Long = 12
Private Const C_IPIF As Long = 13
Private Const C_STF As Long = 14
Private Const C_MARGEM As Long = 15
Private Const C_PFC As Long = 16
Private Const C_PFU As Long = 17
Private Const C_PNC As Long = 18
Private Const C_PNU As Long = 19
Private Const N_COLS As Long = 19

Private m_T0 As Double              ' inicio do bloco medido por Marca

Private m_Total As Long
Private m_Passou As Long
Private m_Falhou As Long

Private m_Fixture As String
Private m_Ws As Worksheet
Private m_Renomeadas As Collection
Private m_PodeCriarAbas As Boolean
Private m_SU As Boolean
Private m_EV As Boolean
Private m_Calc As Long
Private m_AbaAtiva As Object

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

Private Sub VerificarAprox(ByVal obtido As Variant, ByVal esperado As Double, ByVal tol As Double, ByVal nomeTeste As String)
    Dim ok As Boolean

    If VarType(obtido) = vbDouble Or VarType(obtido) = vbLong Or VarType(obtido) = vbInteger Or VarType(obtido) = vbSingle Then
        ok = (Abs(CDbl(obtido) - esperado) < tol)
    End If
    m_Total = m_Total + 1
    If ok Then
        m_Passou = m_Passou + 1
        TstLog " [PASS] " & nomeTeste
    Else
        m_Falhou = m_Falhou + 1
        TstLog "![FAIL] " & nomeTeste & " | esperado ~" & Trim$(Str$(esperado)) & " obtido [" & Texto(obtido) & "]"
    End If
End Sub

Private Sub VerificarVazio(ByVal obtido As Variant, ByVal nomeTeste As String)
    m_Total = m_Total + 1
    If IsEmpty(obtido) Then
        m_Passou = m_Passou + 1
        TstLog " [PASS] " & nomeTeste & " (vazio)"
    Else
        m_Falhou = m_Falhou + 1
        TstLog "![FAIL] " & nomeTeste & " | esperado vazio, obtido [" & Texto(obtido) & "]"
    End If
End Sub

Private Function Texto(ByVal v As Variant) As String
    If IsEmpty(v) Then
        Texto = "<vazio>"
    ElseIf IsNull(v) Then
        Texto = "<nulo>"
    ElseIf IsError(v) Then
        Texto = "<erro>"
    ElseIf VarType(v) = vbDouble Then
        Texto = Trim$(Str$(v))
    Else
        Texto = CStr(v)
    End If
End Function

Private Sub Resumo(ByVal titulo As String)
    TstLog "=========================================================="
    TstLog titulo & ": " & m_Total & " asser" & ChrW(231) & ChrW(245) & "es | Aprovadas: " & m_Passou & " | Falhas: " & m_Falhou
    TstLog "=========================================================="
    If m_Falhou > 0 Then
        TstFalhar vbObjectError + 999, "tst_Pricing2027_IntegTests", _
                  "Uma ou mais assercoes de integracao da SPEC-015 falharam."
    End If
End Sub

Private Sub Pular(ByVal descricao As String, ByVal motivo As String)
    TstLog " [SKIP] " & descricao & ": " & motivo
End Sub

' ==============================================================================
' Ponto de entrada
' ==============================================================================
Public Sub RunPricing2027IntegrationTests()
    Dim errNum As Long, errDesc As String
    Dim temBase As Boolean
    Dim conn As Object

    Zerar
    m_T0 = Timer
    TstLog "--- INTEGRA" & ChrW(199) & ChrW(195) & "O (SPEC-015 / motor de 2027 no Excel) ---"

    On Error GoTo Falha
    CapturarEstado
    Application.Calculation = xlCalculationManual     ' o arquivo real pode ter muitas formulas: nada recalcula a cada escrita
    Application.EnableEvents = False                  ' os Worksheet_Change das abas reais nao podem reagir ao teste (MsgBox)
    LimparRestos
    m_PodeCriarAbas = Not ThisWorkbook.ProtectStructure
    If Not m_PodeCriarAbas Then
        Pular "integra" & ChrW(231) & ChrW(227) & "o", "estrutura do arquivo protegida (n" & ChrW(227) & "o d" & ChrW(225) & " para criar a aba de teste)"
        GoTo Fim
    End If

    m_Fixture = TstCaminhoFixture(NOME_FIXTURE)
    If Len(m_Fixture) > 0 Then
        On Error Resume Next
        Set conn = Ado_AbrirConexaoExcel(m_Fixture)
        temBase = (Err.Number = 0)
        Err.Clear
        Ado_FecharConexao conn
        On Error GoTo Falha
    End If
    If Not temBase Then
        TstLog " [INFO] base sint" & ChrW(233) & "tica de 2027 " & IIf(Len(m_Fixture) = 0, "n" & ChrW(227) & "o encontrada", "sem o provedor ACE") & _
               ": s" & ChrW(243) & " o Crit" & ChrW(233) & "rio 18 roda"
    End If

    Set m_Renomeadas = New Collection
    Set m_Ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    m_Ws.Name = PREFIXO_ABA & "1"
    AfastarTabelasVerdadeiras

    Marca "preparo (aba e tabelas)"
    If temBase Then
        Test_01_Motor
        Marca "01 motor"
        Test_02_IdaEVolta
        Marca "02 ida e volta"
        Test_03_Heranca
        Marca "03 heranca"
        Test_04_Cache
        Marca "04 cache"
        Test_05_Desempenho
        Marca "05 desempenho"
        Test_06_Restauracao
        Marca "06 restauracao"
        Test_08_PortaPublica
        Marca "08 porta publica"
    End If
    Test_07_Setup
    Marca "07 setup"

Fim:
    On Error Resume Next
    Pricing2027_AmbienteTeste Nothing
    RestaurarTudo
    On Error GoTo 0
    Resumo "EXECU" & ChrW(199) & ChrW(195) & "O CONCLU" & ChrW(205) & "DA (SPEC-015 / integra" & ChrW(231) & ChrW(227) & "o)"
    Exit Sub

Falha:
    errNum = Err.Number: errDesc = Err.Description
    Verificar False, "Erro inesperado no teste (" & errNum & "): " & errDesc
    Resume Fim
End Sub

' ==============================================================================
' Ambiente
' ==============================================================================
Private Function Ambiente(ByVal uf As String, ByVal data As Date, ByVal municipio As String) As Object
    Dim amb As Object
    Dim ops As Object

    Set amb = CreateObject("Scripting.Dictionary")
    Set ops = CreateObject("Scripting.Dictionary")
    ops("_OP_INTG") = 1#
    ops("_OP12") = 0.5
    amb("base") = m_Fixture
    amb("uf") = uf
    amb("data") = data
    amb("municipio") = municipio
    Set amb("operacoes") = ops
    Set Ambiente = amb
End Function

Private Sub Ligar(ByVal uf As String, ByVal data As Date, ByVal municipio As String)
    Pricing2027_AmbienteTeste Ambiente(uf, data, municipio)
End Sub

Private Function CabecalhoSintetico() As Variant
    CabecalhoSintetico = Array(Col_Codigo(), Col_QtdPadrao(), Col_Custo(), Col_Frete(), Col_Acordo(), Col_Comissao(), _
                               Col_Outros(), Col_Operacao(), Col_ICMS(), Col_CBSIBS(), Col_IPI(), Col_ICMSST(), _
                               Col_IPIF(), Col_STF(), Col_MargemBruta(), Col_PrecoFinalCaixa(), Col_PrecoFinalUnitario(), _
                               Col_PrecoNFCaixa(), Col_PrecoNFUnitario())
End Function

' Tabela CfPcfic sintética nova (a anterior, se houver, é apagada) com n linhas em branco.
Private Function NovaTabela(ByVal n As Long) As ListObject
    Dim arr() As Variant
    Dim cab As Variant
    Dim j As Long
    Dim rng As Range
    Dim lo As ListObject

    Do While m_Ws.ListObjects.Count > 0
        m_Ws.ListObjects(1).Delete
    Loop
    m_Ws.Cells.Clear
    m_Ws.Cells.Font.Bold = False
    m_Ws.Cells.Font.Size = 10

    cab = CabecalhoSintetico()
    ReDim arr(1 To n + 1, 1 To N_COLS)
    For j = 1 To N_COLS
        arr(1, j) = cab(j - 1)
    Next j
    Set rng = m_Ws.Range(m_Ws.Cells(1, 1), m_Ws.Cells(n + 1, N_COLS))
    rng.Value2 = arr
    Set lo = m_Ws.ListObjects.Add(xlSrcRange, rng, , xlYes)
    lo.Name = TABELA_PRECIFICACAO
    Set NovaTabela = lo
End Function

' Uma linha da tabela (vetor 1..19). ancora: coluna (C_*) e valor.
Private Function L(ByVal cod As Variant, ByVal qtd As Variant, ByVal custo As Variant, ByVal frete As Variant, _
                   ByVal acordo As Variant, ByVal comissao As Variant, ByVal outros As Variant, ByVal op As Variant, _
                   ByVal colAncora As Long, ByVal ancora As Variant) As Variant
    Dim v(1 To N_COLS) As Variant

    v(C_COD) = cod: v(C_QTD) = qtd: v(C_CUSTO) = custo: v(C_FRETE) = frete: v(C_ACORDO) = acordo
    v(C_COMISSAO) = comissao: v(C_OUTROS) = outros: v(C_OPERACAO) = op
    v(colAncora) = ancora
    L = v
End Function

Private Sub Escrever(ByVal lo As ListObject, ByVal linhas As Variant)
    Dim arr() As Variant
    Dim i As Long, j As Long
    Dim n As Long

    n = UBound(linhas) - LBound(linhas) + 1
    ReDim arr(1 To n, 1 To N_COLS)
    For i = 1 To n
        For j = 1 To N_COLS
            arr(i, j) = linhas(LBound(linhas) + i - 1)(j)
        Next j
    Next i
    lo.DataBodyRange.Value2 = arr
End Sub

Private Function Cel(ByVal lo As ListObject, ByVal linha As Long, ByVal coluna As Long) As Variant
    Cel = lo.DataBodyRange.Cells(linha, coluna).Value2
End Function

Private Function Assinatura(ByVal lo As ListObject) As String
    Dim arr As Variant
    Dim i As Long, j As Long
    Dim s As String

    arr = lo.DataBodyRange.Value2
    For i = 1 To UBound(arr, 1)
        For j = 1 To UBound(arr, 2)
            s = s & Texto(arr(i, j)) & "|"
        Next j
        s = s & vbLf
    Next i
    Assinatura = s
End Function

' ------------------------------------------------------------------------------
' Valores esperados pela camada pura (independente do adapter)
' ------------------------------------------------------------------------------
Private Function Esperado(ByVal icms As Double, ByVal ipi As Double, ByVal st As Double, ByVal cbs As Double, _
                          ByVal fator As Double, ByVal red As Double, ByVal custo As Double, ByVal frete As Double, _
                          ByVal com As Double, ByVal ac As Double, ByVal outros As Double, ByVal margem As Double, _
                          ByVal qtd As Double, Optional ByVal cbsRef As Double = -1) As Object
    Dim dto As New clsAliquotas2027DTO
    Dim p As New clsProduto2027
    Dim r As Object
    Dim e As Double, pfc As Double, limpar As Boolean

    dto.ICMS = icms: dto.IPI = ipi: dto.ST = st: dto.CBS = cbs
    dto.IBSUF = 0.0005: dto.IBSMun = 0.0005: dto.ReducaoIBSCBS = red
    p.Init dto
    p.AplicarOperacao fator
    e = Calc2027_Encargos(frete, com, ac, outros, p)
    Call Calc2027_PFCDaAncora(MODO_MARGEM_BRUTA, margem, custo, qtd, e, p.FatorPrecoNF, pfc, limpar)

    Set r = CreateObject("Scripting.Dictionary")
    r("ICMS") = p.ICMS: r("CBSIBS") = p.CBSIBS: r("IPI") = p.IPI: r("ST") = p.ST
    r("PFC") = pfc: r("PFU") = pfc / qtd: r("PNC") = pfc * p.FatorPrecoNF: r("PNU") = pfc * p.FatorPrecoNF / qtd
    r("E") = e
    Set Esperado = r
End Function

Private Sub ConferirLinha(ByVal lo As ListObject, ByVal linha As Long, ByVal esp As Object, ByVal rotulo As String)
    VerificarAprox Cel(lo, linha, C_ICMS), esp("ICMS"), TOL_FR, rotulo & ": ICMS"
    VerificarAprox Cel(lo, linha, C_CBSIBS), esp("CBSIBS"), TOL_FR, rotulo & ": CBS/IBS"
    VerificarAprox Cel(lo, linha, C_IPI), esp("IPI"), TOL_FR, rotulo & ": IPI"
    VerificarAprox Cel(lo, linha, C_ST), esp("ST"), TOL_FR, rotulo & ": ICMS ST"
    VerificarAprox Cel(lo, linha, C_PFC), esp("PFC"), TOL_RS, rotulo & ": Pre" & ChrW(231) & "o Final Caixa"
    VerificarAprox Cel(lo, linha, C_PFU), esp("PFU"), TOL_RS, rotulo & ": Pre" & ChrW(231) & "o Final Unit" & ChrW(225) & "rio"
    VerificarAprox Cel(lo, linha, C_PNC), esp("PNC"), TOL_RS, rotulo & ": Pre" & ChrW(231) & "o NF Caixa"
    VerificarAprox Cel(lo, linha, C_PNU), esp("PNU"), TOL_RS, rotulo & ": Pre" & ChrW(231) & "o NF Unit" & ChrW(225) & "rio"
End Sub

' ==============================================================================
' 01: motor sobre a CfPcfic sintética
' ==============================================================================
Private Sub Test_01_Motor()
    Dim lo As ListObject
    Dim esp As Object
    Dim msg As String

    TstLog "--- 01 motor (linhas, impostos, RF-11) ---"
    Ligar "PR", DateSerial(2027, 1, 1), vbNullString
    Set lo = NovaTabela(9)
    Escrever lo, Array( _
        L(27001#, 12#, 500#, 0.12, 0#, 0.05, 0#, "_OP_INTG", C_MARGEM, 0.28), _
        L(27009#, 12#, 500#, 0.12, 0#, 0.05, 0#, "_OP_INTG", C_MARGEM, 0.28), _
        L(27009#, 12#, 500#, 0.12, 0#, 0.05, 0#, "_op12", C_MARGEM, 0.28), _
        L(27001#, 12#, 500#, 0.12, 0#, 0.05, 0#, Empty, C_MARGEM, 0.28), _
        L(27001#, 12#, 500#, 0.12, 0#, 0.05, 0#, "_OP_X", C_MARGEM, 0.28), _
        L(99999#, 12#, 500#, 0.12, 0#, 0.05, 0#, "_OP_INTG", C_MARGEM, 0.28), _
        L(27001#, 12#, 0#, 0.12, 0#, 0.05, 0#, "_OP_INTG", C_MARGEM, 0.28), _
        L(27001#, 12#, 500#, 0.12, 0#, 0.05, 0#, "_OP_INTG", C_MARGEM, Empty), _
        L(27001#, 12#, 500#, 0.12, 0#, 0.05, 0#, "_OP_INTG", C_MARGEM, "abc"))
    ' valores de partida que o motor tem de limpar (linhas 4, 5, 6 e 8) ou preservar (7 e 9)
    lo.DataBodyRange.Cells(4, C_PFC).Value2 = 999#
    lo.DataBodyRange.Cells(5, C_PFC).Value2 = 999#
    lo.DataBodyRange.Cells(6, C_PFC).Value2 = 999#
    lo.DataBodyRange.Cells(7, C_PFC).Value2 = 777#
    lo.DataBodyRange.Cells(8, C_PFC).Value2 = 888#
    lo.DataBodyRange.Cells(9, C_PFC).Value2 = 555#

    MotorPrecificacaoMultidirecional MODO_MARGEM_BRUTA

    ' linha 1: o caso 1 da spec (27001 em PR: ICMS 12%, CBS 11%, IBS 0,05% + 0,05%)
    VerificarAprox Cel(lo, 1, C_PFC), 1443.1045, TOL_RS, "01a 27001 = Crit" & ChrW(233) & "rio 1: PFC 1.443,1045"
    VerificarAprox Cel(lo, 1, C_PNC), 1316.2256, TOL_RS, "01b 27001 = Crit" & ChrW(233) & "rio 1: PNC 1.316,2256"
    VerificarAprox Cel(lo, 1, C_PFU), 120.2587, TOL_RS, "01c 27001 = Crit" & ChrW(233) & "rio 1: PFU 120,2587"
    VerificarAprox Cel(lo, 1, C_PNU), 109.6855, TOL_RS, "01d 27001 = Crit" & ChrW(233) & "rio 1: PNU 109,6855"
    VerificarAprox Cel(lo, 1, C_CBSIBS), 0.087921, TOL_FR, "01e 27001: coluna CBS/IBS 0,087921"
    VerificarAprox Cel(lo, 1, C_IPIF), 0#, TOL_FR, "01f 27001: IPIF 0"
    VerificarAprox Cel(lo, 1, C_STF), 0#, TOL_FR, "01g 27001: STF 0"
    VerificarAprox Cel(lo, 1, C_MARGEM), 0.28, 0.000000000001, "01h a " & ChrW(226) & "ncora (margem) n" & ChrW(227) & "o muda"

    ' linha 2: caso 3B (27009 tem IPI 5% e ST 10%)
    Set esp = Esperado(0.12, 0.05, 0.1, 0.11, 1#, 0#, 500#, 0.12, 0.05, 0#, 0#, 0.28, 12#)
    VerificarAprox esp("PFC"), 1940.394, TOL_RS, "01i (confer" & ChrW(234) & "ncia do esperado) caso 3B: PFC 1.940,3940"
    ConferirLinha lo, 2, esp, "01j 27009 (caso 3B)"
    VerificarAprox Cel(lo, 2, C_IPIF), 0.05, TOL_FR, "01k 27009: IPIF 0,05"
    VerificarAprox Cel(lo, 2, C_STF), 0.1, TOL_FR, "01l 27009: STF 0,10"

    ' linha 3: operação em minúsculas, fator 0,5
    Set esp = Esperado(0.12, 0.05, 0.1, 0.11, 0.5, 0#, 500#, 0.12, 0.05, 0#, 0#, 0.28, 12#)
    ConferirLinha lo, 3, esp, "01m 27009 com _op12 (fator 0,5)"
    VerificarAprox Cel(lo, 3, C_IPIF), 0.05, TOL_FR, "01n 27009 _op12: IPIF continua cadastral (sem fator)"

    ' linhas sem impostos: impostos vazios, derivadas limpas, âncora preservada (RF-11)
    VerificarVazio Cel(lo, 4, C_ICMS), "01o opera" & ChrW(231) & ChrW(227) & "o vazia: ICMS"
    VerificarVazio Cel(lo, 4, C_PFC), "01p opera" & ChrW(231) & ChrW(227) & "o vazia: Pre" & ChrW(231) & "o Final limpo"
    VerificarAprox Cel(lo, 4, C_MARGEM), 0.28, 0.000000000001, "01q opera" & ChrW(231) & ChrW(227) & "o vazia: margem preservada"
    VerificarVazio Cel(lo, 5, C_ICMS), "01r opera" & ChrW(231) & ChrW(227) & "o n" & ChrW(227) & "o cadastrada: ICMS"
    VerificarVazio Cel(lo, 5, C_PFC), "01s opera" & ChrW(231) & ChrW(227) & "o n" & ChrW(227) & "o cadastrada: pre" & ChrW(231) & "o limpo"
    VerificarVazio Cel(lo, 6, C_ICMS), "01t SKU fora da base: ICMS"
    VerificarVazio Cel(lo, 6, C_IPIF), "01u SKU fora da base: IPIF"
    VerificarVazio Cel(lo, 6, C_PFC), "01v SKU fora da base: pre" & ChrW(231) & "o limpo"
    VerificarAprox Cel(lo, 7, C_PFC), 777#, 0.000000000001, "01w custo 0: linha ignorada (pre" & ChrW(231) & "o mantido)"
    VerificarVazio Cel(lo, 8, C_PFC), "01x " & ChrW(226) & "ncora vazia: derivadas limpas"
    VerificarAprox Cel(lo, 9, C_PFC), 555#, 0.000000000001, "01y " & ChrW(226) & "ncora ""abc"": linha ignorada"

    msg = Pricing2027_UltimaMensagem()
    Verificar Pricing2027_QtdAvisos() = 1, "01z uma " & ChrW(250) & "nica mensagem (RF-11): " & Pricing2027_QtdAvisos()
    Verificar InStr(1, msg, "99999", vbTextCompare) > 0, "01aa a mensagem lista o c" & ChrW(243) & "digo sem impostos (99999)"
    Verificar InStr(1, msg, "_OP_X", vbTextCompare) > 0, "01ab a mensagem lista a opera" & ChrW(231) & ChrW(227) & "o n" & ChrW(227) & "o cadastrada"
    Verificar InStr(1, msg, "27001", vbTextCompare) = 0, "01ac c" & ChrW(243) & "digos com impostos n" & ChrW(227) & "o entram na lista"

    ' modo Preço Final Caixa com âncora: a margem sai calculada
    Set lo = NovaTabela(2)
    Escrever lo, Array( _
        L(27001#, 12#, 500#, 0.12, 0#, 0.05, 0#, "_OP_INTG", C_PFC, 1443.1045), _
        L(27009#, 12#, 500#, 0.12, 0#, 0.05, 0#, "_OP_INTG", C_PFC, 1940.394))
    MotorPrecificacaoMultidirecional MODO_PRECO_FINAL_CAIXA
    VerificarAprox Cel(lo, 1, C_MARGEM), 0.28, 0.000001, "01ad modo PFC: margem 28% volta"
    VerificarAprox Cel(lo, 2, C_MARGEM), 0.28, 0.000001, "01ae modo PFC (caso 3B): margem 28% volta"
    VerificarAprox Cel(lo, 1, C_PNC), 1316.2256, TOL_RS, "01af modo PFC: PNC"
    VerificarAprox Cel(lo, 1, C_PFC), 1443.1045, 0.000000000001, "01ag modo PFC: a " & ChrW(226) & "ncora n" & ChrW(227) & "o muda"
End Sub

' ==============================================================================
' 02: ida e volta nos quatro modos de preço (Critério 5, no adapter)
' ==============================================================================
Private Sub Test_02_IdaEVolta()
    Dim lo As ListObject
    Dim modos As Variant
    Dim cols As Variant
    Dim valores(1 To 3, 1 To 4) As Double
    Dim j As Long, k As Long, i As Long
    Dim linhas(0 To 2) As Variant
    Dim modo As String
    Dim nome As String

    TstLog "--- 02 ida e volta nos modos de pre" & ChrW(231) & "o ---"
    Ligar "PR", DateSerial(2027, 1, 1), vbNullString
    Set lo = NovaTabela(3)
    Escrever lo, Array( _
        L(27001#, 12#, 500#, 0.12, 0.02, 0.05, 0.01, "_OP_INTG", C_MARGEM, 0.28), _
        L(27009#, 12#, 500#, 0.12, 0.02, 0.05, 0.01, "_OP_INTG", C_MARGEM, 0.28), _
        L(27009#, 6#, 320#, 0.1, 0#, 0.03, 0#, "_OP12", C_MARGEM, 0.3))
    MotorPrecificacaoMultidirecional MODO_MARGEM_BRUTA

    modos = Array(MODO_PRECO_FINAL_CAIXA, MODO_PRECO_FINAL_UNITARIO, MODO_PRECO_NF_CAIXA, MODO_PRECO_NF_UNITARIO)
    cols = Array(C_PFC, C_PFU, C_PNC, C_PNU)
    For i = 1 To 3
        For k = 0 To 3
            valores(i, k + 1) = Cel(lo, i, CLng(cols(k)))
        Next k
    Next i

    For j = 0 To 3
        modo = CStr(modos(j))
        linhas(0) = L(27001#, 12#, 500#, 0.12, 0.02, 0.05, 0.01, "_OP_INTG", CLng(cols(j)), valores(1, j + 1))
        linhas(1) = L(27009#, 12#, 500#, 0.12, 0.02, 0.05, 0.01, "_OP_INTG", CLng(cols(j)), valores(2, j + 1))
        linhas(2) = L(27009#, 6#, 320#, 0.1, 0#, 0.03, 0#, "_OP12", CLng(cols(j)), valores(3, j + 1))
        Set lo = NovaTabela(3)
        Escrever lo, linhas
        MotorPrecificacaoMultidirecional modo
        nome = "02 modo " & modo
        VerificarAprox Cel(lo, 1, C_MARGEM), 0.28, 0.000000001, nome & ": linha 1, margem volta a 28%"
        VerificarAprox Cel(lo, 2, C_MARGEM), 0.28, 0.000000001, nome & ": linha 2, margem volta a 28%"
        VerificarAprox Cel(lo, 3, C_MARGEM), 0.3, 0.000000001, nome & ": linha 3, margem volta a 30%"
        For i = 1 To 3
            For k = 0 To 3
                If k <> j Then
                    VerificarAprox Cel(lo, i, CLng(cols(k))), valores(i, k + 1), 0.000000001, nome & ": linha " & i & ", coluna " & (k + 1) & " igual " & ChrW(224) & " de partida"
                End If
            Next k
        Next i
    Next j
End Sub

' ==============================================================================
' 03: Critério 13 (herança mantém a margem)
' ==============================================================================
Private Sub Test_03_Heranca()
    Dim lo As ListObject
    Dim cab As Variant
    Dim dados(1 To 3, 1 To 9) As Variant
    Dim custos As Object
    Dim amb As Object
    Dim resp As String
    Dim esp As Object
    Dim antes As String
    Dim dadosRuins(1 To 1, 1 To 2) As Variant
    Dim cabRuim As Variant

    TstLog "--- 03 Crit" & ChrW(233) & "rio 13 (heran" & ChrW(231) & "a) ---"
    Set lo = NovaTabela(5)
    Escrever lo, Array( _
        L(11111#, 1#, 1#, 0#, 0#, 0#, 0#, "_OP_INTG", C_MARGEM, 0.1), _
        L(22222#, 1#, 1#, 0#, 0#, 0#, 0#, "_OP_INTG", C_MARGEM, 0.1), _
        L(33333#, 1#, 1#, 0#, 0#, 0#, 0#, "_OP_INTG", C_MARGEM, 0.1), _
        L(44444#, 1#, 1#, 0#, 0#, 0#, 0#, "_OP_INTG", C_MARGEM, 0.1), _
        L(55555#, 1#, 1#, 0#, 0#, 0#, 0#, "_OP_INTG", C_MARGEM, 0.1))

    ' CfPcfic de 2026 (com Pis/Cofins e colunas que 2027 ignora)
    cab = Array("C" & ChrW(243) & "digo", "Descri" & ChrW(231) & ChrW(227) & "o", "Opera" & ChrW(231) & ChrW(227) & "o", "Frete", "Comiss" & ChrW(227) & "o", _
                "Acordo", "Pis/Cofins", "IPI", "Margem Bruta (%)")
    dados(1, 1) = 27001#: dados(1, 2) = "X": dados(1, 3) = "_OP_INTG": dados(1, 4) = 0.12: dados(1, 5) = 0.05: dados(1, 6) = 0#: dados(1, 7) = 0.09: dados(1, 8) = 0#: dados(1, 9) = 0.25
    dados(2, 1) = 27009#: dados(2, 2) = "Y": dados(2, 3) = "_OP_INTG": dados(2, 4) = 0.12: dados(2, 5) = 0.05: dados(2, 6) = 0#: dados(2, 7) = 0.09: dados(2, 8) = 0.05: dados(2, 9) = 0.3
    dados(3, 1) = 27005#: dados(3, 2) = "Z": dados(3, 3) = "_OP_INTG": dados(3, 4) = 0.12: dados(3, 5) = 0.05: dados(3, 6) = 0#: dados(3, 7) = 0.09: dados(3, 8) = 0.05: dados(3, 9) = Empty

    Set custos = CreateObject("Scripting.Dictionary")
    custos("27001") = Array(500#, 12#)
    custos("27009") = Array(500#, 12#)
    custos("27005") = Array(300#, 6#)
    Set amb = Ambiente("PR", DateSerial(2027, 1, 1), vbNullString)
    Set amb("custos") = custos
    Pricing2027_AmbienteTeste amb

    resp = Pricing_ImportarLinhasHerdadas(cab, dados)
    Verificar InStr(1, resp, """Status"":""OK""", vbBinaryCompare) > 0, "13a resposta OK: " & Left$(resp, 120)
    Verificar InStr(1, resp, """linhas"":3", vbBinaryCompare) > 0, "13b resposta informa 3 linhas"
    Verificar InStr(1, resp, """CorrelationId"":""", vbBinaryCompare) > 0, "13c resposta no formato do RF-02 (CorrelationId)"

    Set lo = Nothing
    Dim est As New clsListState
    Verificar est.Init(), "13d a CfPcfic continua achada"
    Set lo = est.Tabela
    Verificar lo.ListRows.Count = 3, "13e 3 linhas na CfPcfic (as 5 antigas sa" & ChrW(237) & "ram): " & lo.ListRows.Count
    VerificarAprox Cel(lo, 1, C_COD), 27001#, 0.000000001, "13f linha 1: c" & ChrW(243) & "digo 27001"
    VerificarAprox Cel(lo, 2, C_COD), 27009#, 0.000000001, "13g linha 2: c" & ChrW(243) & "digo 27009"
    VerificarAprox Cel(lo, 3, C_COD), 27005#, 0.000000001, "13h linha 3: c" & ChrW(243) & "digo 27005"
    VerificarAprox Cel(lo, 1, C_MARGEM), 0.25, 0.000000000001, "13i margem 0,25 mantida"
    VerificarAprox Cel(lo, 2, C_MARGEM), 0.3, 0.000000000001, "13j margem 0,30 mantida"
    VerificarVazio Cel(lo, 3, C_MARGEM), "13k margem da 3" & ChrW(170) & " linha"
    Set esp = Esperado(0.12, 0#, 0#, 0.11, 1#, 0#, 500#, 0.12, 0.05, 0#, 0#, 0.25, 12#)
    ConferirLinha lo, 1, esp, "13l linha 1 recalculada"
    Set esp = Esperado(0.12, 0.05, 0.1, 0.11, 1#, 0#, 500#, 0.12, 0.05, 0#, 0#, 0.3, 12#)
    ConferirLinha lo, 2, esp, "13m linha 2 recalculada"
    VerificarVazio Cel(lo, 3, C_PFC), "13n 3" & ChrW(170) & " linha sem pre" & ChrW(231) & "os (margem vazia)"
    Verificar lo.ListColumns(Col_MargemBruta()).DataBodyRange.Cells(1, 1).Font.Bold = True, "13o " & ChrW(226) & "ncora Margem destacada (negrito)"
    Verificar Not lo.ListColumns(Col_PrecoFinalCaixa()).DataBodyRange.Cells(1, 1).Font.Bold, "13p as outras " & ChrW(226) & "ncoras sem destaque"
    VerificarAprox Cel(lo, 1, C_FRETE), 0.12, 0.000000000001, "13q Frete herdado"
    VerificarAprox Cel(lo, 2, C_COMISSAO), 0.05, 0.000000000001, "13r Comiss" & ChrW(227) & "o herdada"
    Verificar CStr(Cel(lo, 1, C_OPERACAO)) = "_OP_INTG", "13s Opera" & ChrW(231) & ChrW(227) & "o herdada"

    ' sem a coluna Código: ERRO 1407 e a CfPcfic de destino intacta
    antes = Assinatura(lo)
    cabRuim = Array("Descri" & ChrW(231) & ChrW(227) & "o", "Margem Bruta (%)")
    dadosRuins(1, 1) = "X": dadosRuins(1, 2) = 0.2
    resp = Pricing_ImportarLinhasHerdadas(cabRuim, dadosRuins)
    Verificar InStr(1, resp, """Status"":""ERRO""", vbBinaryCompare) > 0 And InStr(1, resp, """ErrorCode"":1407", vbBinaryCompare) > 0, "13t sem C" & ChrW(243) & "digo: ERRO 1407"
    Verificar Assinatura(lo) = antes, "13u sem C" & ChrW(243) & "digo: a CfPcfic de destino ficou intacta"
    cabRuim = Array("C" & ChrW(243) & "digo", "Frete")
    resp = Pricing_ImportarLinhasHerdadas(cabRuim, dadosRuins)
    Verificar InStr(1, resp, """ErrorCode"":1407", vbBinaryCompare) > 0, "13v sem Margem Bruta (%): ERRO 1407"
    resp = Pricing_ImportarLinhasHerdadas(cab, "n" & ChrW(227) & "o " & ChrW(233) & " matriz")
    Verificar InStr(1, resp, """ErrorCode"":1407", vbBinaryCompare) > 0, "13w dados que n" & ChrW(227) & "o s" & ChrW(227) & "o matriz: ERRO 1407"
    resp = Pricing_ImportarLinhasHerdadas("x", dados)
    Verificar InStr(1, resp, """ErrorCode"":1407", vbBinaryCompare) > 0, "13x cabe" & ChrW(231) & "alho que n" & ChrW(227) & "o " & ChrW(233) & " vetor: ERRO 1407"
    Verificar Assinatura(lo) = antes, "13y erros de entrada n" & ChrW(227) & "o alteram a tabela"
    Pricing2027_AmbienteTeste Nothing
End Sub

' ==============================================================================
' 04: Critério 15 (cache e troca de vigência)
' ==============================================================================
Private Sub Test_04_Cache()
    Dim lo As ListObject
    Dim t0 As Double
    Dim d1 As Object, d2 As Object, d3 As Object
    Dim esp As Object
    Dim amb As Object
    Dim pfc1 As Variant, pfc2 As Variant

    TstLog "--- 04 Crit" & ChrW(233) & "rio 15 (cache e vig" & ChrW(234) & "ncia) ---"
    Set amb = Ambiente("PR", DateSerial(2027, 1, 1), vbNullString)
    Pricing2027_AmbienteTeste amb
    Set d1 = Pricing_ObterImpostos2027("PR", vbNullString, DateSerial(2027, 1, 1))
    Set d2 = Pricing_ObterImpostos2027("PR", vbNullString, DateSerial(2027, 1, 1))
    Verificar d1 Is d2, "15a mesma UF, munic" & ChrW(237) & "pio e vig" & ChrW(234) & "ncia: o cache devolve o mesmo dicion" & ChrW(225) & "rio"
    Set d3 = Pricing_ObterImpostos2027("PR", vbNullString, DateSerial(2027, 4, 1))
    Verificar Not (d3 Is d2), "15b outra vig" & ChrW(234) & "ncia n" & ChrW(227) & "o reaproveita o cache"
    Verificar d3("27001").CBS = 0.113 And d2("27001").CBS = 0.11, "15c cada vig" & ChrW(234) & "ncia com a sua CBS (0,113 e 0,11)"
    Set d2 = Pricing_ObterImpostos2027("PR", "4106902", DateSerial(2027, 4, 1))
    Verificar Not (d3 Is d2), "15d outro munic" & ChrW(237) & "pio: chave diferente"
    Pricing_LimparCacheImpostos
    Set d1 = Pricing_ObterImpostos2027("PR", "4106902", DateSerial(2027, 4, 1))
    Verificar Not (d1 Is d2), "15e Pricing_LimparCacheImpostos obriga nova leitura"

    ' recalcular com 01/01/2027, trocar para 01/04/2027 e recalcular (< 5 s)
    Set lo = NovaTabela(1)
    Escrever lo, Array(L(27001#, 12#, 500#, 0.12, 0#, 0.05, 0#, "_OP_INTG", C_MARGEM, 0.28))
    t0 = Timer
    amb("data") = DateSerial(2027, 1, 1)
    Pricing2027_AmbienteTeste amb
    Pricing_RecalcularTabela MODO_MARGEM_BRUTA
    pfc1 = Cel(lo, 1, C_PFC)
    amb("data") = DateSerial(2027, 4, 1)
    Pricing_LimparCacheImpostos
    Pricing_RecalcularTabela MODO_MARGEM_BRUTA
    pfc2 = Cel(lo, 1, C_PFC)
    Verificar Decorrido(t0) < 5#, "15f os dois rec" & ChrW(225) & "lculos em menos de 5 s (" & Format$(Decorrido(t0), "0.000") & " s)"
    Set esp = Esperado(0.12, 0#, 0#, 0.11, 1#, 0#, 500#, 0.12, 0.05, 0#, 0#, 0.28, 12#)
    VerificarAprox pfc1, esp("PFC"), TOL_RS, "15g 01/01/2027: PFC com CBS 0,11"
    Set esp = Esperado(0.12, 0#, 0#, 0.113, 1#, 0#, 500#, 0.12, 0.05, 0#, 0#, 0.28, 12#)
    VerificarAprox pfc2, esp("PFC"), TOL_RS, "15h 01/04/2027: PFC com a CBS da linha 2 (0,113)"
    Verificar CDbl(pfc2) > CDbl(pfc1), "15i a CBS maior d" & ChrW(225) & " pre" & ChrW(231) & "o maior"
    Pricing2027_AmbienteTeste Nothing
End Sub

' ==============================================================================
' 05: Critério 16 (desempenho)
' ==============================================================================
Private Sub Test_05_Desempenho()
    Dim lo As ListObject
    Dim linhas() As Variant
    Dim i As Long
    Dim t0 As Double, tFrio As Double, tQuente As Double
    Dim cods As Variant

    TstLog "--- 05 Crit" & ChrW(233) & "rio 16 (desempenho, 2.000 linhas) ---"
    Ligar "PR", DateSerial(2027, 1, 1), vbNullString
    cods = Array(27001#, 27002#, 27004#, 27005#, 27006#, 27007#, 27008#, 27009#, 27010#, 27011#)
    ReDim linhas(0 To 1999)
    For i = 0 To 1999
        linhas(i) = L(cods(i Mod 10), 12#, 100# + (i Mod 50), 0.05, 0.02, 0.03, 0#, IIf(i Mod 4 = 0, "_OP12", "_OP_INTG"), C_MARGEM, 0.2 + (i Mod 5) * 0.02)
    Next i
    Set lo = NovaTabela(2000)
    Escrever lo, linhas

    t0 = Timer
    MotorPrecificacaoMultidirecional MODO_MARGEM_BRUTA
    tFrio = Decorrido(t0)
    t0 = Timer
    MotorPrecificacaoMultidirecional MODO_MARGEM_BRUTA
    tQuente = Decorrido(t0)
    TstLog " [PERF] 2.000 linhas: " & Format$(tFrio, "0.000") & " s (1" & ChrW(170) & " vez, l" & ChrW(234) & " a base) e " & Format$(tQuente, "0.000") & _
           " s (cache quente). Compare o 2" & ChrW(186) & " valor com o do motor de 2026 (RunPricing2026ParityTests registra o tempo dele)."
    Verificar tQuente < 10#, "16a rec" & ChrW(225) & "lculo com cache quente em menos de 10 s"
    Verificar IsNumeric(Cel(lo, 2000, C_PFC)) And Not IsEmpty(Cel(lo, 2000, C_PFC)), "16b a " & ChrW(250) & "ltima linha foi calculada"
    Verificar Pricing2027_QtdAvisos() = 0, "16c sem mensagens (todos os SKUs t" & ChrW(234) & "m impostos)"
    Pricing2027_AmbienteTeste Nothing
End Sub

' ==============================================================================
' 06: Critério 17 (restauração do estado em qualquer erro)
' ==============================================================================
Private Sub Test_06_Restauracao()
    Dim lo As ListObject
    Dim antes As String
    Dim amb As Object
    Dim casos As Variant
    Dim i As Long
    Dim se As Boolean, ev As Boolean, calc As Long, cur As Long
    Dim rotulo As String
    Dim msg As String

    TstLog "--- 06 Crit" & ChrW(233) & "rio 17 (restaura" & ChrW(231) & ChrW(227) & "o) ---"
    Set lo = NovaTabela(2)
    Escrever lo, Array( _
        L(27001#, 12#, 500#, 0.12, 0#, 0.05, 0#, "_OP_INTG", C_MARGEM, 0.28), _
        L(27009#, 12#, 500#, 0.12, 0#, 0.05, 0#, "_OP_INTG", C_MARGEM, 0.28))
    lo.DataBodyRange.Cells(1, C_PFC).Value2 = 1234.5
    lo.DataBodyRange.Cells(1, C_ICMS).Value2 = 0.5
    antes = Assinatura(lo)

    ' (rótulo, data, município, base, código esperado)
    casos = Array( _
        Array("1404 data vazia", Empty, "", "", 1404), _
        Array("1404 data inv" & ChrW(225) & "lida", "abc", "", "", 1404), _
        Array("1401 data de 2026", DateSerial(2026, 12, 31), "", "", 1401), _
        Array("1406 munic" & ChrW(237) & "pio inv" & ChrW(225) & "lido", DateSerial(2027, 1, 1), "41069", "", 1406), _
        Array("1406 munic" & ChrW(237) & "pio de outra UF", DateSerial(2027, 1, 1), "3550308", "", 1406), _
        Array("1402 base sem calc_cbs", DateSerial(2027, 1, 1), "", "sem_calc_cbs", 1402), _
        Array("1405 vig" & ChrW(234) & "ncias sobrepostas", DateSerial(2027, 7, 1), "", "sobreposta", 1405), _
        Array("base ausente", DateSerial(2027, 1, 1), "", "ausente", 0))

    For i = LBound(casos) To UBound(casos)
        Set amb = Ambiente("PR", DateSerial(2027, 1, 1), vbNullString)
        If IsEmpty(casos(i)(1)) Then amb.Remove "data": amb("data") = Empty Else amb("data") = casos(i)(1)
        amb("municipio") = casos(i)(2)
        Select Case CStr(casos(i)(3))
            Case "sem_calc_cbs": amb("base") = Replace(m_Fixture, ".xlsx", "_sem_calc_cbs.xlsx")
            Case "sobreposta":   amb("base") = Replace(m_Fixture, ".xlsx", "_sobreposta.xlsx")
            Case "ausente":      amb("base") = Replace(m_Fixture, ".xlsx", "_NAO_EXISTE.xlsx")
        End Select
        Pricing2027_AmbienteTeste amb
        rotulo = "17 " & CStr(casos(i)(0))

        Application.ScreenUpdating = True
        Application.EnableEvents = True
        ' o 1o caso parte do calculo automatico; os demais, do manual (evita recalcular o arquivo inteiro 8 vezes)
        If i = LBound(casos) Then Application.Calculation = xlCalculationAutomatic Else Application.Calculation = xlCalculationManual
        se = Application.ScreenUpdating: ev = Application.EnableEvents: calc = Application.Calculation: cur = Application.Cursor

        Pricing_RecalcularTabela MODO_MARGEM_BRUTA

        Verificar Application.ScreenUpdating = se And Application.EnableEvents = ev And Application.Calculation = calc And Application.Cursor = cur, _
                  rotulo & ": cursor, eventos, tela e c" & ChrW(225) & "lculo restaurados"
        Verificar Assinatura(lo) = antes, rotulo & ": a CfPcfic n" & ChrW(227) & "o foi tocada"
        Verificar Pricing2027_QtdAvisos() = 1, rotulo & ": o usu" & ChrW(225) & "rio foi avisado uma vez (" & Pricing2027_QtdAvisos() & ")"
        msg = Pricing2027_UltimaMensagem()
        If CLng(casos(i)(4)) > 0 Then
            Verificar InStr(1, msg, CStr(casos(i)(4)), vbTextCompare) > 0, rotulo & ": a mensagem traz o c" & ChrW(243) & "digo " & casos(i)(4) & " (" & Left$(msg, 90) & ")"
        Else
            Verificar Len(msg) > 0, rotulo & ": h" & ChrW(225) & " mensagem"
        End If
    Next i

    ' sem UF
    Set amb = Ambiente("", DateSerial(2027, 1, 1), vbNullString)
    Pricing2027_AmbienteTeste amb
    Pricing_RecalcularTabela MODO_MARGEM_BRUTA
    Verificar Assinatura(lo) = antes And Pricing2027_QtdAvisos() = 1, "17 UF vazia: avisa e n" & ChrW(227) & "o toca a tabela"
    Pricing2027_AmbienteTeste Nothing
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False
End Sub

' ==============================================================================
' 08: porta pública (modos de 2026 e destaque)
' ==============================================================================
Private Sub Test_08_PortaPublica()
    Dim lo As ListObject
    Dim est As New clsListState

    TstLog "--- 08 porta p" & ChrW(250) & "blica ---"
    Ligar "PR", DateSerial(2027, 1, 1), vbNullString
    Set lo = NovaTabela(1)
    Escrever lo, Array(L(27001#, 12#, 500#, 0.12, 0#, 0.05, 0#, "_OP_INTG", C_PNC, 1316.2256))
    Pricing_RecalcularTabela MODO_PRECO_BASE_CAIXA
    VerificarAprox Cel(lo, 1, C_MARGEM), 0.28, 0.00001, "08a MODO_PRECO_BASE_CAIXA vira Pre" & ChrW(231) & "o NF Caixa: margem 28%"
    Verificar lo.ListColumns(Col_PrecoNFCaixa()).DataBodyRange.Cells(1, 1).Font.Bold = True, "08b a coluna Pre" & ChrW(231) & "o NF Caixa fica em destaque"
    Verificar Not lo.ListColumns(Col_MargemBruta()).DataBodyRange.Cells(1, 1).Font.Bold, "08c a margem deixa de ser destacada"
    Verificar est.Init(), "08d clsListState acha a tabela"
    VerificarIgualModo Pricing_DetectarModoAtual(est), MODO_PRECO_NF_CAIXA, "08e o modo atual " & ChrW(233) & " detectado pelo negrito"
    Pricing_RecalcularTabela
    VerificarAprox Cel(lo, 1, C_MARGEM), 0.28, 0.00001, "08f sem modo: recalcula mantendo a " & ChrW(226) & "ncora atual"
    Pricing_AplicarDestaqueAncora est, MODO_PRECO_FINAL_UNITARIO
    Verificar lo.ListColumns(Col_PrecoFinalUnitario()).DataBodyRange.Cells(1, 1).Font.Bold = True, "08g Pricing_AplicarDestaqueAncora muda o destaque"
    Verificar Not lo.ListColumns(Col_PrecoNFCaixa()).DataBodyRange.Cells(1, 1).Font.Bold, "08h e tira o da " & ChrW(226) & "ncora anterior"
    MotorPrecificacaoMultidirecional "MODO_INEXISTENTE"
    Verificar Pricing2027_QtdAvisos() >= 1 And InStr(1, Pricing2027_UltimaMensagem(), "desconhecido", vbTextCompare) > 0, "08i modo desconhecido: aviso"
    Pricing2027_AmbienteTeste Nothing
End Sub

Private Sub VerificarIgualModo(ByVal obtido As String, ByVal esperado As String, ByVal nome As String)
    Verificar obtido = esperado, nome & " (obtido " & obtido & ")"
End Sub

' ==============================================================================
' 07: Critério 18 (Setup2027_Preparar idempotente)
' ==============================================================================
Private Sub Test_07_Setup()
    Dim nomes As Variant
    Dim guardados(0 To 2) As Variant           ' RefersTo dos nomes que já existiam
    Dim visiveis(0 To 2) As Boolean
    Dim existiam(0 To 2) As Boolean
    Dim i As Long, k As Long
    Dim ws As Worksheet
    Dim celulas As Variant
    Dim valores(0 To 3) As Variant
    Dim formatos(0 To 3) As Variant
    Dim temAba As Boolean
    Dim lo As ListObject
    Dim relatorio As String
    Dim recusado As Boolean
    Dim antes As String
    Dim colunas As Long
    Dim nm As Name
    Dim cab As Variant
    Dim v As Variant

    TstLog "--- 07 Crit" & ChrW(233) & "rio 18 (Setup_Preparar2027) ---"
    nomes = Array(NOME_CFG_DATA_VIGENCIA, NOME_CFG_MUNICIPIO, NOME_CFG_REGIME)

    ' guarda e remove os nomes cfg_* que o arquivo já tenha
    For i = 0 To 2
        Set nm = NomeOuNada(CStr(nomes(i)))
        If Not nm Is Nothing Then
            existiam(i) = True
            guardados(i) = nm.RefersTo
            visiveis(i) = nm.Visible
            nm.Delete
        End If
    Next i
    ' células que o Setup escreve em AreaCartoes
    celulas = Array("U5", "V5", "U7", "V7")
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(ABA_PARAMETROS)
    On Error GoTo 0
    temAba = Not (ws Is Nothing)
    If temAba Then
        For k = 0 To 3
            valores(k) = ws.Range(CStr(celulas(k))).Formula
            formatos(k) = ws.Range(CStr(celulas(k))).NumberFormat
        Next k
    End If

    ' CfPcfic de 2026 (cabeçalhos que o Setup converte), com a "CBS" do modelo de 2027 atual na 1ª rodada
    cab = Array("C" & ChrW(243) & "digo", "Descri" & ChrW(231) & ChrW(227) & "o", "Qtd Padr" & ChrW(227) & "o", "Custo", "Frete", "Acordo", _
                "Comiss" & ChrW(227) & "o", "Outros", "Opera" & ChrW(231) & ChrW(227) & "o", "ICMS", "Pis/Cofins", "IPI", "ICMS ST", "IPIF", "STF", _
                "Margem Bruta (%)", "Pre" & ChrW(231) & "o Final Unit" & ChrW(225) & "rio", "Pre" & ChrW(231) & "o Final Caixa", _
                "P.Base Un - Ex IPI/ST", "P. Base - Ex IPI/ST")
    Set lo = TabelaComCabecalho(cab)
    colunas = lo.ListColumns.Count

    relatorio = Setup2027_Preparar(m_Fixture, recusado)
    Verificar Not recusado, "18a 1" & ChrW(170) & " execu" & ChrW(231) & ChrW(227) & "o: n" & ChrW(227) & "o recusada"
    Verificar ColunaExiste(lo, Col_PrecoNFCaixa()) And ColunaExiste(lo, Col_PrecoNFUnitario()) And ColunaExiste(lo, Col_CBSIBS()), _
              "18b colunas Pre" & ChrW(231) & "o NF Caixa, Pre" & ChrW(231) & "o NF Unit" & ChrW(225) & "rio e CBS/IBS criadas"
    Verificar Not ColunaExiste(lo, "Pis/Cofins") And Not ColunaExiste(lo, "P. Base - Ex IPI/ST") And Not ColunaExiste(lo, "P.Base Un - Ex IPI/ST"), _
              "18c as colunas antigas deixaram de existir"
    Verificar lo.ListColumns.Count = colunas, "18d o n" & ChrW(250) & "mero de colunas n" & ChrW(227) & "o mudou"
    VerificarPosicao lo, "Pis/Cofins", Col_CBSIBS(), 11, "18e CBS/IBS na posi" & ChrW(231) & ChrW(227) & "o da Pis/Cofins"
    Verificar Not (NomeOuNada(NOME_CFG_REGIME) Is Nothing), "18f cfg_RegimeModelo criado"
    If Not NomeOuNada(NOME_CFG_REGIME) Is Nothing Then
        Verificar Not NomeOuNada(NOME_CFG_REGIME).Visible, "18g cfg_RegimeModelo oculto"
        Verificar InStr(1, NomeOuNada(NOME_CFG_REGIME).RefersTo, REGIME_RTC, vbTextCompare) > 0, "18h cfg_RegimeModelo = RTC_2027"
    End If
    If temAba Then
        Verificar Not (NomeOuNada(NOME_CFG_DATA_VIGENCIA) Is Nothing) And Not (NomeOuNada(NOME_CFG_MUNICIPIO) Is Nothing), "18i cfg_DataVigencia e cfg_MunicipioIBGE criados"
    End If
    Verificar Len(relatorio) > 0, "18j o Setup devolve o resumo"

    ' 2ª execução: idempotente
    antes = AssinaturaCabecalho(lo)
    relatorio = Setup2027_Preparar(m_Fixture, recusado)
    Verificar Not recusado, "18k 2" & ChrW(170) & " execu" & ChrW(231) & ChrW(227) & "o: n" & ChrW(227) & "o recusada"
    Verificar AssinaturaCabecalho(lo) = antes And lo.ListColumns.Count = colunas, "18l 2" & ChrW(170) & " execu" & ChrW(231) & ChrW(227) & "o: nenhuma coluna duplicada nem alterada"
    Verificar InStr(1, relatorio, "pronta", vbTextCompare) > 0, "18m o resumo diz que as colunas j" & ChrW(225) & " estavam prontas"

    ' modelo de 2027 atual: a coluna chama "CBS" (e não "Pis/Cofins")
    Set lo = TabelaComCabecalho(SubstituirNome(cab, "Pis/Cofins", "CBS"))
    relatorio = Setup2027_Preparar(m_Fixture, recusado)
    Verificar ColunaExiste(lo, Col_CBSIBS()) And Not ColunaExiste(lo, "CBS"), "18n a coluna ""CBS"" do modelo de 2027 vira CBS/IBS"

    ' arquivo marcado como LEGADO: recusa sem alterar
    Set lo = TabelaComCabecalho(cab)
    antes = AssinaturaCabecalho(lo)
    NomeOuNada(NOME_CFG_REGIME).Delete
    ThisWorkbook.Names.Add Name:=NOME_CFG_REGIME, RefersTo:="=""LEGADO""", Visible:=False
    relatorio = Setup2027_Preparar(m_Fixture, recusado)
    Verificar recusado, "18o cfg_RegimeModelo = LEGADO: convers" & ChrW(227) & "o recusada"
    Verificar AssinaturaCabecalho(lo) = antes, "18p a recusa n" & ChrW(227) & "o alterou nenhuma coluna"
    Verificar InStr(1, relatorio, "LEGADO", vbTextCompare) > 0, "18q a mensagem cita o regime encontrado"

    ' devolve o que o arquivo tinha
    On Error Resume Next
    For i = 0 To 2
        Set nm = NomeOuNada(CStr(nomes(i)))
        If Not nm Is Nothing Then nm.Delete
        If existiam(i) Then ThisWorkbook.Names.Add Name:=CStr(nomes(i)), RefersTo:=CStr(guardados(i)), Visible:=visiveis(i)
    Next i
    If temAba Then
        For k = 0 To 3
            ws.Range(CStr(celulas(k))).ClearContents
            ws.Range(CStr(celulas(k))).NumberFormat = CStr(formatos(k))
            If Len(CStr(valores(k))) > 0 Then ws.Range(CStr(celulas(k))).Formula = valores(k)
        Next k
    End If
    Err.Clear
    On Error GoTo 0
End Sub

Private Function TabelaComCabecalho(ByVal cab As Variant) As ListObject
    Dim arr() As Variant
    Dim j As Long
    Dim rng As Range
    Dim lo As ListObject

    Do While m_Ws.ListObjects.Count > 0
        m_Ws.ListObjects(1).Delete
    Loop
    m_Ws.Cells.Clear
    ReDim arr(1 To 2, 1 To UBound(cab) - LBound(cab) + 1)
    For j = 1 To UBound(arr, 2)
        arr(1, j) = cab(LBound(cab) + j - 1)
        arr(2, j) = j
    Next j
    Set rng = m_Ws.Range(m_Ws.Cells(1, 1), m_Ws.Cells(2, UBound(arr, 2)))
    rng.Value2 = arr
    Set lo = m_Ws.ListObjects.Add(xlSrcRange, rng, , xlYes)
    lo.Name = TABELA_PRECIFICACAO
    Set TabelaComCabecalho = lo
End Function

Private Function SubstituirNome(ByVal cab As Variant, ByVal de As String, ByVal para As String) As Variant
    Dim saida() As Variant
    Dim j As Long

    ReDim saida(LBound(cab) To UBound(cab))
    For j = LBound(cab) To UBound(cab)
        If CStr(cab(j)) = de Then saida(j) = para Else saida(j) = cab(j)
    Next j
    SubstituirNome = saida
End Function

Private Function ColunaExiste(ByVal lo As ListObject, ByVal nome As String) As Boolean
    Dim lc As ListColumn

    For Each lc In lo.ListColumns
        If StrComp(lc.Name, nome, vbTextCompare) = 0 Then
            ColunaExiste = True
            Exit Function
        End If
    Next lc
End Function

' A coluna novaNome precisa estar na posição pos (1 = primeira) da tabela.
Private Sub VerificarPosicao(ByVal lo As ListObject, ByVal antigaNome As String, ByVal novaNome As String, _
                             ByVal pos As Long, ByVal descricao As String)
    Dim ok As Boolean

    If pos >= 1 And pos <= lo.ListColumns.Count Then ok = (lo.ListColumns(pos).Name = novaNome)
    Verificar ok, descricao
End Sub

Private Function AssinaturaCabecalho(ByVal lo As ListObject) As String
    Dim lc As ListColumn
    Dim s As String

    For Each lc In lo.ListColumns
        s = s & lc.Name & "|"
    Next lc
    AssinaturaCabecalho = s
End Function

Private Function NomeOuNada(ByVal nome As String) As Name
    Dim nm As Name

    On Error Resume Next
    Set nm = ThisWorkbook.Names(nome)
    On Error GoTo 0
    Set NomeOuNada = nm
End Function

' ==============================================================================
' Ambiente do Excel: tabelas, aba, estado
' ==============================================================================
Private Sub AfastarTabelasVerdadeiras()
    Dim ws As Worksheet
    Dim lo As ListObject
    Dim nomes As Collection
    Dim n As Variant

    Set nomes = New Collection
    For Each ws In ThisWorkbook.Worksheets
        If ws.Name <> m_Ws.Name Then
            For Each lo In ws.ListObjects
                If StrComp(lo.Name, TABELA_PRECIFICACAO, vbTextCompare) = 0 Then nomes.Add lo
            Next lo
        End If
    Next ws
    For Each n In nomes
        Set lo = n
        lo.Name = PREFIXO_TABELA & TABELA_PRECIFICACAO
        m_Renomeadas.Add TABELA_PRECIFICACAO
    Next n
End Sub

Private Sub CapturarEstado()
    m_SU = Application.ScreenUpdating
    m_EV = Application.EnableEvents
    m_Calc = Application.Calculation
    Set m_AbaAtiva = ActiveSheet
End Sub

Private Sub RestaurarTudo()
    Dim nome As Variant

    On Error Resume Next
    RemoverAbasDeTeste
    RestaurarNomesDeTabelas
    Application.Calculation = m_Calc
    Application.EnableEvents = m_EV
    Application.ScreenUpdating = m_SU
    If Not m_AbaAtiva Is Nothing Then m_AbaAtiva.Activate
    Err.Clear
    On Error GoTo 0
    If Not m_Renomeadas Is Nothing Then
        For Each nome In m_Renomeadas
            Verificar Not (AcharTabela(CStr(nome)) Is Nothing), "Tabela " & CStr(nome) & " do arquivo de volta ao nome original"
        Next nome
    End If
End Sub

Private Sub RemoverAbasDeTeste()
    Dim nomes As New Collection
    Dim ws As Worksheet
    Dim n As Variant
    Dim alertas As Boolean

    On Error Resume Next
    For Each ws In ThisWorkbook.Worksheets
        If Left$(ws.Name, Len(PREFIXO_ABA)) = PREFIXO_ABA Then nomes.Add ws.Name
    Next ws
    If nomes.Count > 0 Then
        alertas = Application.DisplayAlerts
        Application.DisplayAlerts = False
        For Each n In nomes
            ThisWorkbook.Worksheets(CStr(n)).Delete
        Next n
        Application.DisplayAlerts = alertas
    End If
    Err.Clear
End Sub

Private Sub RestaurarNomesDeTabelas()
    Dim ws As Worksheet
    Dim lo As ListObject
    Dim original As String

    On Error Resume Next
    For Each ws In ThisWorkbook.Worksheets
        For Each lo In ws.ListObjects
            If StrComp(Left$(lo.Name, Len(PREFIXO_TABELA)), PREFIXO_TABELA, vbTextCompare) = 0 Then
                original = Mid$(lo.Name, Len(PREFIXO_TABELA) + 1)
                If AcharTabela(original) Is Nothing Then lo.Name = original
            End If
        Next lo
    Next ws
    Err.Clear
End Sub

Private Sub LimparRestos()
    On Error Resume Next
    RemoverAbasDeTeste
    RestaurarNomesDeTabelas
    Err.Clear
End Sub

Private Function AcharTabela(ByVal nome As String) As ListObject
    Dim ws As Worksheet
    Dim lo As ListObject

    For Each ws In ThisWorkbook.Worksheets
        For Each lo In ws.ListObjects
            If StrComp(lo.Name, nome, vbTextCompare) = 0 Then
                Set AcharTabela = lo
                Exit Function
            End If
        Next lo
    Next ws
End Function

' Registra o tempo gasto desde a ultima marca ([TEMPO]); iniciar = True so reinicia o relogio.
Private Sub Marca(ByVal rotulo As String, Optional ByVal registrar As Boolean = False)
    TstLog " [TEMPO] " & rotulo & ": " & Format$(Decorrido(m_T0), "0.00") & " s"
    m_T0 = Timer
End Sub

Private Function Decorrido(ByVal t0 As Double) As Double
    Decorrido = Timer - t0
    If Decorrido < 0 Then Decorrido = Decorrido + 86400#
End Function
