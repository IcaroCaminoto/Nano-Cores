Attribute VB_Name = "mod_Engine_SetupInfra"
' ==============================================================================
' Módulo: mod_Engine_SetupInfra                                     [spec-013]
' Camada: Implantação (Adapter: Excel e sistema de arquivos)
' Finalidade: rotinas de implantação da infraestrutura do Engine (Module 8).
'   Implementadas nesta entrega (Steps 3 e 5):
'     - Setup_CriarAbaContratosDto : aba oculta sys_dto + TabelaContratosDto
'     - Setup_PublicarCatalogoDto  : bin\dto_catalogo.json + CatalogoDto no
'                                    manifesto (RF-06)
'     - Setup_CriarBaseLog         : Cerulean_DB_Log.xlsx, aba Execucoes
'   Pendentes (Steps 4 e 6): Setup_PublicarDll e Setup_PublicarModelo.
' JSON em disco: sempre UTF-8 sem BOM, gravado num .tmp e renomeado no fim.
' Dependências: mod_Dto_Catalogo, mod_Dto_Envelope, mod_Engine_Log,
'   mod_Engine_Despachante (Engine_RecarregarCatalogo, Engine_Versao),
'   mod_Config, mod_AppExecution, mod_DataUtils.
' Encoding: textos acentuados via ChrW (skill encoding-rules).
' ==============================================================================

Option Explicit

Public Const ABA_CONTRATOS_DTO As String = "sys_dto"
Public Const TABELA_CONTRATOS_DTO As String = "TabelaContratosDto"

Private Const ARQUIVO_CATALOGO_DTO As String = "dto_catalogo.json"
Private Const ARQUIVO_MANIFESTO As String = "manifest.json"
Private Const QTD_COLUNAS_DTO As Long = 7

Private Const AD_TYPE_BINARY As Long = 1
Private Const AD_TYPE_TEXT As Long = 2
Private Const AD_SAVE_CREATE_OVERWRITE As Long = 2

Private Const TITULO As String = "Nano Cores Engine"

' ==============================================================================
' Procedimento: Setup_CriarAbaContratosDto (RF-03, Input Contract 01)
' Finalidade: criar a aba oculta sys_dto com o ListObject TabelaContratosDto
'             (Contrato, Versao, Direcao, Campo, Tipo, Obrigatorio, Descricao)
'             e os contratos já definidos pela spec-012. Não altera uma tabela
'             existente.
' ==============================================================================
Public Sub Setup_CriarAbaContratosDto()
    Dim criada As Boolean
    Dim errNum As Long, errDesc As String

    On Error GoTo Falha
    FreezeAppState True, "Preparando a aba " & ABA_CONTRATOS_DTO & "..."
    criada = GarantirTabelaContratosDto()
    RestoreAppState
    Engine_RecarregarCatalogo

    If criada Then
        Debug.Print "[Setup_CriarAbaContratosDto] " & ABA_CONTRATOS_DTO & "!" & TABELA_CONTRATOS_DTO & " criada."
    Else
        Debug.Print "[Setup_CriarAbaContratosDto] " & TABELA_CONTRATOS_DTO & " j" & ChrW(225) & " existia; nada foi alterado."
    End If
    Exit Sub

Falha:
    errNum = Err.Number: errDesc = Err.Description
    RestoreAppState
    MsgBox "N" & ChrW(227) & "o foi poss" & ChrW(237) & "vel criar a aba " & ABA_CONTRATOS_DTO & ":" & vbCrLf & _
           errDesc & " (" & errNum & ")", vbCritical, TITULO
End Sub

' ==============================================================================
' Função: Setup_LerTabelaContratosDto
' Finalidade: matriz (DataBodyRange.Value2) de TabelaContratosDto para as
'             funções puras de mod_Dto_Catalogo. Cria a aba se faltar
'             (auto-provisionamento). Empty se a tabela estiver vazia.
' ==============================================================================
Public Function Setup_LerTabelaContratosDto() As Variant
    Dim lo As ListObject

    GarantirTabelaContratosDto
    Set lo = ThisWorkbook.Worksheets(ABA_CONTRATOS_DTO).ListObjects(TABELA_CONTRATOS_DTO)
    If lo.DataBodyRange Is Nothing Then
        Setup_LerTabelaContratosDto = Empty
    Else
        Setup_LerTabelaContratosDto = lo.DataBodyRange.Value2      ' >= 7 colunas: sempre 2D
    End If
End Function

' ==============================================================================
' Procedimento: Setup_PublicarCatalogoDto (RF-06, Output Contract 01)
' Finalidade: exportar TabelaContratosDto para Config_PastaBin()\dto_catalogo.json
'             (agrupado por contrato e versão) e registrar a versão do
'             catálogo (AAAA.MM.n) no manifesto, subindo ManifestoVersao.
'             Manifesto ausente: é criado com Dlls e Modelos vazios.
'             Manifesto alterado por outro usuário durante a publicação: 1310.
' ==============================================================================
Public Sub Setup_PublicarCatalogoDto()
    Dim catalogo As Object
    Dim manifesto As Object
    Dim pastaBin As String
    Dim caminhoManifesto As String
    Dim caminhoCatalogo As String
    Dim versaoLida As Long
    Dim versaoCatalogo As String
    Dim errNum As Long, errDesc As String

    On Error GoTo Falha
    FreezeAppState True, "Publicando o cat" & ChrW(225) & "logo de contratos..."

    Set catalogo = Dto_CarregarCatalogo(Setup_LerTabelaContratosDto())
    If catalogo.Count = 0 Then
        Err.Raise vbObjectError + ERR_CATALOGO_INVALIDO, "Setup_PublicarCatalogoDto", _
                  "A tabela " & TABELA_CONTRATOS_DTO & " est" & ChrW(225) & " vazia."
    End If

    pastaBin = Config_PastaBin()
    If Not PastaExiste(pastaBin) Then
        Err.Raise vbObjectError + ERR_MANIFESTO_INDISPONIVEL, "Setup_PublicarCatalogoDto", _
                  "Pasta bin n" & ChrW(227) & "o encontrada: " & pastaBin & _
                  ". Verifique a conex" & ChrW(227) & "o com a rede."
    End If
    caminhoManifesto = pastaBin & "\" & ARQUIVO_MANIFESTO
    caminhoCatalogo = pastaBin & "\" & ARQUIVO_CATALOGO_DTO

    Set manifesto = LerManifestoOuNovo(caminhoManifesto, versaoLida)
    versaoCatalogo = ProximaVersaoCatalogo(TextoDe(manifesto, "CatalogoDto"), Date)

    GravarTextoUtf8Atomico caminhoCatalogo, Dto_CatalogoParaJson(catalogo, versaoCatalogo)

    manifesto("CatalogoDto") = versaoCatalogo
    manifesto("ManifestoVersao") = versaoLida + 1
    If VersaoGravadaDoManifesto(caminhoManifesto) <> versaoLida Then
        Err.Raise vbObjectError + ERR_MANIFESTO_CONCORRENTE, "Setup_PublicarCatalogoDto", _
                  "O manifesto foi alterado por outra publica" & ChrW(231) & ChrW(227) & "o. Repita Setup_PublicarCatalogoDto."
    End If
    GravarTextoUtf8Atomico caminhoManifesto, Dto_Serializar(manifesto)

    RestoreAppState
    Engine_RecarregarCatalogo
    MsgBox "Cat" & ChrW(225) & "logo de contratos publicado." & vbCrLf & _
           "Vers" & ChrW(227) & "o: " & versaoCatalogo & " (" & catalogo.Count & " contratos)" & vbCrLf & _
           caminhoCatalogo, vbInformation, TITULO
    Exit Sub

Falha:
    errNum = Err.Number: errDesc = Err.Description
    RestoreAppState
    MsgBox "N" & ChrW(227) & "o foi poss" & ChrW(237) & "vel publicar o cat" & ChrW(225) & "logo de contratos:" & vbCrLf & _
           errDesc & " (" & Dto_CodigoErro(errNum) & ")", vbCritical, TITULO
End Sub

' ==============================================================================
' Procedimento: Setup_CriarBaseLog (Output Contract 02)
' Finalidade: criar Cerulean_DB_Log.xlsx (aba Execucoes, 16 colunas TEXT) no
'             caminho de Config_ResolveDatabaseFile(DB_FILE_LOG), quando ele
'             ainda não existir. Nunca sobrescreve uma base existente.
' ==============================================================================
Public Sub Setup_CriarBaseLog()
    Dim caminho As String
    Dim pasta As String
    Dim errNum As Long, errDesc As String

    On Error GoTo Falha
    caminho = Config_ResolveDatabaseFile(DB_FILE_LOG)
    If Util_ArquivoExiste(caminho) Then
        MsgBox "A base de log j" & ChrW(225) & " existe:" & vbCrLf & caminho, vbInformation, TITULO
        Exit Sub
    End If

    pasta = Left$(caminho, InStrRev(caminho, Application.PathSeparator) - 1)
    If Not PastaExiste(pasta) Then
        Err.Raise 76, "Setup_CriarBaseLog", "Pasta da base n" & ChrW(227) & "o encontrada: " & pasta & _
                      ". Verifique a conex" & ChrW(227) & "o com a rede."
    End If

    FreezeAppState True, "Criando a base de log..."
    Log_CriarBase caminho
    RestoreAppState
    MsgBox "Base de log criada:" & vbCrLf & caminho, vbInformation, TITULO
    Exit Sub

Falha:
    errNum = Err.Number: errDesc = Err.Description
    RestoreAppState
    MsgBox "N" & ChrW(227) & "o foi poss" & ChrW(237) & "vel criar a base de log:" & vbCrLf & _
           errDesc & " (" & errNum & ")", vbCritical, TITULO
End Sub

' ------------------------------------------------------------------------------
' Auxiliares privados
' ------------------------------------------------------------------------------

' Cria sys_dto e TabelaContratosDto se faltarem. True = criou a tabela.
Private Function GarantirTabelaContratosDto() As Boolean
    Dim ws As Worksheet
    Dim lo As ListObject
    Dim anterior As Object
    Dim dados As Variant
    Dim alvo As Range

    Set ws = PlanilhaOuNada(ABA_CONTRATOS_DTO)
    If Not ws Is Nothing Then Set lo = TabelaOuNada(ws, TABELA_CONTRATOS_DTO)
    If Not lo Is Nothing Then Exit Function

    On Error Resume Next
    Set anterior = ActiveSheet
    On Error GoTo 0

    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
        ws.Name = ABA_CONTRATOS_DTO
    End If

    dados = MatrizInicialContratos()
    Set alvo = ws.Range("A1").Resize(UBound(dados, 1), QTD_COLUNAS_DTO)
    alvo.Columns(2).NumberFormat = "@"                     ' Versao como texto ("1.0")
    alvo.Value2 = dados
    Set lo = ws.ListObjects.Add(xlSrcRange, alvo, , xlYes)
    lo.Name = TABELA_CONTRATOS_DTO
    lo.ListColumns(2).DataBodyRange.NumberFormat = "@"
    ws.Columns("A:G").AutoFit
    ws.Visible = xlSheetHidden

    If Not anterior Is Nothing Then
        On Error Resume Next
        anterior.Activate
        On Error GoTo 0
    End If
    GarantirTabelaContratosDto = True
End Function

' Cabeçalho + contratos da spec-012 (Integration Contract 02): sem
' parâmetros obrigatórios; PayloadResponse = Caminho, Numero, Tipo.
Private Function MatrizInicialContratos() As Variant
    Dim contratos As Variant
    Dim m() As Variant
    Dim i As Long, r As Long

    contratos = Array("precos.criar_demonstrativo", "precos.herdar_demonstrativo", "precos.criar_orcamento")
    ReDim m(1 To 1 + 3 * (UBound(contratos) + 1), 1 To QTD_COLUNAS_DTO)

    m(1, 1) = "Contrato": m(1, 2) = "Versao": m(1, 3) = "Direcao": m(1, 4) = "Campo"
    m(1, 5) = "Tipo": m(1, 6) = "Obrigatorio": m(1, 7) = "Descricao"

    r = 1
    For i = LBound(contratos) To UBound(contratos)
        r = r + 1: LinhaContrato m, r, contratos(i), "Caminho", "Caminho completo do arquivo criado"
        r = r + 1: LinhaContrato m, r, contratos(i), "Numero", _
                   "N" & ChrW(250) & "mero da tabela ou do or" & ChrW(231) & "amento, como texto"
        r = r + 1: LinhaContrato m, r, contratos(i), "Tipo", "NOVA, HERANCA ou ORCAMENTO"
    Next i
    MatrizInicialContratos = m
End Function

Private Sub LinhaContrato(ByRef m() As Variant, ByVal r As Long, ByVal contrato As String, _
                          ByVal campo As String, ByVal descricao As String)
    m(r, 1) = contrato
    m(r, 2) = "1.0"
    m(r, 3) = DIRECAO_PAYLOAD
    m(r, 4) = campo
    m(r, 5) = "string"
    m(r, 6) = True
    m(r, 7) = descricao
End Sub

Private Function PlanilhaOuNada(ByVal nome As String) As Worksheet
    On Error Resume Next
    Set PlanilhaOuNada = ThisWorkbook.Worksheets(nome)
    On Error GoTo 0
End Function

Private Function TabelaOuNada(ByVal ws As Worksheet, ByVal nome As String) As ListObject
    On Error Resume Next
    Set TabelaOuNada = ws.ListObjects(nome)
    On Error GoTo 0
End Function

' Manifesto existente (Dictionary) ou um novo, vazio. versaoLida recebe
' ManifestoVersao (0 para manifesto novo). Manifesto inválido: 1309, sem
' sobrescrever o arquivo.
Private Function LerManifestoOuNovo(ByVal caminho As String, ByRef versaoLida As Long) As Object
    Dim manifesto As Object
    Dim errDesc As String

    If Not Util_ArquivoExiste(caminho) Then
        Set manifesto = CreateObject("Scripting.Dictionary")
        manifesto("ManifestoVersao") = 0&
        manifesto("EngineMinimo") = Engine_Versao()
        manifesto("CatalogoDto") = vbNullString
        Set manifesto("Dlls") = New Collection
        Set manifesto("Modelos") = New Collection
        versaoLida = 0
        Set LerManifestoOuNovo = manifesto
        Exit Function
    End If

    On Error GoTo Falha
    Set manifesto = Dto_Desserializar(LerTextoUtf8(caminho))
    If TypeName(manifesto) <> "Dictionary" Then Err.Raise vbObjectError + ERR_MANIFESTO_INDISPONIVEL, , "o JSON n" & ChrW(227) & "o " & ChrW(233) & " um objeto"
    versaoLida = CLng(Val(TextoDe(manifesto, "ManifestoVersao")))
    Set LerManifestoOuNovo = manifesto
    Exit Function

Falha:
    errDesc = Err.Description
    On Error GoTo 0
    Err.Raise vbObjectError + ERR_MANIFESTO_INDISPONIVEL, "Setup_PublicarCatalogoDto", _
              "Manifesto de DLLs indispon" & ChrW(237) & "vel ou inv" & ChrW(225) & "lido (" & caminho & "): " & errDesc
End Function

' ManifestoVersao gravado agora em disco (0 se o arquivo não existir)
Private Function VersaoGravadaDoManifesto(ByVal caminho As String) As Long
    Dim versao As Long
    LerManifestoOuNovo caminho, versao
    VersaoGravadaDoManifesto = versao
End Function

' AAAA.MM.n: n + 1 se a versão atual for do mesmo mês; senão AAAA.MM.1
Private Function ProximaVersaoCatalogo(ByVal atual As String, ByVal hoje As Date) As String
    Dim prefixo As String
    Dim n As Long

    prefixo = Format$(Year(hoje), "0000") & "." & Format$(Month(hoje), "00") & "."
    If Left$(atual, Len(prefixo)) = prefixo Then n = CLng(Val(Mid$(atual, Len(prefixo) + 1)))
    ProximaVersaoCatalogo = prefixo & CStr(n + 1)
End Function

Private Function TextoDe(ByVal d As Object, ByVal chave As String) As String
    If Not d.Exists(chave) Then Exit Function
    If IsObject(d(chave)) Then Exit Function
    TextoDe = Util_Texto(d(chave))
End Function

Private Function LerTextoUtf8(ByVal caminho As String) As String
    Dim st As Object

    Set st = CreateObject("ADODB.Stream")
    st.Type = AD_TYPE_TEXT
    st.Charset = "utf-8"
    st.Open
    st.LoadFromFile caminho
    LerTextoUtf8 = st.ReadText
    st.Close
End Function

' Grava UTF-8 sem BOM num .tmp e troca pelo destino (o destino antigo vira
' .bak até a troca terminar; numa falha ele é restaurado).
Private Sub GravarTextoUtf8Atomico(ByVal caminho As String, ByVal texto As String)
    Dim tmp As String
    Dim bak As String
    Dim st As Object
    Dim bin As Object
    Dim temAntigo As Boolean
    Dim errNum As Long, errDesc As String

    tmp = caminho & ".tmp"
    bak = caminho & ".bak"

    On Error GoTo Falha
    Set st = CreateObject("ADODB.Stream")
    st.Type = AD_TYPE_TEXT
    st.Charset = "utf-8"
    st.Open
    st.WriteText texto
    st.Position = 0
    st.Type = AD_TYPE_BINARY
    st.Position = 3                                        ' pula o BOM EF BB BF
    Set bin = CreateObject("ADODB.Stream")
    bin.Type = AD_TYPE_BINARY
    bin.Open
    st.CopyTo bin
    bin.SaveToFile tmp, AD_SAVE_CREATE_OVERWRITE
    bin.Close
    st.Close

    If Util_ArquivoExiste(bak) Then Kill bak
    temAntigo = Util_ArquivoExiste(caminho)
    If temAntigo Then Name caminho As bak
    Name tmp As caminho
    If temAntigo Then
        On Error Resume Next                               ' a troca já terminou; .bak residual não é falha
        Kill bak
        On Error GoTo 0
    End If
    Exit Sub

Falha:
    errNum = Err.Number: errDesc = Err.Description
    On Error Resume Next
    If Not bin Is Nothing Then bin.Close
    If Not st Is Nothing Then st.Close
    If temAntigo And Not Util_ArquivoExiste(caminho) And Util_ArquivoExiste(bak) Then Name bak As caminho
    If Util_ArquivoExiste(tmp) Then Kill tmp
    On Error GoTo 0
    Err.Raise errNum, "mod_Engine_SetupInfra", errDesc & " (" & caminho & ")"
End Sub

Private Function PastaExiste(ByVal pasta As String) As Boolean
    If Len(pasta) = 0 Then Exit Function
    On Error Resume Next
    PastaExiste = ((GetAttr(pasta) And vbDirectory) = vbDirectory)
    If Err.Number <> 0 Then PastaExiste = False
    On Error GoTo 0
End Function
