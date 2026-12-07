Attribute VB_Name = "mod_Engine_Log"
' ==============================================================================
' Módulo: mod_Engine_Log                                            [spec-013]
' Camada: Serviço Puro (base via ADO e arquivo pendente; pronto para DLL)
' Finalidade: Log central de execuções (RF-13, Output Contract 02):
'   - Log_Registrar grava uma linha na aba Execucoes de Cerulean_DB_Log.xlsx;
'     se a base estiver indisponível, acrescenta a linha (JSON) ao arquivo
'     local log_pendente.jsonl. Nunca propaga erro.
'   - Log_ReenviarPendentes reenvia o arquivo pendente, sem duplicar
'     (chave correlation_id), e o apaga quando tudo foi gravado.
'   - Log_CriarBase cria a base vazia (usado por Setup_CriarBaseLog).
' Desvio rápido (Critério 13): depois da primeira falha de uma base na
'   sessão, Log_Registrar vai direto ao arquivo local até que
'   Log_ReenviarPendentes consiga gravar nessa base.
' Regra DLL: nenhum objeto do Excel e nenhuma MsgBox. Caminhos chegam do
'   adapter (Config_ResolveDatabaseFile / Config_ArquivoLogPendente).
' Dependências: mod_AdoExcel, mod_Dto_Envelope, mod_DataUtils.
' Arquivo pendente: uma linha JSON por execução. O VBA-JSON escreve tudo fora
'   do ASCII como \uXXXX, então o arquivo é ASCII puro (compatível com UTF-8).
' ==============================================================================

Option Explicit

Public Const LOG_ABA As String = "Execucoes"

Private Const LOG_COLUNAS As String = "correlation_id|momento|usuario|maquina|engine_versao|acao|contrato|" & _
                                      "versao_contrato|alvo|modo|versao_dll|status|error_code|error_message|" & _
                                      "etapa|duracao_ms"
Private Const LOG_TAMANHO_MAXIMO As Long = 255     ' colunas TEXT do provedor ACE/Excel

' Bases que falharam nesta sessão (caminho -> True)
Private m_BasesIndisponiveis As Object

' ==============================================================================
' Função: Log_Registrar
' Parâmetros:
'   - caminhoBase: caminho completo de Cerulean_DB_Log.xlsx
'   - caminhoPendente: caminho completo de log_pendente.jsonl
'   - linha: Dictionary coluna -> valor (colunas do Output Contract 02;
'            ausentes são gravadas vazias; tudo vira texto)
' Retorno: True = gravou na base; False = foi para o arquivo pendente (ou,
'          em último caso, não foi gravada). Nunca levanta erro.
' ==============================================================================
Public Function Log_Registrar(ByVal caminhoBase As String, ByVal caminhoPendente As String, _
                              ByVal linha As Object) As Boolean
    Dim conn As Object

    On Error GoTo FalhaBase

    If BaseIndisponivel(caminhoBase) Then GoTo Pendente
    If Not Util_ArquivoExiste(caminhoBase) Then
        MarcarBase caminhoBase, True
        GoTo Pendente
    End If

    Set conn = Ado_AbrirConexaoExcelEscrita(caminhoBase)
    InserirSeNovo conn, linha
    Ado_FecharConexao conn
    Log_Registrar = True
    Exit Function

FalhaBase:
    Debug.Print "[mod_Engine_Log] base de log indispon" & ChrW(237) & "vel (" & Err.Number & "): " & Err.Description
    Ado_FecharConexao conn
    MarcarBase caminhoBase, True
    Resume Pendente

Pendente:
    On Error GoTo FalhaPendente
    AcrescentarLinha caminhoPendente, Dto_Serializar(LinhaNormalizada(linha))
    Exit Function

FalhaPendente:
    Debug.Print "[mod_Engine_Log] linha de log perdida (" & Err.Number & "): " & Err.Description
    Log_Registrar = False
End Function

' ==============================================================================
' Função: Log_ReenviarPendentes
' Finalidade: reenviar, em silêncio, as linhas de log_pendente.jsonl. Linhas
'             cujo correlation_id já está na base não são gravadas de novo.
'             Linhas que não são JSON válido são descartadas (Debug.Print).
' Retorno: quantidade de linhas incluídas na base nesta chamada. O arquivo
'          só é apagado quando todas as linhas foram processadas; numa falha
'          ele fica intacto (o próximo reenvio não duplica).
'          Nunca levanta erro.
' ==============================================================================
Public Function Log_ReenviarPendentes(ByVal caminhoBase As String, ByVal caminhoPendente As String) As Long
    Dim conn As Object
    Dim linhas As Collection
    Dim texto As Variant
    Dim reg As Object
    Dim enviados As Long

    On Error GoTo Falha

    If Not ArquivoComConteudo(caminhoPendente) Then Exit Function
    If Not Util_ArquivoExiste(caminhoBase) Then
        MarcarBase caminhoBase, True
        Exit Function
    End If

    Set linhas = LerLinhas(caminhoPendente)
    Set conn = Ado_AbrirConexaoExcelEscrita(caminhoBase)
    For Each texto In linhas
        Set reg = Nothing
        On Error Resume Next
        Set reg = Dto_Desserializar(CStr(texto))
        If Err.Number <> 0 Then Debug.Print "[mod_Engine_Log] linha pendente descartada (JSON inv" & ChrW(225) & "lido): " & Left$(CStr(texto), 120)
        Err.Clear
        On Error GoTo Falha
        If Not reg Is Nothing Then
            If TypeName(reg) = "Dictionary" Then
                If InserirSeNovo(conn, reg) Then enviados = enviados + 1
            End If
        End If
    Next texto
    Ado_FecharConexao conn

    Kill caminhoPendente
    MarcarBase caminhoBase, False
    Log_ReenviarPendentes = enviados
    Exit Function

Falha:
    Debug.Print "[mod_Engine_Log] reenvio do log pendente adiado (" & Err.Number & "): " & Err.Description
    Ado_FecharConexao conn
    MarcarBase caminhoBase, True
    Log_ReenviarPendentes = enviados
End Function

' ==============================================================================
' Procedimento: Log_CriarBase
' Finalidade: criar o arquivo da base com a aba Execucoes e as 16 colunas do
'             Output Contract 02, todas TEXT. Não sobrescreve: se o arquivo
'             existir, levanta erro (o chamador decide).
' Erro: 58 (arquivo já existe) ou erros do provedor ADO.
' ==============================================================================
Public Sub Log_CriarBase(ByVal caminhoBase As String)
    Dim conn As Object
    Dim colunas() As String
    Dim sql As String
    Dim i As Long
    Dim errNum As Long, errDesc As String

    If Util_ArquivoExiste(caminhoBase) Then
        Err.Raise 58, "mod_Engine_Log", "A base de log j" & ChrW(225) & " existe: " & caminhoBase
    End If

    colunas = Split(LOG_COLUNAS, "|")
    For i = 0 To UBound(colunas)
        If i > 0 Then sql = sql & ", "
        sql = sql & Ado_Campo(colunas(i)) & " TEXT"
    Next i
    sql = "CREATE TABLE [" & LOG_ABA & "] (" & sql & ")"

    On Error GoTo Falha
    Set conn = Ado_AbrirConexaoExcelEscrita(caminhoBase)
    Ado_Executar conn, sql
    Ado_FecharConexao conn
    Exit Sub

Falha:
    errNum = Err.Number: errDesc = Err.Description
    Ado_FecharConexao conn
    On Error GoTo 0
    Err.Raise errNum, "mod_Engine_Log", errDesc
End Sub

' ------------------------------------------------------------------------------
' Auxiliares privados
' ------------------------------------------------------------------------------

' Inclui a linha se o correlation_id ainda não estiver na base.
' Retorno: True = incluída; False = já existia.
Private Function InserirSeNovo(ByVal conn As Object, ByVal linha As Object) As Boolean
    Dim colunas() As String
    Dim valores() As Variant
    Dim campos As String
    Dim i As Long
    Dim existentes As Collection
    Dim normalizada As Object

    Set normalizada = LinhaNormalizada(linha)
    colunas = Split(LOG_COLUNAS, "|")

    Set existentes = Ado_ConsultarRegistros(conn, _
                     "SELECT COUNT(*) AS [n] FROM " & Ado_Aba(LOG_ABA) & " WHERE " & Ado_Campo(colunas(0)) & " = ?", _
                     Array(normalizada(colunas(0))))
    If existentes.Count > 0 Then
        If Util_NumeroDaBase(Util_Campo(existentes(1), "n")) > 0 Then Exit Function
    End If

    ReDim valores(0 To UBound(colunas))
    For i = 0 To UBound(colunas)
        If i > 0 Then campos = campos & ","
        campos = campos & Ado_Campo(colunas(i))
        valores(i) = normalizada(colunas(i))
    Next i

    Ado_Executar conn, "INSERT INTO " & Ado_Aba(LOG_ABA) & " (" & campos & ") VALUES (" & _
                       Ado_Marcadores(UBound(colunas) + 1) & ")", valores
    InserirSeNovo = True
End Function

' Dicionário com exatamente as 16 colunas, em texto aparado e limitado a 255
Private Function LinhaNormalizada(ByVal linha As Object) As Object
    Dim resultado As Object
    Dim colunas() As String
    Dim i As Long
    Dim valor As String

    Set resultado = CreateObject("Scripting.Dictionary")
    colunas = Split(LOG_COLUNAS, "|")
    For i = 0 To UBound(colunas)
        valor = vbNullString
        If Not linha Is Nothing Then
            If linha.Exists(colunas(i)) Then valor = Util_Texto(linha(colunas(i)))
        End If
        If Len(valor) > LOG_TAMANHO_MAXIMO Then valor = Left$(valor, LOG_TAMANHO_MAXIMO)
        resultado(colunas(i)) = valor
    Next i
    Set LinhaNormalizada = resultado
End Function

Private Function BaseIndisponivel(ByVal caminhoBase As String) As Boolean
    If m_BasesIndisponiveis Is Nothing Then Exit Function
    BaseIndisponivel = m_BasesIndisponiveis.Exists(caminhoBase)
End Function

Private Sub MarcarBase(ByVal caminhoBase As String, ByVal indisponivel As Boolean)
    If m_BasesIndisponiveis Is Nothing Then
        Set m_BasesIndisponiveis = CreateObject("Scripting.Dictionary")
        m_BasesIndisponiveis.CompareMode = vbTextCompare
    End If
    If indisponivel Then
        m_BasesIndisponiveis(caminhoBase) = True
    ElseIf m_BasesIndisponiveis.Exists(caminhoBase) Then
        m_BasesIndisponiveis.Remove caminhoBase
    End If
End Sub

Private Function ArquivoComConteudo(ByVal caminho As String) As Boolean
    If Not Util_ArquivoExiste(caminho) Then Exit Function
    On Error Resume Next
    ArquivoComConteudo = (FileLen(caminho) > 0)
    On Error GoTo 0
End Function

Private Sub AcrescentarLinha(ByVal caminho As String, ByVal texto As String)
    Dim f As Integer
    Dim errNum As Long, errDesc As String

    GarantirPastaDoArquivo caminho
    f = FreeFile
    On Error GoTo Falha
    Open caminho For Append Access Write As #f
    Print #f, texto
    Close #f
    Exit Sub

Falha:
    errNum = Err.Number: errDesc = Err.Description
    Close #f
    On Error GoTo 0
    Err.Raise errNum, "mod_Engine_Log", errDesc
End Sub

Private Function LerLinhas(ByVal caminho As String) As Collection
    Dim linhas As New Collection
    Dim f As Integer
    Dim texto As String
    Dim errNum As Long, errDesc As String

    f = FreeFile
    On Error GoTo Falha
    Open caminho For Input Access Read As #f
    Do While Not EOF(f)
        Line Input #f, texto
        If Len(Trim$(texto)) > 0 Then linhas.Add texto
    Loop
    Close #f
    Set LerLinhas = linhas
    Exit Function

Falha:
    errNum = Err.Number: errDesc = Err.Description
    Close #f
    On Error GoTo 0
    Err.Raise errNum, "mod_Engine_Log", errDesc
End Function

' Cria a pasta do arquivo (e as intermediárias) se não existir
Private Sub GarantirPastaDoArquivo(ByVal caminhoArquivo As String)
    Dim pasta As String
    Dim p As Long

    p = InStrRev(caminhoArquivo, "\")
    If p = 0 Then p = InStrRev(caminhoArquivo, "/")
    If p <= 1 Then Exit Sub
    pasta = Left$(caminhoArquivo, p - 1)
    If PastaExiste(pasta) Then Exit Sub
    GarantirPastaDoArquivo pasta
    MkDir pasta
End Sub

Private Function PastaExiste(ByVal pasta As String) As Boolean
    If Len(pasta) = 0 Then Exit Function
    If Right$(pasta, 1) = ":" Then
        PastaExiste = True                   ' raiz de unidade ("C:")
        Exit Function
    End If
    On Error Resume Next
    PastaExiste = ((GetAttr(pasta) And vbDirectory) = vbDirectory)
    If Err.Number <> 0 Then PastaExiste = False
    On Error GoTo 0
End Function
