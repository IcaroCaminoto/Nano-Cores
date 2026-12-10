Attribute VB_Name = "mod_PriceTable_CatalogRepo"
' ==============================================================================
' Módulo: mod_PriceTable_CatalogRepo
' Camada: Serviço Puro (pronto para DLL)                [spec-011, Module 2]
' Nome: a spec o chama de mod_PriceTable_CatalogRepository (32 caracteres); o
'       VBA aceita no máximo 31, por isso CatalogRepo.
' Finalidade: SQL do catálogo central de precificações salvas
'             (Cerulean_DB_TabelasPrecos.xlsx, aba Precificacoes_Salvas):
'   - Catalogo_ConsultarPorPasta  : registros de uma pasta .csv (Input Contract 03)
'   - Catalogo_Existe             : duplicidade por caminho_csv
'   - Catalogo_Inserir            : uma linha (Output Contract 02), se ausente
'   - Catalogo_RegistrarPendentes : inclui os .csv da pasta que faltam (RF-08)
'   - Catalogo_CriarBase          : cria a aba com as 21 colunas (provisionamento)
' Regras:
'   - Todas as colunas são texto. Números e datas vão no formato invariante
'     (PriceTable_TextoInvariante): "5.15", "2026-11-25 14:32:07".
'   - Valores sempre por parâmetro "?" (nunca concatenados no SQL).
'   - pasta_csv é gravada e consultada sem separador no fim, para "X\.csv" e
'     "X\.csv\" apontarem para os mesmos registros.
'   - Nenhuma rotina de registro cria a base: com o arquivo ausente, o erro é
'     ERR_ADO_ARQUIVO_AUSENTE. Só Catalogo_CriarBase cria o arquivo.
'   - Toda conexão aberta aqui é fechada em todos os caminhos de saída.
' Regra DLL: nenhum objeto do Excel e nenhuma MsgBox. Recebe o caminho da base
'            por parâmetro e propaga erros por Err.Raise.
' Dependências: mod_AdoExcel, mod_DataUtils (Util_Texto, Util_ArquivoExiste) e
'               mod_PriceTable_CsvService (metadados, nomes e texto invariante).
' Conformidade: encoding-rules (strings funcionais 100% ASCII, acentos via ChrW).
' ==============================================================================

Option Explicit

Public Const CAT_ABA As String = "Precificacoes_Salvas"

Private Const FONTE As String = "mod_PriceTable_CatalogRepo"
Private Const ERR_ARGUMENTO As Long = 5        ' Invalid procedure call (defesa)

' ==============================================================================
' Função: Catalogo_Colunas
' Finalidade: As 21 colunas do catálogo, na ordem do Output Contract 02.
' ==============================================================================
Public Function Catalogo_Colunas() As Variant
    Catalogo_Colunas = Array("id_precificacao", "nome_tabela", "numero_tabela", "salvo_em", "usuario", _
                             "demonstrativo", "pasta_demonstrativo", "pasta_csv", "arquivo_csv", "caminho_csv", _
                             "uf_destino", "pacote_custos", "qtd_produtos", "checksum_preco_final_caixa", "versao_layout", _
                             "uf_tabela", "estado_tabela", "revisao", "tipo_frete", "regime", "cotacao_dolar")
End Function

' ==============================================================================
' Função: Catalogo_ConsultarPorPasta (Input Contract 03)
' Finalidade: Registros do catálogo de uma pasta .csv, numa conexão somente
'             leitura.
' Retorno: Scripting.Dictionary (vbTextCompare) com chave caminho_csv e valor
'          Array(nome, numero, salvoEm As Date, revisao). Registro com
'          salvo_em ilegível usa a data e hora do nome do arquivo; se nem ela
'          for válida, o registro é descartado (não há como ordená-lo).
' Erros: ERR_ADO_ARQUIVO_AUSENTE (base ausente) e erros do ADO, propagados.
' ==============================================================================
Public Function Catalogo_ConsultarPorPasta(ByVal caminhoBase As String, ByVal pastaCsv As String) As Object
    Dim conn As Object
    Dim regs As Collection
    Dim reg As Variant
    Dim dict As Object
    Dim caminho As String
    Dim momento As Date
    Dim errNum As Long, errDesc As String

    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare

    On Error GoTo Falha
    Set conn = Ado_AbrirConexaoExcel(caminhoBase)
    Set regs = Ado_ConsultarRegistros(conn, _
        "SELECT [caminho_csv], [nome_tabela], [numero_tabela], [salvo_em], [revisao] FROM " & _
        Ado_Aba(CAT_ABA) & " WHERE [pasta_csv] = ?", Array(PastaSemSeparador(pastaCsv)))
    Ado_FecharConexao conn
    On Error GoTo 0

    For Each reg In regs
        caminho = Util_Texto(reg("caminho_csv"))
        If Len(caminho) > 0 Then
            If Not dict.Exists(caminho) Then
                If MomentoDoRegistro(Util_Texto(reg("salvo_em")), caminho, momento) Then
                    dict.Add caminho, Array(Util_Texto(reg("nome_tabela")), Util_Texto(reg("numero_tabela")), _
                                            momento, Util_Texto(reg("revisao")))
                End If
            End If
        End If
    Next reg

    Set Catalogo_ConsultarPorPasta = dict
    Exit Function

Falha:
    errNum = Err.Number: errDesc = Err.Description
    Ado_FecharConexao conn
    On Error GoTo 0
    Err.Raise errNum, FONTE, errDesc
End Function

' ==============================================================================
' Função: Catalogo_Existe
' Finalidade: Verificar se caminho_csv já está no catálogo.
' Parâmetros: conn aberta por Ado_AbrirConexaoExcelEscrita (ou de leitura).
' ==============================================================================
Public Function Catalogo_Existe(ByVal conn As Object, ByVal caminhoCsv As String) As Boolean
    Dim regs As Collection
    Dim reg As Object
    Dim n As Variant

    Set regs = Ado_ConsultarRegistros(conn, _
        "SELECT COUNT(*) AS [n] FROM " & Ado_Aba(CAT_ABA) & " WHERE [caminho_csv] = ?", Array(Trim$(caminhoCsv)))
    If regs.Count = 0 Then Exit Function
    Set reg = regs(1)
    n = reg("n")
    If IsNumeric(n) Then Catalogo_Existe = (CDbl(n) > 0)
End Function

' ==============================================================================
' Sub: Catalogo_Inserir (Output Contract 02)
' Finalidade: Incluir uma precificação no catálogo. Se caminho_csv já existir,
'             nada é incluído (a chave é única).
' Parâmetros:
'   - conn: aberta por Ado_AbrirConexaoExcelEscrita
'   - meta: metadados do .csv (PriceTable_LerMetadados, ou os do adapter com
'           #registros e #checksum_preco_final_caixa já preenchidos)
'   - pastaDemonstrativo, pastaCsv, caminhoCsv: caminhos completos
' Erros: 5 se faltarem caminho, nome ou número; erros do ADO, propagados.
' ==============================================================================
Public Sub Catalogo_Inserir(ByVal conn As Object, ByVal meta As Object, ByVal pastaDemonstrativo As String, _
                            ByVal pastaCsv As String, ByVal caminhoCsv As String)
    Call InserirSeAusente(conn, meta, pastaDemonstrativo, pastaCsv, caminhoCsv)
End Sub

' ==============================================================================
' Função: Catalogo_RegistrarPendentes (RF-08, pipeline 3.3)
' Finalidade: Incluir no catálogo os .csv válidos da pasta que ainda não estão
'             lá. Arquivo com metadados inválidos (ou sem nome ou número) é
'             ignorado e fica de fora da contagem.
' Retorno: quantidade de registros incluídos (0 se a pasta não tiver .csv).
' Erros: ERR_ADO_ARQUIVO_AUSENTE se a base não existir (ela nunca é criada
'        aqui); erros do ADO, propagados. O adapter decide se avisa.
' ==============================================================================
Public Function Catalogo_RegistrarPendentes(ByVal caminhoBase As String, ByVal pastaDemonstrativo As String, _
                                            ByVal pastaCsv As String, ByVal sep As String) As Long
    Dim arquivos As Collection
    Dim item As Variant
    Dim conn As Object
    Dim registrados As Object
    Dim meta As Object
    Dim caminho As String
    Dim incluidos As Long
    Dim errNum As Long, errDesc As String

    GarantirBaseExiste caminhoBase

    Set arquivos = PriceTable_ListarArquivosValidos(pastaCsv, sep)
    If arquivos.Count = 0 Then Exit Function

    On Error GoTo Falha
    Set conn = Ado_AbrirConexaoExcelEscrita(caminhoBase)
    Set registrados = CaminhosRegistrados(conn, pastaCsv)

    For Each item In arquivos
        caminho = CStr(item(0))
        If Not registrados.Exists(caminho) Then
            Set meta = MetadadosValidos(caminho)
            If Not meta Is Nothing Then
                If InserirSeAusente(conn, meta, pastaDemonstrativo, pastaCsv, caminho) Then incluidos = incluidos + 1
                registrados(caminho) = True
            End If
        End If
    Next item

    Ado_FecharConexao conn
    Catalogo_RegistrarPendentes = incluidos
    Exit Function

Falha:
    errNum = Err.Number: errDesc = Err.Description
    Ado_FecharConexao conn
    On Error GoTo 0
    Err.Raise errNum, FONTE, errDesc
End Function

' ==============================================================================
' Sub: Catalogo_CriarBase (provisionamento, usado por Setup_CriarBaseTabelasPrecos)
' Finalidade: Criar a aba Precificacoes_Salvas com as 21 colunas de texto.
'             Arquivo ausente: é criado. Arquivo presente sem a aba: a aba é
'             acrescentada. Arquivo que já tem a aba: nada muda.
' Erros: ERR_ADO_ARQUIVO_AUSENTE se a pasta não existir; erros do ADO.
' ==============================================================================
Public Sub Catalogo_CriarBase(ByVal caminhoBase As String)
    Dim conn As Object
    Dim colunas As Variant
    Dim sql As String
    Dim i As Long
    Dim existia As Boolean
    Dim temAba As Boolean
    Dim errNum As Long, errDesc As String

    existia = Util_ArquivoExiste(caminhoBase)
    On Error GoTo Falha
    Set conn = Ado_AbrirConexaoExcelEscrita(caminhoBase)
    If existia Then temAba = TemAbaDoCatalogo(conn)      ' arquivo novo: ainda não há o que listar
    If Not temAba Then
        colunas = Catalogo_Colunas()
        sql = "CREATE TABLE [" & CAT_ABA & "] ("
        For i = LBound(colunas) To UBound(colunas)
            If i > LBound(colunas) Then sql = sql & ", "
            sql = sql & Ado_Campo(CStr(colunas(i))) & " TEXT"
        Next i
        sql = sql & ")"
        Call Ado_Executar(conn, sql)
    End If
    Ado_FecharConexao conn
    Exit Sub

Falha:
    errNum = Err.Number: errDesc = Err.Description
    Ado_FecharConexao conn
    On Error GoTo 0
    Err.Raise errNum, FONTE, errDesc
End Sub

' ==============================================================================
' AUXILIARES PRIVADOS
' ==============================================================================

' Inclui a linha se caminho_csv ainda não existir. Devolve True se incluiu.
Private Function InserirSeAusente(ByVal conn As Object, ByVal meta As Object, ByVal pastaDemonstrativo As String, _
                                  ByVal pastaCsv As String, ByVal caminhoCsv As String) As Boolean
    Dim arquivo As String
    Dim pasta As String
    Dim sql As String

    caminhoCsv = Trim$(caminhoCsv)
    If conn Is Nothing Or meta Is Nothing Or Len(caminhoCsv) = 0 Then
        Err.Raise ERR_ARGUMENTO, FONTE, "Cat" & ChrW(225) & "logo: conex" & ChrW(227) & "o, metadados ou caminho do .csv ausentes."
    End If
    If Len(ValorMeta(meta, "nome_tabela")) = 0 Or Len(ValorMeta(meta, "numero_tabela")) = 0 Then
        Err.Raise ERR_ARGUMENTO, FONTE, "Cat" & ChrW(225) & "logo: nome e n" & ChrW(250) & "mero da tabela s" & ChrW(227) & "o obrigat" & ChrW(243) & "rios (" & caminhoCsv & ")."
    End If

    If Catalogo_Existe(conn, caminhoCsv) Then Exit Function

    arquivo = NomeDoArquivo(caminhoCsv)
    pasta = PastaSemSeparador(pastaCsv)
    sql = "INSERT INTO " & Ado_Aba(CAT_ABA) & " (" & ListaDeColunas() & ") VALUES (" & _
          Ado_Marcadores(21) & ")"

    Call Ado_Executar(conn, sql, Array( _
        SemExtensao(arquivo), ValorMeta(meta, "nome_tabela"), ValorMeta(meta, "numero_tabela"), ValorMeta(meta, "salvo_em"), ValorMeta(meta, "usuario"), _
        ValorMeta(meta, "demonstrativo"), Trim$(pastaDemonstrativo), pasta, arquivo, caminhoCsv, _
        ValorMeta(meta, "uf_destino"), ValorMeta(meta, "pacote_custos"), ValorMeta(meta, "registros"), ValorMeta(meta, "checksum_preco_final_caixa"), ValorMeta(meta, "versao"), _
        ValorMeta(meta, "uf_tabela"), ValorMeta(meta, "estado_tabela"), ValorMeta(meta, "revisao"), ValorMeta(meta, "tipo_frete"), ValorMeta(meta, "regime"), _
        ValorMeta(meta, "cotacao_dolar")))
    InserirSeAusente = True
End Function

' caminho_csv já registrados para a pasta (Dictionary vbTextCompare -> True)
Private Function CaminhosRegistrados(ByVal conn As Object, ByVal pastaCsv As String) As Object
    Dim regs As Collection
    Dim reg As Variant
    Dim dict As Object
    Dim caminho As String

    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare
    Set regs = Ado_ConsultarRegistros(conn, _
        "SELECT [caminho_csv] FROM " & Ado_Aba(CAT_ABA) & " WHERE [pasta_csv] = ?", Array(PastaSemSeparador(pastaCsv)))
    For Each reg In regs
        caminho = Util_Texto(reg("caminho_csv"))
        If Len(caminho) > 0 Then dict(caminho) = True
    Next reg
    Set CaminhosRegistrados = dict
End Function

' Metadados de um .csv, ou Nothing se o arquivo não puder ser lido, tiver
' formato não reconhecido ou não tiver nome e número.
Private Function MetadadosValidos(ByVal caminho As String) As Object
    Dim meta As Object

    On Error Resume Next
    Set meta = PriceTable_LerMetadados(caminho)
    If Err.Number <> 0 Then Set meta = Nothing
    On Error GoTo 0
    If meta Is Nothing Then Exit Function
    If Len(ValorMeta(meta, "nome_tabela")) = 0 Or Len(ValorMeta(meta, "numero_tabela")) = 0 Then Exit Function
    Set MetadadosValidos = meta
End Function

Private Function TemAbaDoCatalogo(ByVal conn As Object) As Boolean
    Dim aba As Variant

    For Each aba In Ado_ListarAbas(conn)
        If StrComp(CStr(aba), CAT_ABA, vbTextCompare) = 0 Then
            TemAbaDoCatalogo = True
            Exit Function
        End If
    Next aba
End Function

Private Sub GarantirBaseExiste(ByVal caminhoBase As String)
    If Not Util_ArquivoExiste(caminhoBase) Then
        Err.Raise ERR_ADO_ARQUIVO_AUSENTE, FONTE, _
                  "Cat" & ChrW(225) & "logo de precifica" & ChrW(231) & ChrW(245) & "es n" & ChrW(227) & "o encontrado: " & caminhoBase
    End If
End Sub

' salvo_em do catálogo; se ilegível, a data e hora do nome do arquivo.
Private Function MomentoDoRegistro(ByVal salvoEm As String, ByVal caminho As String, ByRef outMomento As Date) As Boolean
    Dim nome As String, numero As String

    If PriceTable_LerMomentoInvariante(salvoEm, outMomento) Then
        MomentoDoRegistro = True
    Else
        MomentoDoRegistro = PriceTable_DecomporNomeArquivo(NomeDoArquivo(caminho), nome, numero, outMomento)
    End If
End Function

' Valor de um metadado como texto invariante ("" se ausente)
Private Function ValorMeta(ByVal dict As Object, ByVal chave As String) As String
    If dict Is Nothing Then Exit Function
    If Not dict.Exists(chave) Then Exit Function
    If IsObject(dict.Item(chave)) Then Exit Function
    ValorMeta = Trim$(PriceTable_TextoInvariante(dict.Item(chave)))
End Function

Private Function ListaDeColunas() As String
    Dim colunas As Variant
    Dim i As Long
    Dim s As String

    colunas = Catalogo_Colunas()
    For i = LBound(colunas) To UBound(colunas)
        If i > LBound(colunas) Then s = s & ","
        s = s & Ado_Campo(CStr(colunas(i)))
    Next i
    ListaDeColunas = s
End Function

' Pasta sem espaços nas pontas e sem "\" ou "/" no fim
Private Function PastaSemSeparador(ByVal pasta As String) As String
    Dim p As String

    p = Trim$(pasta)
    Do While Len(p) > 0
        If Right$(p, 1) = "\" Or Right$(p, 1) = "/" Then
            p = Left$(p, Len(p) - 1)
        Else
            Exit Do
        End If
    Loop
    PastaSemSeparador = p
End Function

' Último bloco do caminho (aceita "\" e "/")
Private Function NomeDoArquivo(ByVal caminho As String) As String
    Dim p As Long

    p = InStrRev(caminho, "\")
    If InStrRev(caminho, "/") > p Then p = InStrRev(caminho, "/")
    NomeDoArquivo = Mid$(caminho, p + 1)
End Function

Private Function SemExtensao(ByVal arquivo As String) As String
    If LCase$(Right$(arquivo, 4)) = ".csv" Then
        SemExtensao = Left$(arquivo, Len(arquivo) - 4)
    Else
        SemExtensao = arquivo
    End If
End Function
