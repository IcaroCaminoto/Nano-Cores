Attribute VB_Name = "mod_Poc_TabelaHtml"
' ==============================================================================
' Módulo: mod_Poc_TabelaHtml
' Finalidade: PROVA DE CONCEITO da spec-008 em HTML + CSS. Monta uma tabela de
'             preços sintética em HTML (visual em tabela_precos.css) e a converte
'             em PDF com o Microsoft Edge em modo headless (sem janela).
' Uso:
'   1. Salve um .xlsm qualquer na mesma pasta de tabela_precos.css e importe
'      este módulo nele (ou rode de outro lugar: o CSS é pedido num seletor).
'   2. Rode Poc_GerarTabelaHtml (pasta temporária do Windows) e depois
'      Poc_GerarTabelaHtml_PastaComAcento (pasta e arquivo com acento).
' Não faz parte do produto: é descartável depois da decisão sobre a spec-008.
' Regras: textos acentuados via ChrW (encoding-rules). Nas strings deste módulo,
'         acentos são escritos como entidades HTML (&ccedil;) e decodificados por
'         Txt() quando precisam virar texto (dados, MsgBox, CSS).
' ==============================================================================
Option Explicit

Private Const ARQUIVO_CSS As String = "tabela_precos.css"
Private Const LIMITE_LONGO As Long = 40           ' acima disto o bloco ganha class="longo"
Private Const LINHAS_BORDA As Long = 3            ' linhas mínimas no começo e no fim de um bloco longo
Private Const TEMPO_LIMITE_PDF As Long = 90       ' segundos
Private Const MARCADOR_PERFIL As String = "PerfilEdgePocNanoCores"

' ==============================================================================
' Pontos de entrada
' ==============================================================================
Public Sub Poc_GerarTabelaHtml()
    ExecutarPoc PastaTemp() & "\NanoCoresPocTabelaHtml"
End Sub

Public Sub Poc_GerarTabelaHtml_PastaComAcento()
    ExecutarPoc PastaTemp() & "\" & Txt("Nano Cores &Iacute;caro Teste")
End Sub

' ==============================================================================
' Orquestração
' ==============================================================================
Private Sub ExecutarPoc(ByVal pasta As String)
    Dim css As String, html As String, edge As String, erroPdf As String
    Dim caminhoHtml As String, caminhoPdf As String
    Dim t0 As Double, tHtml As Double, tPdf As Double
    Dim grupos As Collection

    On Error GoTo Falha

    css = LerCss()
    If Len(css) = 0 Then Exit Sub

    GarantirPasta pasta
    caminhoHtml = pasta & "\" & NomeBase() & ".html"
    caminhoPdf = pasta & "\" & NomeBase() & ".pdf"

    t0 = Timer
    Set grupos = Poc_DadosSinteticos()
    html = Poc_MontarHtml(css, grupos)
    GravarTextoUtf8 caminhoHtml, html
    tHtml = Timer - t0

    edge = LocalizarEdge()
    If Len(edge) = 0 Then
        MsgBox Txt("O HTML foi gerado, mas o Microsoft Edge n&atilde;o foi encontrado neste computador.") & _
               vbCrLf & vbCrLf & caminhoHtml, vbExclamation, "Prova de conceito"
        AbrirArquivo caminhoHtml
        Exit Sub
    End If

    ApagarSeExistir caminhoPdf
    t0 = Timer
    erroPdf = ConverterEmPdf(edge, caminhoHtml, caminhoPdf, pasta)
    tPdf = Timer - t0

    If Len(erroPdf) > 0 Then
        MsgBox Txt("O HTML foi gerado, mas a convers&atilde;o em PDF falhou:") & vbCrLf & vbCrLf & _
               erroPdf & vbCrLf & vbCrLf & "HTML: " & caminhoHtml & vbCrLf & _
               "Edge: " & edge & " (" & VersaoArquivo(edge) & ")" & vbCrLf & _
               "Log do Edge: " & pasta & "\" & MARCADOR_PERFIL & "\chrome_debug.log", _
               vbExclamation, "Prova de conceito"
        AbrirArquivo caminhoHtml
        Exit Sub
    End If

    MsgBox Txt("PDF gerado.") & vbCrLf & vbCrLf & _
           "HTML: " & Format$(tHtml, "0.00") & " s   |   PDF: " & Format$(tPdf, "0.00") & " s" & vbCrLf & _
           "Edge " & VersaoArquivo(edge) & vbCrLf & caminhoPdf & vbCrLf & vbCrLf & _
           Txt("Confira no PDF (s&atilde;o 6 p&aacute;ginas na pr&eacute;via feita no Mac):") & vbCrLf & _
           Txt("1. Nenhum bloco come&ccedil;a no fim de uma p&aacute;gina e termina na seguinte.") & vbCrLf & _
           Txt("2. PAP&Eacute;IS DE ALUM&Iacute;NIO (120 itens) repete o r&oacute;tulo e as colunas em cada p&aacute;gina.") & vbCrLf & _
           Txt("3. Nenhum peda&ccedil;o de bloco tem menos de 3 linhas.") & vbCrLf & _
           Txt("4. Rodap&eacute; com o texto do regime e P&aacute;gina X de Y; sem data nem endere&ccedil;o do arquivo.") & vbCrLf & _
           Txt("5. As 9 colunas cabem na largura do A4 e os acentos aparecem corretos."), _
           vbInformation, "Prova de conceito"
    AbrirArquivo caminhoPdf
    Exit Sub

Falha:
    MsgBox "Erro " & Err.Number & ": " & Err.Description, vbCritical, "Prova de conceito"
End Sub

' ==============================================================================
' Dados sintéticos (espelho de gen_amostra_html.py)
' Cada grupo: Array(nome, Collection de itens)
' Cada item: Array(codigo, descricao, qtd, base, ipi, st, final, unitario, ncm)
' ==============================================================================
Public Function Poc_DadosSinteticos() As Collection
    Dim grupos As New Collection
    Dim itens As Collection
    Dim codigo As Long, i As Long, k As Long
    Dim largura As String, comprimento As String, base As Double
    Dim linhas As Variant, ln As Variant, tam As Variant, cor As Variant

    codigo = 40001
    AdicionarGrupo grupos, "DESINFETANTES", 0.05, 0, "38089419", _
        Array(Array("500ML", 12, 25#), Array("2L", 6, 75#), Array("5L", 4, 90#)), _
        Array("ROXO", "AZUL", "VERDE", "LAVANDA"), "DESINFETANTE GIOCA {t} {v}", codigo
    AdicionarGrupo grupos, "AMACIANTES", 0, 0.12, "38099190", _
        Array(Array("500ML", 12, 28.4), Array("2L", 6, 82.1), Array("5L", 2, 96.5)), _
        Array("AZUL", "ROSA", "BRANCO"), "AMACIANTE GIOCA {t} {v}", codigo
    AdicionarGrupo grupos, "&Aacute;GUA SANIT&Aacute;RIA", 0, 0, "28289011", _
        Array(Array("1L", 12, 22.8), Array("2L", 6, 24.9), Array("5L", 4, 41.3)), _
        Array("TRADICIONAL"), "&Aacute;GUA SANIT&Aacute;RIA GIOCA {t} {v}", codigo
    AdicionarGrupo grupos, "DETERGENTES", 0, 0, "34022000", _
        Array(Array("500ML", 24, 38.9)), _
        Array("NEUTRO", "LIM&Atilde;O", "COCO", "MA&Ccedil;&Atilde;", "ERVA-DOCE"), _
        "DETERGENTE L&Iacute;QUIDO GIOCA {t} {v}", codigo
    AdicionarGrupo grupos, "CERAS", 0.05, 0, "34053000", _
        Array(Array("750ML", 12, 61.2), Array("5L", 4, 118#), Array("20L", 1, 152.7)), _
        Array("VERMELHA", "AMARELA", "INCOLOR", "VERDE"), "CERA L&Iacute;QUIDA GIOCA {t} {v}", codigo
    AdicionarGrupo grupos, "LIMPADORES MULTIUSO", 0, 0, "34022000", _
        Array(Array("500ML", 24, 45.6), Array("1L", 12, 48.1)), _
        Array("ORIGINAL", "LAVANDA", "LIM&Atilde;O"), "LIMPADOR MULTIUSO GIOCA {t} {v}", codigo
    AdicionarGrupo grupos, "SACOS DE LIXO", 0, 0, "39232190", _
        Array(Array("15L", 100, 18.5), Array("30L", 100, 24.7), Array("50L", 100, 31.9), _
              Array("100L", 100, 44.2), Array("200L", 50, 52.8)), _
        Array("PRETO", "AZUL"), "SACO PARA LIXO GEOPAC {t} {v}", codigo

    ' Grupo longo: 30 medidas x 4 linhas comerciais = 120 itens
    Set itens = New Collection
    linhas = Array("GIOCA", "GEOPAC", "REVENDA", "INSTITUCIONAL")
    For i = 1 To 30
        largura = IIf(i <= 15, "30CM", "45CM")
        k = (i - 1) Mod 15 + 1
        comprimento = IIf(k = 8, "7,5M", CStr(k) & "M")
        base = Round(12# + i * 1.35, 2)
        For Each ln In linhas
            itens.Add NovoItem(codigo, Txt("PAPEL ALUM&Iacute;NIO ") & ln & " " & largura & "X" & comprimento, _
                               12, base, 0.05, 0, "76071990")
            codigo = codigo + 1
        Next ln
    Next i
    grupos.Add Array(Txt("PAP&Eacute;IS DE ALUM&Iacute;NIO"), itens)

    ' Descrições longas para testar quebra de texto
    Set itens = New Collection
    For Each tam In Array(Array("50ML", 31.2), Array("80ML", 33.9), Array("150ML", 41.7), Array("180ML", 44#), _
                          Array("200ML", 46.3), Array("300ML", 58.8), Array("400ML", 71.5), Array("500ML", 83.1))
        For Each cor In Array("BRANCO", "TRANSPARENTE")
            itens.Add NovoItem(codigo, Txt("COPO DESCART&Aacute;VEL PP GEOPAC ") & tam(0) & " " & cor & _
                               " CAIXA COM 25 MANGAS DE 100 UNIDADES", 2500, tam(1), 0, 0, "39241000")
            codigo = codigo + 1
        Next cor
    Next tam
    grupos.Add Array(Txt("COPOS DESCART&Aacute;VEIS"), itens)

    Set itens = New Collection
    itens.Add NovoItem(codigo, "PANO MULTIUSO GEOPAC ROLO 300 PANOS", 1, 64.9, 0, 0, "56031290")
    itens.Add NovoItem(codigo + 1, "ESPONJA DUPLA FACE GIOCA PACOTE 4 UNIDADES", 40, 52.3, 0, 0, "39249000")
    itens.Add NovoItem(codigo + 2, Txt("LUVA L&Aacute;TEX GEOPAC TAMANHO M"), 12, 39.6, 0, 0, "40151900")
    grupos.Add Array("OUTROS", itens)

    Set Poc_DadosSinteticos = grupos
End Function

Private Sub AdicionarGrupo(ByVal grupos As Collection, ByVal nome As String, ByVal ipi As Double, _
                           ByVal st As Double, ByVal ncm As String, ByVal tamanhos As Variant, _
                           ByVal variantes As Variant, ByVal modelo As String, ByRef codigo As Long)
    Dim itens As New Collection
    Dim t As Variant, v As Variant, descricao As String

    For Each t In tamanhos
        For Each v In variantes
            descricao = Replace(Replace(Txt(modelo), "{t}", t(0)), "{v}", Txt(CStr(v)))
            itens.Add NovoItem(codigo, descricao, t(1), t(2), ipi, st, ncm)
            codigo = codigo + 1
        Next v
    Next t
    grupos.Add Array(Txt(nome), itens)
End Sub

Private Function NovoItem(ByVal codigo As Long, ByVal descricao As String, ByVal qtd As Double, _
                          ByVal base As Double, ByVal ipi As Double, ByVal st As Double, _
                          ByVal ncm As String) As Variant
    Dim precoFinal As Double
    precoFinal = Round(base * (1 + ipi + st), 2)
    NovoItem = Array(CStr(codigo), descricao, qtd, base, ipi, st, precoFinal, Round(precoFinal / qtd, 2), ncm)
End Function

' ==============================================================================
' Montagem do HTML (pura: só texto, sem objetos do Excel)
' ==============================================================================
Public Function Poc_MontarHtml(ByVal css As String, ByVal grupos As Collection) As String
    Dim partes() As String, n As Long
    Dim g As Variant, itens As Collection, item As Variant
    Dim i As Long, total As Long, longo As Boolean

    ReDim partes(0 To 511)

    Acrescentar partes, n, "<!DOCTYPE html><html lang=""pt-BR""><head><meta charset=""utf-8"">"
    Acrescentar partes, n, "<title>" & EscaparHtml(NomeBase()) & "</title>"
    Acrescentar partes, n, "<style>" & vbLf & css & vbLf
    Acrescentar partes, n, "@page { @bottom-left { content: """ & _
        Txt("Pre&ccedil;os com ICMS incluso &middot; IPI e ICMS-ST por fora") & """; " & _
        "font-family: ""Segoe UI"", ""Helvetica Neue"", Arial, sans-serif; font-size: 7.5pt; color: #5b6b7c; } }" & vbLf
    Acrescentar partes, n, "</style></head><body>"

    ' Cabeçalho da página 1 (layout provisório, Q-01)
    Acrescentar partes, n, "<header class=""cabecalho"">"
    Acrescentar partes, n, "<div class=""titulo"">Tabelas de Pre&ccedil;os Gioca, Geopac e Revenda</div>"
    Acrescentar partes, n, "<div class=""tabela-nome"">DEMAIS REGI&Otilde;ES</div>"
    Acrescentar partes, n, "<dl class=""dados"">"
    Acrescentar partes, n, "<div><dt>Tabela</dt><dd>n&ordm; 1002 &middot; PR</dd></div>"
    Acrescentar partes, n, "<div><dt>Publica&ccedil;&atilde;o</dt><dd>" & Format$(Date, "dd\/mm\/yyyy") & "</dd></div>"
    Acrescentar partes, n, "<div><dt>Frete</dt><dd>CIF</dd></div>"
    Acrescentar partes, n, "<div><dt>Condi&ccedil;&atilde;o de pagamento</dt><dd>30 dias</dd></div>"
    Acrescentar partes, n, "</dl></header><main>"

    For Each g In grupos
        Set itens = g(1)
        total = itens.Count
        longo = (total > LIMITE_LONGO)

        Acrescentar partes, n, "<section class=""grupo" & IIf(longo, " longo", "") & """><table>"
        Acrescentar partes, n, "<colgroup><col class=""c-cod""><col class=""c-desc""><col class=""c-qtd"">" & _
            "<col class=""c-base""><col class=""c-ipi""><col class=""c-st""><col class=""c-final"">" & _
            "<col class=""c-unit""><col class=""c-ncm""></colgroup>"
        Acrescentar partes, n, "<thead><tr><th class=""rotulo-grupo"" colspan=""9"">" & EscaparHtml(CStr(g(0))) & "</th></tr>"
        Acrescentar partes, n, "<tr class=""colunas""><th class=""txt"">C&oacute;digo</th><th class=""txt"">Descri&ccedil;&atilde;o</th>" & _
            "<th class=""ctr"">Qtd. Padr&atilde;o</th><th>Pre&ccedil;o Base</th><th>% IPI</th><th>% ICMS ST</th>" & _
            "<th>Pre&ccedil;o Final</th><th>Pre&ccedil;o Final Unit&aacute;rio</th><th class=""ctr"">NCM</th></tr></thead>"

        Acrescentar partes, n, IIf(longo, "<tbody class=""inicio"">", "<tbody>")
        i = 0
        For Each item In itens
            i = i + 1
            If longo And i = LINHAS_BORDA + 1 Then Acrescentar partes, n, "</tbody><tbody>"
            If longo And i = total - LINHAS_BORDA + 1 Then Acrescentar partes, n, "</tbody><tbody class=""fim"">"
            Acrescentar partes, n, LinhaHtml(item, (i Mod 2 = 0))
        Next item
        Acrescentar partes, n, "</tbody></table></section>"
    Next g

    Acrescentar partes, n, "</main></body></html>"
    ReDim Preserve partes(0 To n - 1)
    Poc_MontarHtml = Join(partes, vbLf)
End Function

Private Function LinhaHtml(ByVal item As Variant, ByVal par As Boolean) As String
    LinhaHtml = "<tr" & IIf(par, " class=""par""", "") & ">" & _
        "<td class=""txt"">" & EscaparHtml(CStr(item(0))) & "</td>" & _
        "<td class=""txt"">" & EscaparHtml(CStr(item(1))) & "</td>" & _
        "<td class=""ctr"">" & CStr(CLng(item(2))) & "</td>" & _
        "<td>" & Moeda(item(3)) & "</td>" & _
        CelulaPercentual(item(4)) & CelulaPercentual(item(5)) & _
        "<td>" & Moeda(item(6)) & "</td>" & _
        "<td>" & Moeda(item(7)) & "</td>" & _
        "<td class=""ctr"">" & EscaparHtml(CStr(item(8))) & "</td></tr>"
End Function

Private Function CelulaPercentual(ByVal v As Double) As String
    If v = 0 Then
        CelulaPercentual = "<td class=""vazio"">&mdash;</td>"
    Else
        CelulaPercentual = "<td>" & NumeroBR(v * 100, 2) & "%</td>"
    End If
End Function

Private Function Moeda(ByVal v As Double) As String
    Moeda = "R$ " & NumeroBR(v, 2)
End Function

' Número no formato brasileiro (1.234,56), independente da configuração regional
Private Function NumeroBR(ByVal v As Double, ByVal casas As Long) As String
    Dim s As String, inteiro As String, decimais As String, p As Long, resultado As String

    s = Format$(Abs(v), "0." & String$(casas, "0"))
    s = Replace(s, ",", ".")
    p = InStrRev(s, ".")
    inteiro = Left$(s, p - 1)
    decimais = Mid$(s, p + 1)
    Do While Len(inteiro) > 3
        resultado = "." & Right$(inteiro, 3) & resultado
        inteiro = Left$(inteiro, Len(inteiro) - 3)
    Loop
    NumeroBR = IIf(v < 0, "-", "") & inteiro & resultado & "," & decimais
End Function

Private Function EscaparHtml(ByVal s As String) As String
    s = Replace(s, "&", "&amp;")
    s = Replace(s, "<", "&lt;")
    s = Replace(s, ">", "&gt;")
    EscaparHtml = Replace(s, """", "&quot;")
End Function

Private Sub Acrescentar(ByRef partes() As String, ByRef n As Long, ByVal texto As String)
    If n > UBound(partes) Then ReDim Preserve partes(0 To 2 * (UBound(partes) + 1) - 1)
    partes(n) = texto
    n = n + 1
End Sub

' ==============================================================================
' Conversão em PDF pelo Edge headless
' Retorna "" em caso de sucesso ou a descrição do problema.
' ==============================================================================
Private Function ConverterEmPdf(ByVal edge As String, ByVal caminhoHtml As String, _
                                ByVal caminhoPdf As String, ByVal pasta As String) As String
    Dim sh As Object, cmd As String, perfil As String
    Dim t0 As Double, tamanho As Double, tamanhoAnterior As Double

    perfil = pasta & "\" & MARCADOR_PERFIL
    cmd = """" & edge & """" & _
          " --headless --disable-gpu --no-first-run --no-default-browser-check --disable-extensions" & _
          " --enable-logging --user-data-dir=""" & perfil & """" & _
          " --no-pdf-header-footer --print-to-pdf-no-header" & _
          " --print-to-pdf=""" & caminhoPdf & """" & _
          " """ & caminhoHtml & """"

    Set sh = CreateObject("WScript.Shell")
    sh.Run cmd, 0, False
    t0 = Timer
    tamanhoAnterior = -1

    Do
        Pausa 1
        If ArquivoExiste(caminhoPdf) Then
            tamanho = CreateObject("Scripting.FileSystemObject").GetFile(caminhoPdf).Size
            If tamanho > 0 And tamanho = tamanhoAnterior Then Exit Do   ' PDF completo (tamanho estável)
            tamanhoAnterior = tamanho
        ElseIf Not EdgeDaPocAtivo() And Timer - t0 > 5 Then
            ConverterEmPdf = Txt("O Edge terminou sem gravar o PDF (pol&iacute;tica da empresa bloqueando o modo headless?).")
            Exit Function
        End If
        If Timer - t0 > TEMPO_LIMITE_PDF Then
            EncerrarEdgeDaPoc
            ConverterEmPdf = Txt("Tempo esgotado (") & TEMPO_LIMITE_PDF & " s)."
            Exit Function
        End If
    Loop

    ' O Edge costuma sair sozinho logo depois de gravar; o que sobrar é encerrado
    t0 = Timer
    Do While EdgeDaPocAtivo() And Timer - t0 < 5
        Pausa 1
    Loop
    EncerrarEdgeDaPoc
End Function

' Processos do Edge abertos por esta prova (identificados pela pasta de perfil própria);
' o Edge que o usuário estiver usando não é afetado.
Private Function EdgeDaPocAtivo() As Boolean
    EdgeDaPocAtivo = (ProcessosDaPoc().Count > 0)
End Function

Private Sub EncerrarEdgeDaPoc()
    Dim p As Object
    On Error Resume Next
    For Each p In ProcessosDaPoc()
        p.Terminate
    Next p
End Sub

Private Function ProcessosDaPoc() As Object
    Set ProcessosDaPoc = GetObject("winmgmts:\\.\root\cimv2").ExecQuery( _
        "SELECT ProcessId FROM Win32_Process WHERE Name = 'msedge.exe' AND CommandLine LIKE '%" & MARCADOR_PERFIL & "%'")
End Function

Private Function LocalizarEdge() As String
    Dim sh As Object, p As String, c As Variant, chave As Variant

    Set sh = CreateObject("WScript.Shell")
    For Each chave In Array("HKLM\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\msedge.exe\", _
                            "HKCU\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\msedge.exe\", _
                            "HKLM\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\msedge.exe\")
        p = ""
        On Error Resume Next
        p = sh.RegRead(CStr(chave))
        On Error GoTo 0
        p = Replace(p, """", "")
        If Len(p) > 0 Then
            If ArquivoExiste(p) Then LocalizarEdge = p: Exit Function
        End If
    Next chave

    For Each c In Array("%ProgramFiles(x86)%\Microsoft\Edge\Application\msedge.exe", _
                        "%ProgramFiles%\Microsoft\Edge\Application\msedge.exe", _
                        "%LocalAppData%\Microsoft\Edge\Application\msedge.exe")
        p = sh.ExpandEnvironmentStrings(CStr(c))
        If ArquivoExiste(p) Then LocalizarEdge = p: Exit Function
    Next c
End Function

' ==============================================================================
' Arquivos (FileSystemObject e ADODB.Stream: aceitam caminhos com acento)
' ==============================================================================
Private Function LerCss() As String
    Dim caminho As String
    Dim fd As Object

    If Len(ThisWorkbook.Path) > 0 Then caminho = ThisWorkbook.Path & "\" & ARQUIVO_CSS
    If Not ArquivoExiste(caminho) Then
        Set fd = Application.FileDialog(3)   ' msoFileDialogFilePicker
        fd.Title = Txt("Localize o arquivo tabela_precos.css")
        fd.AllowMultiSelect = False
        fd.Filters.Clear
        fd.Filters.Add "Folha de estilo", "*.css"
        If fd.Show <> -1 Then Exit Function
        caminho = fd.SelectedItems(1)
    End If
    LerCss = LerTextoUtf8(caminho)
End Function

Private Function LerTextoUtf8(ByVal caminho As String) As String
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.LoadFromFile caminho
    LerTextoUtf8 = st.ReadText
    st.Close
End Function

Private Sub GravarTextoUtf8(ByVal caminho As String, ByVal texto As String)
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.WriteText texto
    st.SaveToFile caminho, 2    ' adSaveCreateOverWrite
    st.Close
End Sub

Private Sub GarantirPasta(ByVal pasta As String)
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(pasta) Then fso.CreateFolder pasta
End Sub

Private Function ArquivoExiste(ByVal caminho As String) As Boolean
    If Len(caminho) = 0 Then Exit Function
    ArquivoExiste = CreateObject("Scripting.FileSystemObject").FileExists(caminho)
End Function

Private Sub ApagarSeExistir(ByVal caminho As String)
    If ArquivoExiste(caminho) Then CreateObject("Scripting.FileSystemObject").DeleteFile caminho, True
End Sub

Private Function VersaoArquivo(ByVal caminho As String) As String
    On Error Resume Next
    VersaoArquivo = CreateObject("Scripting.FileSystemObject").GetFileVersion(caminho)
End Function

Private Sub AbrirArquivo(ByVal caminho As String)
    On Error Resume Next
    CreateObject("WScript.Shell").Run """" & caminho & """", 1, False
End Sub

Private Function PastaTemp() As String
    PastaTemp = CreateObject("WScript.Shell").ExpandEnvironmentStrings("%TEMP%")
End Function

Private Sub Pausa(ByVal segundos As Long)
    Application.Wait Now + TimeSerial(0, 0, segundos)
    DoEvents
End Sub

' ==============================================================================
' Texto
' ==============================================================================
Private Function NomeBase() As String
    NomeBase = Txt("PR - DEMAIS REGI&Otilde;ES - CIF - 1002_") & Format$(Date, "ddmmyyyy")
End Function

' Decodifica as entidades HTML usadas neste módulo (acentos sem literais no código)
Private Function Txt(ByVal s As String) As String
    Dim mapa As Variant, i As Long
    mapa = Array("&aacute;", 225, "&acirc;", 226, "&atilde;", 227, "&ccedil;", 231, "&eacute;", 233, _
                 "&ecirc;", 234, "&iacute;", 237, "&oacute;", 243, "&ocirc;", 244, "&otilde;", 245, _
                 "&uacute;", 250, "&Aacute;", 193, "&Atilde;", 195, "&Ccedil;", 199, "&Eacute;", 201, _
                 "&Iacute;", 205, "&Oacute;", 211, "&Otilde;", 213, "&Uacute;", 218, "&ordm;", 186, _
                 "&middot;", 183, "&mdash;", 8212)
    For i = 0 To UBound(mapa) Step 2
        s = Replace(s, mapa(i), ChrW(mapa(i + 1)), , , vbBinaryCompare)
    Next i
    Txt = s
End Function
