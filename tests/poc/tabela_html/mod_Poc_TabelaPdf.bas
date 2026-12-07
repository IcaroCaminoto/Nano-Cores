Attribute VB_Name = "mod_Poc_TabelaPdf"
' ==============================================================================
' Módulo: mod_Poc_TabelaPdf
' Finalidade: PROVA DE CONCEITO da spec-008 com PDF gerado direto pelo VBA, sem
'             navegador e sem impressora. Desenha a mesma tabela sintética da
'             prova em HTML (mod_Poc_TabelaHtml) e mede o tempo de 1 PDF e de
'             um lote de 100 PDFs.
' Uso: importar num .xlsm qualquer e rodar Poc_PdfDireto_Unitario e depois
'      Poc_PdfDireto_Lote100. Os arquivos vão para %TEMP%\NanoCoresPocPdf
'      (no Mac, para a pasta do contêiner do Excel).
' Desenho: fontes padrão do PDF (Helvetica e Helvetica-Bold, WinAnsiEncoding),
'          com as larguras de cada letra embutidas para quebrar texto e paginar
'          de forma exata. Nenhum processo externo.
' Camadas: a geração (GerarPdfBytes e tudo abaixo dela) é pura: só texto e
'          bytes, sem objetos do Excel, pronta para virar DLL. Só as macros e a
'          gravação do arquivo tocam o Excel e o disco.
' Regras: textos acentuados via ChrW (encoding-rules), escritos aqui como
'         entidades HTML (&ccedil;) e decodificados por Txt().
' Não faz parte do produto: é descartável depois da decisão sobre a spec-008.
' ==============================================================================
Option Explicit

' ---------- Página A4 e margens (pontos; 1 mm = 2,8346 pt) ----------
Private Const PAG_LARG As Double = 595.28
Private Const PAG_ALT As Double = 841.89
Private Const MARG_ESQ As Double = 34.02          ' 12 mm
Private Const MARG_DIR As Double = 34.02          ' 12 mm
Private Const MARG_SUP As Double = 39.69          ' 14 mm
Private Const MARG_INF As Double = 45.35          ' 16 mm
Private Const RODAPE_BASE As Double = 21.26       ' linha de base do rodapé, 7,5 mm acima da borda

' ---------- Tabela ----------
Private Const PAD_H As Double = 4.25              ' 1,5 mm
Private Const PAD_V As Double = 2.83              ' 1 mm
Private Const FONTE_LINHA As Double = 8
Private Const LH_LINHA As Double = 9.6            ' 8 x 1,2
Private Const FONTE_CAB As Double = 6.8
Private Const LH_CAB As Double = 7.82             ' 6,8 x 1,15
Private Const PAD_CAB As Double = 3.4             ' 1,2 mm
Private Const FONTE_ROTULO As Double = 9
Private Const LH_ROTULO As Double = 10.8
Private Const PAD_ROTULO As Double = 4.54         ' 1,6 mm
Private Const ESPACO_BLOCOS As Double = 12.76     ' 4,5 mm
Private Const MIN_LINHAS As Long = 3
Private Const FONTE_RODAPE As Double = 7.5

' ---------- Cores (r g b de 0 a 1) ----------
Private Const COR_CERULEO As String = "0.078 0.259 0.447"      ' RGB(20, 66, 114)
Private Const COR_CERULEO_CLARO As String = "0.91 0.933 0.961" ' #e8eef5
Private Const COR_LINHA As String = "0.875 0.898 0.925"        ' #dfe5ec
Private Const COR_ZEBRA As String = "0.965 0.973 0.984"        ' #f6f8fb
Private Const COR_TEXTO As String = "0.114 0.153 0.2"          ' #1d2733
Private Const COR_SUAVE As String = "0.357 0.42 0.486"         ' #5b6b7c
Private Const COR_CAB_TEXTO As String = "0.133 0.22 0.31"      ' #22384f
Private Const COR_CAB_BORDA As String = "0.725 0.784 0.847"    ' #b9c8d8
Private Const COR_VAZIO As String = "0.604 0.655 0.706"        ' #9aa7b4
Private Const COR_BRANCO As String = "1 1 1"

Private Const ALIN_ESQ As Long = 0
Private Const ALIN_CENTRO As Long = 1
Private Const ALIN_DIR As Long = 2
Private Const FONTE_NORMAL As Long = 0
Private Const FONTE_NEGRITO As Long = 1

' ---------- Estado do gerador (recalculado a cada PDF) ----------
Private mLarguras(0 To 1, 0 To 255) As Integer
Private mColX(1 To 9) As Double
Private mColW(1 To 9) As Double
Private mColAlin(1 To 9) As Long
Private mCabLinhas(1 To 9) As Variant
Private mAltCab As Double
Private mAltRotulo As Double
Private mLargConteudo As Double
Private mTravessao As String
Private mMetricasProntas As Boolean

Private mBuf() As String
Private mN As Long
Private mPaginas As Collection

' ==============================================================================
' Macros de teste
' ==============================================================================
Public Sub Poc_PdfDireto_Unitario()
    Dim t0 As Double, tDados As Double, tPdf As Double, tGravar As Double
    Dim grupos As Collection, pdf() As Byte, pasta As String, caminho As String

    On Error GoTo Falha
    pasta = PastaSaida()
    caminho = pasta & Application.PathSeparator & NomeBase() & ".pdf"

    t0 = Timer
    Set grupos = DadosSinteticos()
    tDados = Timer - t0

    t0 = Timer
    pdf = GerarPdfBytes(grupos, TextoRodapeRegime())
    tPdf = Timer - t0

    t0 = Timer
    GravarBytes caminho, pdf
    tGravar = Timer - t0

    MsgBox Txt("PDF gerado direto pelo VBA.") & vbCrLf & vbCrLf & _
           "Dados: " & Ms(tDados) & "   |   PDF em " & Txt("mem&oacute;ria: ") & Ms(tPdf) & _
           "   |   " & Txt("Grava&ccedil;&atilde;o: ") & Ms(tGravar) & vbCrLf & _
           "Total: " & Ms(tDados + tPdf + tGravar) & "   |   " & mPaginas.Count & Txt(" p&aacute;ginas, ") & _
           Format$((UBound(pdf) + 1) / 1024, "0") & " KB" & vbCrLf & vbCrLf & caminho, _
           vbInformation, "Prova de conceito"
    AbrirArquivo caminho
    Exit Sub
Falha:
    MsgBox "Erro " & Err.Number & ": " & Err.Description, vbCritical, "Prova de conceito"
End Sub

Public Sub Poc_PdfDireto_Lote100()
    Const QTD As Long = 100
    Dim t0 As Double, tTotal As Double, grupos As Collection, pdf() As Byte
    Dim pasta As String, i As Long, sep As String, bytesTotal As Double

    On Error GoTo Falha
    sep = Application.PathSeparator
    pasta = PastaSaida() & sep & "Lote"
    GarantirPasta pasta

    t0 = Timer
    Set grupos = DadosSinteticos()          ' no produto: associação e cadastro lidos 1 vez por lote
    For i = 1 To QTD
        pdf = GerarPdfBytes(grupos, TextoRodapeRegime())
        GravarBytes pasta & sep & "Tabela_" & Format$(i, "000") & ".pdf", pdf
        bytesTotal = bytesTotal + UBound(pdf) + 1
    Next i
    tTotal = Timer - t0

    MsgBox QTD & Txt(" PDFs gerados direto pelo VBA.") & vbCrLf & vbCrLf & _
           "Total: " & Format$(tTotal, "0.00") & " s   |   " & Txt("M&eacute;dia por PDF: ") & Ms(tTotal / QTD) & vbCrLf & _
           Format$(bytesTotal / 1048576, "0.0") & " MB gravados em" & vbCrLf & pasta, _
           vbInformation, "Prova de conceito"
    Exit Sub
Falha:
    MsgBox "Erro " & Err.Number & ": " & Err.Description, vbCritical, "Prova de conceito"
End Sub

' ==============================================================================
' Geração do PDF (pura: só texto e bytes)
' grupos: Collection de Array(nome, Collection de itens)
' item:   Array(codigo, descricao, qtd, base, ipi, st, final, unitario, ncm)
' ==============================================================================
Public Function GerarPdfBytes(ByVal grupos As Collection, ByVal textoRegime As String) As Byte()
    Dim g As Variant, y As Double

    InicializarMetricas
    Set mPaginas = New Collection
    IniciarPagina

    y = DesenharCabecalhoDocumento()
    For Each g In grupos
        DesenharGrupo g, y
    Next g
    FecharPagina

    GerarPdfBytes = MontarArquivoPdf(textoRegime)
End Function

' ---------- Cabeçalho da página 1 (layout provisório, Q-01) ----------
Private Function DesenharCabecalhoDocumento() As Double
    Dim y As Double, x As Double, w As Double, i As Long
    Dim rotulos As Variant, valores As Variant, dt As String, dd As String

    y = MARG_SUP
    Texto MARG_ESQ, BaseLinha(y, 16, 19.2), FONTE_NEGRITO, 16, COR_CERULEO, _
          W1252(Txt("Tabelas de Pre&ccedil;os Gioca, Geopac e Revenda"))
    y = y + 19.2 + 2.83
    Texto MARG_ESQ, BaseLinha(y, 11, 13.2), FONTE_NEGRITO, 11, COR_TEXTO, W1252(Txt("DEMAIS REGI&Otilde;ES"))
    y = y + 13.2 + 8.5

    rotulos = Array("TABELA", Txt("PUBLICA&Ccedil;&Atilde;O"), "FRETE", Txt("CONDI&Ccedil;&Atilde;O DE PAGAMENTO"))
    valores = Array(Txt("n&ordm; 1002 &middot; PR"), Format$(Date, "dd\/mm\/yyyy"), "CIF", "30 dias")
    x = MARG_ESQ
    For i = 0 To 3
        dt = W1252(CStr(rotulos(i)))
        dd = W1252(CStr(valores(i)))
        Texto x, BaseLinha(y, 6.5, 7.8), FONTE_NORMAL, 6.5, COR_SUAVE, dt
        Texto x, BaseLinha(y + 9.22, 9.5, 11.4), FONTE_NEGRITO, 9.5, COR_TEXTO, dd
        w = Maior(62.36, Maior(LarguraTexto(dt, FONTE_NORMAL, 6.5), LarguraTexto(dd, FONTE_NEGRITO, 9.5)))
        x = x + w + 25.51
    Next i
    y = y + 20.62 + 11.34

    Linha MARG_ESQ, MARG_ESQ + mLargConteudo, y + 1, 2, COR_CERULEO
    DesenharCabecalhoDocumento = y + 2 + 14.17
End Function

' ---------- Um grupo: cabe na página, vai para a próxima ou é dividido ----------
Private Sub DesenharGrupo(ByVal g As Variant, ByRef y As Double)
    Dim itens As Collection, item As Variant, rotulo As String
    Dim textos() As Variant, linhasDesc() As Variant, alturas() As Double
    Dim n As Long, i As Long, k As Long, restantes As Long
    Dim total As Double, espaco As Double, disponivel As Double, acumulado As Double
    Dim continuacao As Boolean, fundo As Double, alturaUtil As Double

    Set itens = g(1)
    n = itens.Count
    If n = 0 Then Exit Sub
    rotulo = W1252(CStr(g(0)))
    fundo = PAG_ALT - MARG_INF
    alturaUtil = fundo - MARG_SUP

    ReDim textos(1 To n): ReDim linhasDesc(1 To n): ReDim alturas(1 To n)
    i = 0
    For Each item In itens
        i = i + 1
        textos(i) = TextosDoItem(item)
        linhasDesc(i) = QuebrarLinhas(CStr(textos(i)(1)), FONTE_NORMAL, FONTE_LINHA, mColW(2) - 2 * PAD_H)
        alturas(i) = (UBound(linhasDesc(i)) + 1) * LH_LINHA + 2 * PAD_V
        total = total + alturas(i)
    Next item
    total = total + mAltRotulo + mAltCab

    espaco = IIf(y > MARG_SUP + 0.01, ESPACO_BLOCOS, 0)
    If y + espaco + total <= fundo Then
        y = DesenharTrecho(rotulo, textos, linhasDesc, alturas, 1, n, y + espaco)
        Exit Sub
    End If
    If total <= alturaUtil Then
        NovaPagina y
        y = DesenharTrecho(rotulo, textos, linhasDesc, alturas, 1, n, y)
        Exit Sub
    End If

    ' Bloco maior que uma página: continua no espaço que sobra, em pedaços de
    ' no mínimo MIN_LINHAS linhas, repetindo rótulo e colunas a cada página.
    i = 1
    Do While i <= n
        espaco = IIf(y > MARG_SUP + 0.01, ESPACO_BLOCOS, 0)
        disponivel = fundo - (y + espaco) - mAltRotulo - mAltCab
        k = 0: acumulado = 0
        Do While i + k <= n
            If acumulado + alturas(i + k) > disponivel Then Exit Do
            acumulado = acumulado + alturas(i + k)
            k = k + 1
        Loop
        restantes = n - i + 1
        If k < restantes And restantes - k < MIN_LINHAS Then k = restantes - MIN_LINHAS
        If k < MIN_LINHAS And k < restantes Then
            If y <= MARG_SUP + 0.01 Then Err.Raise vbObjectError + 1022, "GerarPdfBytes", _
                Txt("Uma p&aacute;gina n&atilde;o comporta ") & MIN_LINHAS & " linhas do grupo " & CStr(g(0))
            NovaPagina y
        Else
            y = DesenharTrecho(IIf(continuacao, rotulo & W1252(Txt(" (continua&ccedil;&atilde;o)")), rotulo), _
                               textos, linhasDesc, alturas, i, i + k - 1, y + espaco)
            i = i + k
            continuacao = True
            If i <= n Then NovaPagina y
        End If
    Loop
End Sub

Private Function DesenharTrecho(ByVal rotulo As String, ByRef textos() As Variant, ByRef linhasDesc() As Variant, _
                                ByRef alturas() As Double, ByVal i0 As Long, ByVal i1 As Long, _
                                ByVal yTopo As Double) As Double
    Dim y As Double, i As Long, c As Long, j As Long, nL As Long
    Dim topo As Double, linhas As Variant, cor As String, s As String

    y = yTopo
    ' Rótulo do grupo
    Retangulo MARG_ESQ, y, mLargConteudo, mAltRotulo, COR_CERULEO
    Texto MARG_ESQ + 5.67, BaseLinha(y + PAD_ROTULO, FONTE_ROTULO, LH_ROTULO), FONTE_NEGRITO, FONTE_ROTULO, COR_BRANCO, rotulo
    y = y + mAltRotulo

    ' Cabeçalho das colunas (alinhado por baixo)
    Retangulo MARG_ESQ, y, mLargConteudo, mAltCab, COR_CERULEO_CLARO
    For c = 1 To 9
        linhas = mCabLinhas(c)
        nL = UBound(linhas) + 1
        topo = y + mAltCab - PAD_CAB - nL * LH_CAB
        For j = 0 To nL - 1
            TextoNaColuna c, BaseLinha(topo + j * LH_CAB, FONTE_CAB, LH_CAB), FONTE_NEGRITO, FONTE_CAB, COR_CAB_TEXTO, CStr(linhas(j))
        Next j
    Next c
    y = y + mAltCab
    Linha MARG_ESQ, MARG_ESQ + mLargConteudo, y, 1, COR_CAB_BORDA

    ' Linhas de produto
    For i = i0 To i1
        If i Mod 2 = 0 Then Retangulo MARG_ESQ, y, mLargConteudo, alturas(i), COR_ZEBRA
        For c = 1 To 9
            If c = 2 Then
                linhas = linhasDesc(i)
                nL = UBound(linhas) + 1
                topo = y + (alturas(i) - nL * LH_LINHA) / 2
                For j = 0 To nL - 1
                    TextoNaColuna 2, BaseLinha(topo + j * LH_LINHA, FONTE_LINHA, LH_LINHA), FONTE_NORMAL, FONTE_LINHA, COR_TEXTO, CStr(linhas(j))
                Next j
            Else
                s = CStr(textos(i)(c - 1))
                cor = IIf(s = mTravessao, COR_VAZIO, COR_TEXTO)
                topo = y + (alturas(i) - LH_LINHA) / 2
                TextoNaColuna c, BaseLinha(topo, FONTE_LINHA, LH_LINHA), FONTE_NORMAL, FONTE_LINHA, cor, s
            End If
        Next c
        y = y + alturas(i)
        Linha MARG_ESQ, MARG_ESQ + mLargConteudo, y, 0.5, COR_LINHA
    Next i
    DesenharTrecho = y
End Function

' Os 9 textos do item já convertidos para WinAnsi (índices 0 a 8)
Private Function TextosDoItem(ByVal item As Variant) As Variant
    TextosDoItem = Array(W1252(CStr(item(0))), W1252(CStr(item(1))), CStr(CLng(item(2))), _
                         W1252(Moeda(item(3))), Percentual(item(4)), Percentual(item(5)), _
                         W1252(Moeda(item(6))), W1252(Moeda(item(7))), W1252(CStr(item(8))))
End Function

Private Function Percentual(ByVal v As Double) As String
    If v = 0 Then
        Percentual = mTravessao
    Else
        Percentual = NumeroBR(v * 100, 2) & "%"
    End If
End Function

' ==============================================================================
' Primitivas de desenho (acrescentam operadores ao conteúdo da página atual)
' Coordenadas recebidas de cima para baixo; o PDF conta de baixo para cima.
' ==============================================================================
Private Sub Retangulo(ByVal x As Double, ByVal yTopo As Double, ByVal w As Double, ByVal h As Double, ByVal cor As String)
    Emitir cor & " rg " & Num(x) & " " & Num(PAG_ALT - yTopo - h) & " " & Num(w) & " " & Num(h) & " re f"
End Sub

Private Sub Linha(ByVal x1 As Double, ByVal x2 As Double, ByVal y As Double, ByVal espessura As Double, ByVal cor As String)
    Emitir Num(espessura) & " w " & cor & " RG " & Num(x1) & " " & Num(PAG_ALT - y) & " m " & Num(x2) & " " & Num(PAG_ALT - y) & " l S"
End Sub

Private Sub Texto(ByVal x As Double, ByVal yBase As Double, ByVal fonte As Long, ByVal tamanho As Double, _
                  ByVal cor As String, ByVal s As String)
    If Len(s) = 0 Then Exit Sub
    Emitir "BT /F" & (fonte + 1) & " " & Num(tamanho) & " Tf " & cor & " rg " & Num(x) & " " & Num(PAG_ALT - yBase) & _
           " Td (" & EscaparPdf(s) & ") Tj ET"
End Sub

Private Sub TextoNaColuna(ByVal c As Long, ByVal yBase As Double, ByVal fonte As Long, ByVal tamanho As Double, _
                          ByVal cor As String, ByVal s As String)
    Dim w As Double, x As Double
    w = LarguraTexto(s, fonte, tamanho)
    Select Case mColAlin(c)
        Case ALIN_ESQ: x = mColX(c) + PAD_H
        Case ALIN_CENTRO: x = mColX(c) + (mColW(c) - w) / 2
        Case Else: x = mColX(c) + mColW(c) - PAD_H - w
    End Select
    Texto x, yBase, fonte, tamanho, cor, s
End Sub

' Linha de base de um texto dentro de uma linha de altura lh que começa em topo
Private Function BaseLinha(ByVal topo As Double, ByVal tamanho As Double, ByVal lh As Double) As Double
    BaseLinha = topo + (lh - tamanho) / 2 + 0.8 * tamanho
End Function

' ---------- Páginas ----------
Private Sub IniciarPagina()
    ReDim mBuf(0 To 1023)
    mN = 0
End Sub

Private Sub FecharPagina()
    If mN = 0 Then
        mPaginas.Add ""
    Else
        ReDim Preserve mBuf(0 To mN - 1)
        mPaginas.Add Join(mBuf, vbLf)
    End If
End Sub

Private Sub NovaPagina(ByRef y As Double)
    FecharPagina
    IniciarPagina
    y = MARG_SUP
End Sub

Private Sub Emitir(ByVal op As String)
    If mN > UBound(mBuf) Then ReDim Preserve mBuf(0 To 2 * (UBound(mBuf) + 1) - 1)
    mBuf(mN) = op
    mN = mN + 1
End Sub

' ==============================================================================
' Montagem do arquivo PDF 1.4
' Objetos: 1 Catalog, 2 Pages, 3 Helvetica, 4 Helvetica-Bold, depois página e
' conteúdo de cada página (5/6, 7/8, ...). Todo caractere vale 1 byte.
' ==============================================================================
Private Function MontarArquivoPdf(ByVal textoRegime As String) As Byte()
    Dim nPag As Long, p As Long, nObj As Long, i As Long, pos As Long
    Dim objs() As String, partes() As String, kids As String
    Dim conteudo As String, rodape As String, regime As String, xref As String

    nPag = mPaginas.Count
    nObj = 4 + 2 * nPag
    ReDim objs(1 To nObj)
    regime = W1252(textoRegime)

    For p = 1 To nPag
        kids = kids & (3 + 2 * p) & " 0 R "
    Next p
    objs(1) = "<< /Type /Catalog /Pages 2 0 R >>"
    objs(2) = "<< /Type /Pages /Kids [" & kids & "] /Count " & nPag & " >>"
    objs(3) = "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>"
    objs(4) = "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>"

    For p = 1 To nPag
        IniciarPagina
        Texto MARG_ESQ, PAG_ALT - RODAPE_BASE, FONTE_NORMAL, FONTE_RODAPE, COR_SUAVE, regime
        rodape = W1252(Txt("P&aacute;gina ") & p & " de " & nPag)
        Texto PAG_LARG - MARG_DIR - LarguraTexto(rodape, FONTE_NORMAL, FONTE_RODAPE), PAG_ALT - RODAPE_BASE, _
              FONTE_NORMAL, FONTE_RODAPE, COR_SUAVE, rodape
        ReDim Preserve mBuf(0 To mN - 1)
        conteudo = mPaginas(p) & vbLf & Join(mBuf, vbLf)

        objs(3 + 2 * p) = "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 " & Num(PAG_LARG) & " " & Num(PAG_ALT) & "]" & _
                          " /Resources << /Font << /F1 3 0 R /F2 4 0 R >> >> /Contents " & (4 + 2 * p) & " 0 R >>"
        objs(4 + 2 * p) = "<< /Length " & Len(conteudo) & " >>" & vbLf & "stream" & vbLf & conteudo & vbLf & "endstream"
    Next p

    ReDim partes(0 To nObj + 1)
    partes(0) = "%PDF-1.4" & vbLf & "%" & ChrW(226) & ChrW(227) & ChrW(207) & ChrW(211) & vbLf
    pos = Len(partes(0))
    xref = "xref" & vbLf & "0 " & (nObj + 1) & vbLf & "0000000000 65535 f " & vbLf
    For i = 1 To nObj
        partes(i) = i & " 0 obj" & vbLf & objs(i) & vbLf & "endobj" & vbLf
        xref = xref & Format$(pos, "0000000000") & " 00000 n " & vbLf
        pos = pos + Len(partes(i))
    Next i
    partes(nObj + 1) = xref & "trailer" & vbLf & "<< /Size " & (nObj + 1) & " /Root 1 0 R >>" & vbLf & _
                       "startxref" & vbLf & pos & vbLf & "%%EOF" & vbLf

    MontarArquivoPdf = ParaBytes(Join(partes, ""))
End Function

' Cada caractere da string tem código de 0 a 255: vira exatamente 1 byte
Private Function ParaBytes(ByVal s As String) As Byte()
    Dim u() As Byte, b() As Byte, i As Long, n As Long
    n = Len(s)
    u = s
    ReDim b(0 To n - 1)
    For i = 0 To n - 1
        b(i) = u(2 * i)
    Next i
    ParaBytes = b
End Function

' ==============================================================================
' Texto: WinAnsi, larguras, quebra de linha e formatação
' ==============================================================================
' Converte para a codificação WinAnsi (1 caractere = 1 byte, código 0 a 255)
Private Function W1252(ByVal s As String) As String
    Dim i As Long, c As Long, r As String
    r = s
    For i = 1 To Len(s)
        c = AscW(Mid$(s, i, 1)) And &HFFFF&
        Select Case c
            Case 32 To 126, 160 To 255
            Case 8364: Mid$(r, i, 1) = ChrW(128)
            Case 8218: Mid$(r, i, 1) = ChrW(130)
            Case 8222: Mid$(r, i, 1) = ChrW(132)
            Case 8230: Mid$(r, i, 1) = ChrW(133)
            Case 8216: Mid$(r, i, 1) = ChrW(145)
            Case 8217: Mid$(r, i, 1) = ChrW(146)
            Case 8220: Mid$(r, i, 1) = ChrW(147)
            Case 8221: Mid$(r, i, 1) = ChrW(148)
            Case 8226: Mid$(r, i, 1) = ChrW(149)
            Case 8211: Mid$(r, i, 1) = ChrW(150)
            Case 8212: Mid$(r, i, 1) = ChrW(151)
            Case 9, 10, 13: Mid$(r, i, 1) = " "
            Case Else: Mid$(r, i, 1) = "?"
        End Select
    Next i
    W1252 = r
End Function

Private Function LarguraTexto(ByVal s As String, ByVal fonte As Long, ByVal tamanho As Double) As Double
    Dim i As Long, soma As Long
    For i = 1 To Len(s)
        soma = soma + mLarguras(fonte, AscW(Mid$(s, i, 1)) And 255)
    Next i
    LarguraTexto = soma * tamanho / 1000
End Function

' Quebra por palavras; devolve Array de linhas (uma palavra maior que a coluna fica inteira)
Private Function QuebrarLinhas(ByVal s As String, ByVal fonte As Long, ByVal tamanho As Double, _
                               ByVal larguraMax As Double) As Variant
    Dim palavras As Variant, p As Variant, linha As String, teste As String
    Dim linhas() As String, n As Long

    If LarguraTexto(s, fonte, tamanho) <= larguraMax Then
        QuebrarLinhas = Array(s)
        Exit Function
    End If
    ReDim linhas(0 To 7)
    palavras = Split(s, " ")
    For Each p In palavras
        If Len(linha) = 0 Then
            teste = p
        Else
            teste = linha & " " & p
        End If
        If Len(linha) = 0 Or LarguraTexto(teste, fonte, tamanho) <= larguraMax Then
            linha = teste
        Else
            If n > UBound(linhas) Then ReDim Preserve linhas(0 To 2 * n)
            linhas(n) = linha: n = n + 1
            linha = p
        End If
    Next p
    If n > UBound(linhas) Then ReDim Preserve linhas(0 To n)
    linhas(n) = linha
    ReDim Preserve linhas(0 To n)
    QuebrarLinhas = linhas
End Function

Private Function EscaparPdf(ByVal s As String) As String
    If InStr(s, "\") > 0 Then s = Replace(s, "\", "\\")
    If InStr(s, "(") > 0 Then s = Replace(s, "(", "\(")
    If InStr(s, ")") > 0 Then s = Replace(s, ")", "\)")
    EscaparPdf = s
End Function

' Número para o PDF: sempre com ponto decimal, independente da configuração regional
Private Function Num(ByVal v As Double) As String
    Num = LTrim$(Str$(Round(v, 2)))
End Function

Private Function Moeda(ByVal v As Double) As String
    Moeda = "R$ " & NumeroBR(v, 2)
End Function

' Número no formato brasileiro (1.234,56), independente da configuração regional
Private Function NumeroBR(ByVal v As Double, ByVal casas As Long) As String
    Dim s As String, inteiro As String, decimais As String, p As Long, milhares As String

    s = Format$(Abs(v), "0." & String$(casas, "0"))
    s = Replace(s, ",", ".")
    p = InStrRev(s, ".")
    inteiro = Left$(s, p - 1)
    decimais = Mid$(s, p + 1)
    Do While Len(inteiro) > 3
        milhares = "." & Right$(inteiro, 3) & milhares
        inteiro = Left$(inteiro, Len(inteiro) - 3)
    Loop
    NumeroBR = IIf(v < 0, "-", "") & inteiro & milhares & "," & decimais
End Function

Private Function Maior(ByVal a As Double, ByVal b As Double) As Double
    If a > b Then Maior = a Else Maior = b
End Function

' ==============================================================================
' Métricas: larguras das fontes (unidades de 1/1000 do tamanho, códigos 32 a 255
' da WinAnsiEncoding) e geometria das colunas
' ==============================================================================
Private Sub InicializarMetricas()
    Dim pct As Variant, rotulos As Variant, c As Long, x As Double, nL As Long, maxL As Long

    If mMetricasProntas Then Exit Sub
    CarregarLarguras FONTE_NORMAL, LargurasHelvetica()
    CarregarLarguras FONTE_NEGRITO, LargurasHelveticaBold()
    mTravessao = ChrW(151)                       ' travessão (U+2014) na WinAnsi

    mLargConteudo = PAG_LARG - MARG_ESQ - MARG_DIR
    pct = Array(7.5, 37, 6, 9.5, 5.5, 7, 9.5, 9.5, 8.5)
    x = MARG_ESQ
    For c = 1 To 9
        mColX(c) = x
        mColW(c) = mLargConteudo * pct(c - 1) / 100
        x = x + mColW(c)
    Next c
    mColAlin(1) = ALIN_ESQ: mColAlin(2) = ALIN_ESQ: mColAlin(3) = ALIN_CENTRO
    For c = 4 To 8: mColAlin(c) = ALIN_DIR: Next c
    mColAlin(9) = ALIN_CENTRO

    rotulos = Array(Txt("C&oacute;digo"), Txt("Descri&ccedil;&atilde;o"), Txt("Qtd. Padr&atilde;o"), _
                    Txt("Pre&ccedil;o Base"), "% IPI", "% ICMS ST", Txt("Pre&ccedil;o Final"), _
                    Txt("Pre&ccedil;o Final Unit&aacute;rio"), "NCM")
    For c = 1 To 9
        mCabLinhas(c) = QuebrarLinhas(W1252(CStr(rotulos(c - 1))), FONTE_NEGRITO, FONTE_CAB, mColW(c) - 2 * PAD_H)
        nL = UBound(mCabLinhas(c)) + 1
        If nL > maxL Then maxL = nL
    Next c
    mAltCab = maxL * LH_CAB + 2 * PAD_CAB
    mAltRotulo = LH_ROTULO + 2 * PAD_ROTULO
    mMetricasProntas = True
End Sub

Private Sub CarregarLarguras(ByVal fonte As Long, ByVal tabela As String)
    Dim partes As Variant, p As Variant, cod As Long, rep As Long, valor As Long, k As Long, pos As Long
    cod = 32
    partes = Split(tabela, ",")
    For Each p In partes
        pos = InStr(p, "*")
        If pos > 0 Then
            valor = CLng(Left$(p, pos - 1))
            rep = CLng(Mid$(p, pos + 1))
        Else
            valor = CLng(p)
            rep = 1
        End If
        For k = 1 To rep
            mLarguras(fonte, cod) = valor
            cod = cod + 1
        Next k
    Next p
    If cod <> 256 Then Err.Raise vbObjectError + 1099, "CarregarLarguras", "Tabela de larguras incompleta (" & cod & ")"
End Sub

' "valor*n" repete o valor n vezes. Ordem: 32-47, 48-57, 58-64, 65-90, 91-96,
' 97-122, 123-127, 128-159, 160-191, 192-223, 224-255.
Private Function LargurasHelvetica() As String
    Dim s As String
    s = "278,278,355,556,556,889,667,191,333,333,389,584,278,333,278,278,"
    s = s & "556*10,"
    s = s & "278,278,584,584,584,556,1015,"
    s = s & "667,667,722,722,667,611,778,722,278,500,667,556,833,722,778,667,778,722,667,611,722,667,944,667,667,611,"
    s = s & "278,278,278,469,556,333,"
    s = s & "556,556,500,556,556,278,556,556,222,222,500,222,833,556,556,556,556,333,500,278,556,500,722,500,500,500,"
    s = s & "334,260,334,584,350,"
    s = s & "556,350,222,556,333,1000,556,556,333,1000,667,333,1000,350,611,350,350,222,222,333,333,350,556,1000,333,1000,500,333,944,350,500,667,"
    s = s & "278,333,556,556,556,556,260,556,333,737,370,556,584,333,737,333,400,584,333,333,333,556,537,278,333,333,365,556,834,834,834,611,"
    s = s & "667*6,1000,722,667*4,278*4,722,722,778*5,584,778,722*4,667,667,611,"
    s = s & "556*6,889,500,556*4,278*4,556,556,556*5,584,611,556*4,500,556,500"
    LargurasHelvetica = s
End Function

Private Function LargurasHelveticaBold() As String
    Dim s As String
    s = "278,333,474,556,556,889,722,238,333,333,389,584,278,333,278,278,"
    s = s & "556*10,"
    s = s & "333,333,584,584,584,611,975,"
    s = s & "722,722,722,722,667,611,778,722,278,556,722,611,833,722,778,667,778,722,667,611,722,667,944,667,667,611,"
    s = s & "333,278,333,584,556,333,"
    s = s & "556,611,556,611,556,333,611,611,278,278,556,278,889,611,611,611,611,389,556,333,611,556,778,556,556,500,"
    s = s & "389,280,389,584,350,"
    s = s & "556,350,278,556,500,1000,556,556,333,1000,667,333,1000,350,611,350,350,278,278,500,500,350,556,1000,333,1000,556,333,944,350,500,667,"
    s = s & "278,333,556,556,556,556,280,556,333,737,370,556,584,333,737,333,400,584,333,333,333,611,556,278,333,333,365,556,834,834,834,611,"
    s = s & "722*6,1000,722,667*4,278*4,722,722,778*5,584,778,722*4,667,667,611,"
    s = s & "556*6,889,556,556*4,278*4,611,611,611*5,584,611,611*4,556,611,556"
    LargurasHelveticaBold = s
End Function

' ==============================================================================
' Dados sintéticos (mesmos de mod_Poc_TabelaHtml e gen_amostra_html.py)
' ==============================================================================
Private Function DadosSinteticos() As Collection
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

    Set DadosSinteticos = grupos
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
' Adapter: pasta, gravação e abertura (únicas partes que tocam o disco)
' ==============================================================================
Private Function PastaSaida() As String
    #If Mac Then
        PastaSaida = Environ("HOME") & "/NanoCoresPocPdf"
    #Else
        PastaSaida = Environ$("TEMP") & "\NanoCoresPocPdf"
    #End If
    GarantirPasta PastaSaida
End Function

Private Sub GarantirPasta(ByVal pasta As String)
    If Len(Dir(pasta, vbDirectory)) = 0 Then MkDir pasta
End Sub

Private Sub GravarBytes(ByVal caminho As String, ByRef bytes() As Byte)
    #If Mac Then
        Dim f As Integer
        If Len(Dir(caminho)) > 0 Then Kill caminho
        f = FreeFile
        Open caminho For Binary Access Write As #f
        Put #f, , bytes
        Close #f
    #Else
        Dim st As Object
        Set st = CreateObject("ADODB.Stream")
        st.Type = 1                 ' adTypeBinary
        st.Open
        st.Write bytes
        st.SaveToFile caminho, 2    ' adSaveCreateOverWrite
        st.Close
    #End If
End Sub

Private Sub AbrirArquivo(ByVal caminho As String)
    #If Mac Then
    #Else
        On Error Resume Next
        CreateObject("Shell.Application").ShellExecute caminho
    #End If
End Sub

' ==============================================================================
' Texto auxiliar
' ==============================================================================
Private Function NomeBase() As String
    NomeBase = Txt("PR - DEMAIS REGI&Otilde;ES - CIF - 1002_") & Format$(Date, "ddmmyyyy")
End Function

Private Function TextoRodapeRegime() As String
    TextoRodapeRegime = Txt("Pre&ccedil;os com ICMS incluso &middot; IPI e ICMS-ST por fora")
End Function

Private Function Ms(ByVal segundos As Double) As String
    Ms = Format$(segundos * 1000, "0") & " ms"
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
