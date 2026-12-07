Attribute VB_Name = "tst_PriceList_ContractTests"
' ==============================================================================
' Módulo de Testes: tst_PriceList_ContractTests                      [spec-008]
' Finalidade: Auditoria dos contratos da spec-008 (tabela de preços em PDF),
'             conforme a skill code-spec-validator.
'   - RunPdfCoreContractTests : Step 2, núcleo de PDF (mod_Pdf_Fontes e
'                               cls_PdfDocumento). Em memória; os únicos
'                               arquivos tocados ficam em %TEMP%\
'                               NanoCores_tst_Pdf e são apagados no fim.
'                               Não toca planilhas nem o estado do Application.
' Execução: Editor VBA > Janela Imediata (Ctrl+G) > RunPdfCoreContractTests
' Observação: os auxiliares de asserção são Private (não colidem com os de
'             outros módulos de teste). Os Steps seguintes acrescentam aqui os
'             seus pontos de entrada.
' ==============================================================================
Option Explicit

Private Const PASTA_TESTE As String = "NanoCores_tst_Pdf"
Private Const COR_TESTE As String = "0.078 0.259 0.447"
Private Const MODELO_RODAPE_TESTE As String = "P{a}gina {p} de {n}"   ' {a} vira á em RodapeDireitaTeste
Private Const LARGURA_COL_PRECO As Double = 41.59                   ' (527,24 x 9,5%) - 2 x 4,25
Private Const JPEG_LARGURA As Long = 16
Private Const JPEG_ALTURA As Long = 8
Private Const JPEG_BYTES As Long = 662

Private m_Total As Long
Private m_Passou As Long
Private m_Falhou As Long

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
    If CStr(obtido) = CStr(esperado) Then
        m_Passou = m_Passou + 1
        Debug.Print " [PASS] " & nomeTeste
    Else
        m_Falhou = m_Falhou + 1
        Debug.Print "![FAIL] " & nomeTeste & " | Esperado: [" & esperado & "] obtido: [" & obtido & "]"
    End If
End Sub

Private Sub VerificarAprox(ByVal obtido As Double, ByVal esperado As Double, ByVal nomeTeste As String)
    m_Total = m_Total + 1
    If Abs(obtido - esperado) <= 0.0001 Then
        m_Passou = m_Passou + 1
        Debug.Print " [PASS] " & nomeTeste
    Else
        m_Falhou = m_Falhou + 1
        Debug.Print "![FAIL] " & nomeTeste & " | Esperado ~[" & esperado & "] obtido: [" & obtido & "]"
    End If
End Sub

Private Sub Resumo(ByVal titulo As String)
    Debug.Print "=========================================================="
    Debug.Print titulo & ": " & m_Total & " asser" & ChrW(231) & ChrW(245) & "es | Aprovadas: " & m_Passou & " | Falhas: " & m_Falhou
    Debug.Print "=========================================================="
    If m_Falhou > 0 Then
        Err.Raise vbObjectError + 999, "tst_PriceList_ContractTests", _
                  "Uma ou mais assercoes contratuais da SPEC-008 falharam."
    End If
End Sub

' ==============================================================================
' Ponto de entrada: núcleo de PDF (Step 2)
' ==============================================================================
Public Sub RunPdfCoreContractTests()
    Zerar
    Debug.Print "--- AUDITORIA DE CONTRATOS (SPEC-008 / STEP 2: NUCLEO DE PDF) ---"

    Test_Larguras_Carga
    Test_W1252_Escapar_Num
    Test_QuebrarLinhas
    Test_TamanhoQueCabe
    Test_Criterio8_Documento1Pagina
    Test_Criterio8_Documento3PaginasComImagem
    Test_Criterio11_Determinismo
    Test_TextoEspecial_NoConteudo
    Test_DocumentoVazio
    Test_Jpeg_Leitura
    Test_GravarBytes_Erros

    LimparPastaTeste
    Resumo "SPEC-008 / Step 2"
End Sub

' ------------------------------------------------------------------------------
' Larguras (carga das 224 posições; 1021 é a defesa da carga)
' ------------------------------------------------------------------------------
Private Sub Test_Larguras_Carga()
    VerificarAprox Pdf_LarguraTexto("A", PDF_FONTE_NORMAL, 1000), 667, "Helvetica 'A' = 667"
    VerificarAprox Pdf_LarguraTexto("A", PDF_FONTE_NEGRITO, 1000), 722, "Helvetica-Bold 'A' = 722"
    VerificarAprox Pdf_LarguraTexto(" ", PDF_FONTE_NORMAL, 1000), 278, "Helvetica espaco (32) = 278"
    VerificarAprox Pdf_LarguraTexto(ChrW(255), PDF_FONTE_NORMAL, 1000), 500, "Helvetica ultimo codigo (255) = 500"
    VerificarAprox Pdf_LarguraTexto(ChrW(233), PDF_FONTE_NORMAL, 1000), 556, "Helvetica e-agudo (233) = 556"
    VerificarAprox Pdf_LarguraTexto(Pdf_W1252(ChrW(8212)), PDF_FONTE_NORMAL, 1000), 1000, "Travessao (WinAnsi 151) = 1000"
    VerificarAprox Pdf_LarguraTexto("R$ 12.345,67", PDF_FONTE_NORMAL, 8), 48.032, "Largura de 'R$ 12.345,67' a 8 pt"
    VerificarAprox Pdf_LarguraTexto("", PDF_FONTE_NORMAL, 8), 0, "Largura de texto vazio = 0"
End Sub

' ------------------------------------------------------------------------------
' WinAnsi, escape e números
' ------------------------------------------------------------------------------
Private Sub Test_W1252_Escapar_Num()
    VerificarIgual AscW(Pdf_W1252(ChrW(8212))), 151, "W1252: travessao vira 151"
    VerificarIgual AscW(Pdf_W1252(ChrW(183))), 183, "W1252: ponto medio fica 183"
    VerificarIgual AscW(Pdf_W1252(ChrW(8364))), 128, "W1252: euro vira 128"
    VerificarIgual Pdf_W1252("a" & vbTab & "b" & vbCrLf & "c"), "a b  c", "W1252: tab e quebras viram espaco"
    VerificarIgual Pdf_W1252(ChrW(&H4E2D)), "?", "W1252: fora da WinAnsi vira ?"
    VerificarIgual Pdf_W1252("P" & ChrW(225) & "gina"), "P" & ChrW(225) & "gina", "W1252: acento Latin-1 preservado"

    VerificarIgual Pdf_Escapar("a(b)c\d"), "a\(b\)c\\d", "Escapar: \ ( )"
    VerificarIgual Pdf_Escapar("sem nada"), "sem nada", "Escapar: texto sem especiais nao muda"

    VerificarIgual Pdf_Num(595.28), "595.28", "Num: 595.28"
    VerificarIgual Pdf_Num(10), "10", "Num: inteiro"
    VerificarIgual Pdf_Num(2.5), "2.5", "Num: ponto decimal"
    VerificarIgual Pdf_Num(-3.25), "-3.25", "Num: negativo"
    VerificarIgual Pdf_Num(0.004), "0", "Num: arredonda para 2 casas"
End Sub

' ------------------------------------------------------------------------------
' Quebra de linhas (RF-13): por palavras; palavra longa por caracteres
' ------------------------------------------------------------------------------
Private Sub Test_QuebrarLinhas()
    Dim linhas As Variant, palavra As String, i As Long, todasCabem As Boolean, juntas As String

    linhas = Pdf_QuebrarLinhas("CURTO", PDF_FONTE_NORMAL, 8, 100)
    VerificarIgual UBound(linhas), 0, "Quebra: texto que cabe fica em 1 linha"
    VerificarIgual linhas(0), "CURTO", "Quebra: texto que cabe volta igual"

    ' "AAAA BBBB CCCC" a 10 pt: cada palavra tem de 26,7 a 28,9 pt; duas juntas, mais de 56 pt
    linhas = Pdf_QuebrarLinhas("AAAA BBBB CCCC", PDF_FONTE_NORMAL, 10, 40)
    VerificarIgual UBound(linhas) + 1, 3, "Quebra por palavras: 3 linhas"
    VerificarIgual Join(linhas, " "), "AAAA BBBB CCCC", "Quebra por palavras: nada se perde"

    ' Palavra de 20 'A' (5,336 pt cada a 8 pt) numa largura de 30 pt: 5 por linha
    palavra = String$(20, "A")
    linhas = Pdf_QuebrarLinhas(palavra, PDF_FONTE_NORMAL, 8, 30)
    VerificarIgual UBound(linhas) + 1, 4, "Palavra longa: quebrada em 4 linhas"
    VerificarIgual Join(linhas, ""), palavra, "Palavra longa: os caracteres se mantem"
    todasCabem = True
    For i = 0 To UBound(linhas)
        If Pdf_LarguraTexto(CStr(linhas(i)), PDF_FONTE_NORMAL, 8) > 30 Then todasCabem = False
    Next i
    Verificar todasCabem, "Palavra longa: toda linha cabe na largura"

    ' Palavra longa (22 'A') no meio da frase: o resto dela ("AA") continua com a palavra seguinte
    palavra = String$(22, "A")
    linhas = Pdf_QuebrarLinhas("COPO " & palavra & " PP", PDF_FONTE_NORMAL, 8, 30)
    todasCabem = True
    juntas = vbNullString
    For i = 0 To UBound(linhas)
        If Pdf_LarguraTexto(CStr(linhas(i)), PDF_FONTE_NORMAL, 8) > 30 Then todasCabem = False
        juntas = juntas & linhas(i)
    Next i
    Verificar todasCabem, "Palavra longa na frase: toda linha cabe"
    VerificarIgual linhas(0), "COPO", "Palavra longa na frase: a palavra anterior fica sozinha"
    VerificarIgual Replace(juntas, " ", ""), "COPO" & palavra & "PP", "Palavra longa na frase: nada se perde"
    VerificarIgual UBound(linhas) + 1, 6, "Palavra longa na frase: 6 linhas"
    VerificarIgual linhas(UBound(linhas)), "AA PP", "Palavra longa na frase: o resto continua com a seguinte"

    ' Largura menor que um caractere: 1 caractere por linha, sem laco infinito
    linhas = Pdf_QuebrarLinhas("WWW", PDF_FONTE_NORMAL, 8, 1)
    VerificarIgual UBound(linhas) + 1, 3, "Largura minuscula: 1 caractere por linha"
End Sub

' ------------------------------------------------------------------------------
' Redução de fonte (RF-13, Critério 2)
' ------------------------------------------------------------------------------
Private Sub Test_TamanhoQueCabe()
    Dim t As Double, s As String

    s = "R$ 12.345,67"
    t = Pdf_TamanhoQueCabe(s, PDF_FONTE_NORMAL, 8, LARGURA_COL_PRECO, 6)
    Verificar t < 8 And t >= 6, "R$ 12.345,67 na coluna de preco: fonte reduzida entre 6 e 8 pt (" & t & ")"
    Verificar Pdf_LarguraTexto(s, PDF_FONTE_NORMAL, t) <= LARGURA_COL_PRECO, "R$ 12.345,67 reduzido cabe na coluna"
    Verificar Pdf_LarguraTexto(s, PDF_FONTE_NORMAL, t + 0.1) > LARGURA_COL_PRECO, "R$ 12.345,67: maior tamanho em passos de 0,1 pt"
    VerificarAprox t, 6.9, "R$ 12.345,67: 6,9 pt"

    VerificarAprox Pdf_TamanhoQueCabe("R$ 1,00", PDF_FONTE_NORMAL, 8, LARGURA_COL_PRECO, 6), 8, "Texto que cabe mantem o tamanho"
    VerificarAprox Pdf_TamanhoQueCabe("", PDF_FONTE_NORMAL, 8, LARGURA_COL_PRECO, 6), 8, "Texto vazio mantem o tamanho"

    s = "R$ 123.456.789.012,34"
    t = Pdf_TamanhoQueCabe(s, PDF_FONTE_NORMAL, 8, LARGURA_COL_PRECO, 6)
    VerificarAprox t, 6, "Texto que nao cabe nem a 6 pt: volta o minimo"
    Verificar Pdf_LarguraTexto(s, PDF_FONTE_NORMAL, t) > LARGURA_COL_PRECO, "Texto que nao cabe a 6 pt: condicao do W7"
End Sub

' ------------------------------------------------------------------------------
' Critério 8: PDF válido (1 página)
' ------------------------------------------------------------------------------
Private Sub Test_Criterio8_Documento1Pagina()
    Dim doc As cls_PdfDocumento, pdf() As Byte, s As String, qtdObj As Long

    Set doc = MontarDocumentoTeste(1, Empty)
    VerificarIgual doc.QtdPaginas, 1, "Doc 1 pagina: QtdPaginas = 1"
    pdf = doc.Finalizar(RodapeEsquerdaTeste(), RodapeDireitaTeste())
    s = TextoDosBytes(pdf)

    VerificarIgual ValidarEstruturaPdf(pdf, qtdObj), "", "Criterio 8 (1 pagina): xref, startxref e streams"
    VerificarIgual qtdObj, 6, "Doc 1 pagina: 6 objetos (4 fixos + pagina + conteudo)"
    VerificarIgual ContarOcorrencias(s, "/Type /Page "), 1, "Doc 1 pagina: 1 objeto /Page"
    Verificar InStr(s, "/Count 1 >>") > 0, "Doc 1 pagina: /Count 1"
    Verificar InStr(s, "(P" & ChrW(225) & "gina 1 de 1) Tj") > 0, "Doc 1 pagina: rodape 'Pagina 1 de 1'"
    Verificar InStr(s, "/XObject") = 0, "Doc 1 pagina sem imagem: nenhum /XObject"
    Verificar InStr(s, "/CreationDate") = 0 And InStr(s, "/ID") = 0, "Sem data de criacao nem identificador"
End Sub

' ------------------------------------------------------------------------------
' Critério 8: PDF válido (3 páginas, com o JPEG nas páginas 1 e 3)
' ------------------------------------------------------------------------------
Private Sub Test_Criterio8_Documento3PaginasComImagem()
    Dim doc As cls_PdfDocumento, pdf() As Byte, s As String, qtdObj As Long
    Dim jpeg() As Byte, marca As String, p As Long

    jpeg = JpegDeTeste()
    Set doc = MontarDocumentoTeste(3, jpeg)
    VerificarIgual doc.QtdPaginas, 3, "Doc 3 paginas: QtdPaginas = 3"
    pdf = doc.Finalizar(RodapeEsquerdaTeste(), RodapeDireitaTeste())
    s = TextoDosBytes(pdf)

    VerificarIgual ValidarEstruturaPdf(pdf, qtdObj), "", "Criterio 8 (3 paginas + imagem): xref, startxref e streams"
    VerificarIgual qtdObj, 11, "Doc 3 paginas: 11 objetos (4 fixos + 3 x 2 + 1 imagem)"
    VerificarIgual ContarOcorrencias(s, "/Type /Page "), 3, "Doc 3 paginas: 3 objetos /Page"
    Verificar InStr(s, "/Kids [5 0 R 7 0 R 9 0 R ] /Count 3 >>") > 0, "Doc 3 paginas: /Kids e /Count"
    Verificar InStr(s, "(P" & ChrW(225) & "gina 2 de 3) Tj") > 0 And InStr(s, "(P" & ChrW(225) & "gina 3 de 3) Tj") > 0, _
              "Doc 3 paginas: {p} e {n} trocados em cada pagina"
    Verificar InStr(s, "{p}") = 0 And InStr(s, "{n}") = 0, "Doc 3 paginas: nenhum marcador sobrando"

    ' Imagem: 1 XObject para o mesmo JPEG desenhado 2 vezes, recurso só nas páginas que o usam
    VerificarIgual ContarOcorrencias(s, "/Subtype /Image"), 1, "Imagem repetida: um unico XObject"
    VerificarIgual ContarOcorrencias(s, "/XObject << /Im1 11 0 R >>"), 2, "Recurso /XObject nas paginas 1 e 3"
    Verificar InStr(ObjetoDoPdf(s, 7), "/XObject") = 0, "Pagina 2 (objeto 7) sem /XObject"
    Verificar InStr(s, "/Width 16 /Height 8 /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length " & _
                       JPEG_BYTES & " >>") > 0, "XObject /DCTDecode com largura, altura e tamanho do JPEG"
    Verificar InStr(s, " cm /Im1 Do Q") > 0, "Imagem desenhada com cm e Do"
    marca = "/Length " & JPEG_BYTES & " >>" & vbLf & "stream" & vbLf
    p = InStr(s, marca)
    Verificar p > 0, "Stream da imagem encontrado"
    If p > 0 Then
        Verificar Mid$(s, p + Len(marca), JPEG_BYTES) = TextoDosBytes(jpeg), "Bytes do JPEG copiados sem recompressao"
    End If
End Sub

' ------------------------------------------------------------------------------
' Critério 11: as mesmas entradas geram os mesmos bytes
' ------------------------------------------------------------------------------
Private Sub Test_Criterio11_Determinismo()
    Dim doc1 As cls_PdfDocumento, doc2 As cls_PdfDocumento
    Dim a() As Byte, b() As Byte, c() As Byte

    Set doc1 = MontarDocumentoTeste(3, JpegDeTeste())
    Set doc2 = MontarDocumentoTeste(3, JpegDeTeste())
    a = doc1.Finalizar(RodapeEsquerdaTeste(), RodapeDireitaTeste())
    b = doc2.Finalizar(RodapeEsquerdaTeste(), RodapeDireitaTeste())
    c = doc1.Finalizar(RodapeEsquerdaTeste(), RodapeDireitaTeste())
    Verificar BytesIguais(a, b), "Criterio 11: dois documentos iguais geram bytes identicos"
    Verificar BytesIguais(a, c), "Criterio 11: Finalizar de novo gera os mesmos bytes"
End Sub

' ------------------------------------------------------------------------------
' Texto com ( ) \ acentos — e ·, escapado e em WinAnsi no conteúdo
' ------------------------------------------------------------------------------
Private Sub Test_TextoEspecial_NoConteudo()
    Dim doc As New cls_PdfDocumento, s As String, esperado As String

    doc.Texto 40, 100, PDF_FONTE_NORMAL, 10, COR_TESTE, Pdf_W1252(TextoEspecial())
    s = TextoDosBytes(doc.Finalizar("", ""))
    esperado = "(Pre" & ChrW(231) & "o \(base\) \\ caixa " & ChrW(151) & " R$ 1,00 " & ChrW(183) & " " & _
               ChrW(193) & "GUA SANIT" & ChrW(193) & "RIA) Tj"
    Verificar InStr(s, esperado) > 0, "Texto especial escapado e em WinAnsi (1 byte por caractere)"
    Verificar InStr(s, "BT /F1 10 Tf " & COR_TESTE & " rg 40 741.89 Td (") > 0, "Texto: fonte, cor e posicao de cima para baixo"
    VerificarIgual doc.QtdPaginas, 1, "Primeira primitiva cria a pagina 1"
End Sub

' ------------------------------------------------------------------------------
' Documento sem nenhuma primitiva: 1 página em branco, válida
' ------------------------------------------------------------------------------
Private Sub Test_DocumentoVazio()
    Dim doc As New cls_PdfDocumento, pdf() As Byte, qtdObj As Long

    VerificarIgual doc.QtdPaginas, 0, "Documento novo: 0 paginas"
    pdf = doc.Finalizar(RodapeEsquerdaTeste(), RodapeDireitaTeste())
    VerificarIgual ValidarEstruturaPdf(pdf, qtdObj), "", "Documento vazio: PDF valido"
    VerificarIgual doc.QtdPaginas, 1, "Documento vazio: Finalizar gera 1 pagina"
End Sub

' ------------------------------------------------------------------------------
' Pdf_LerJpeg: JPEG válido, inválido e ausente
' ------------------------------------------------------------------------------
Private Sub Test_Jpeg_Leitura()
    Dim pasta As String, caminho As String, jpeg() As Byte, lixo() As Byte
    Dim lido As Variant, larg As Long, alt As Long

    pasta = PastaTeste()
    jpeg = JpegDeTeste()
    VerificarIgual UBound(jpeg) + 1, JPEG_BYTES, "Fixture JPEG com " & JPEG_BYTES & " bytes"

    caminho = pasta & "\logo_teste.jpg"
    Pdf_GravarBytes caminho, jpeg
    lido = Pdf_LerJpeg(caminho, larg, alt)
    VerificarIgual VarType(lido), vbArray Or vbByte, "LerJpeg: devolve Byte()"
    VerificarIgual larg & "x" & alt, JPEG_LARGURA & "x" & JPEG_ALTURA, "LerJpeg: dimensoes do SOF0"
    If VarType(lido) = (vbArray Or vbByte) Then
        Verificar TextoDosBytes(lido) = TextoDosBytes(jpeg), "LerJpeg: bytes iguais aos gravados"
    End If

    lixo = BytesDoHex("89504E470D0A1A0A0000000D49484452")   ' cabeçalho de PNG
    caminho = pasta & "\nao_e_jpeg.jpg"
    Pdf_GravarBytes caminho, lixo
    lido = Pdf_LerJpeg(caminho, larg, alt)
    Verificar IsEmpty(lido) And larg = 0 And alt = 0, "LerJpeg: arquivo que nao e JPEG devolve Empty"

    lixo = BytesDoHex(Left$(HexJpegDeTeste(), 40))            ' JPEG truncado antes do SOF
    caminho = pasta & "\truncado.jpg"
    Pdf_GravarBytes caminho, lixo
    lido = Pdf_LerJpeg(caminho, larg, alt)
    Verificar IsEmpty(lido) And larg = 0 And alt = 0, "LerJpeg: JPEG truncado devolve Empty"

    lido = Pdf_LerJpeg(pasta & "\nao_existe.jpg", larg, alt)
    Verificar IsEmpty(lido) And larg = 0 And alt = 0, "LerJpeg: arquivo ausente devolve Empty"
End Sub

' ------------------------------------------------------------------------------
' Pdf_GravarBytes: gravação, 1031 (bloqueado) e 1032 (falha)
' ------------------------------------------------------------------------------
Private Sub Test_GravarBytes_Erros()
    Dim pasta As String, caminho As String, pdf() As Byte, f As Long, erro As Long

    pasta = PastaTeste()
    caminho = pasta & "\documento_teste.pdf"
    pdf = MontarDocumentoTeste(1, Empty).Finalizar(RodapeEsquerdaTeste(), RodapeDireitaTeste())

    Pdf_GravarBytes caminho, pdf
    VerificarIgual FileLen(caminho), UBound(pdf) + 1, "GravarBytes: arquivo com o tamanho dos bytes"
    Pdf_GravarBytes caminho, pdf
    VerificarIgual FileLen(caminho), UBound(pdf) + 1, "GravarBytes: substitui arquivo existente"

    f = FreeFile
    Open caminho For Binary Access Read Write Lock Read Write As #f
    erro = ErroAoGravar(caminho, pdf)
    Close #f
    VerificarIgual erro, vbObjectError + 1031, "GravarBytes: arquivo bloqueado gera 1031"

    erro = ErroAoGravar(pasta & "\pasta_que_nao_existe\x.pdf", pdf)
    VerificarIgual erro, vbObjectError + 1032, "GravarBytes: pasta inexistente gera 1032"
End Sub

' ==============================================================================
' Fixtures
' ==============================================================================
' Documento com nPaginas páginas usando todas as primitivas. Com jpeg (Byte()),
' desenha a imagem na primeira e na última página.
Private Function MontarDocumentoTeste(ByVal nPaginas As Long, ByVal jpeg As Variant) As cls_PdfDocumento
    Dim doc As New cls_PdfDocumento, p As Long, linhas As Variant, i As Long, t As Double, preco As String

    For p = 1 To nPaginas
        doc.NovaPagina
        doc.Retangulo 34.02, 39.69, 527.24, 23.62, COR_TESTE
        doc.Texto 39.69, 55.4, PDF_FONTE_NEGRITO, 9, "1 1 1", Pdf_W1252("GRUPO " & p)
        doc.Linha 34.02, 561.26, 70, 1, "0.725 0.784 0.847"
        doc.Texto 38.27, 85, PDF_FONTE_NORMAL, 8, "0.114 0.153 0.2", Pdf_W1252(TextoEspecial())

        preco = "R$ 12.345,67"
        t = Pdf_TamanhoQueCabe(preco, PDF_FONTE_NORMAL, 8, LARGURA_COL_PRECO, 6)
        doc.Texto 300 - Pdf_LarguraTexto(preco, PDF_FONTE_NORMAL, t), 100, PDF_FONTE_NORMAL, t, "0.114 0.153 0.2", preco

        linhas = Pdf_QuebrarLinhas("COPO " & String$(20, "A") & " PP", PDF_FONTE_NORMAL, 8, 30)
        For i = 0 To UBound(linhas)
            doc.Texto 38.27, 120 + i * 9.6, PDF_FONTE_NORMAL, 8, "0.114 0.153 0.2", CStr(linhas(i))
        Next i

        If VarType(jpeg) = (vbArray Or vbByte) And (p = 1 Or p = nPaginas) Then
            doc.Imagem jpeg, JPEG_LARGURA, JPEG_ALTURA, 450, 160, 102.04, 51.02
        End If
    Next p
    Set MontarDocumentoTeste = doc
End Function

' Preço (base) \ caixa — R$ 1,00 · ÁGUA SANITÁRIA
Private Function TextoEspecial() As String
    TextoEspecial = "Pre" & ChrW(231) & "o (base) \ caixa " & ChrW(8212) & " R$ 1,00 " & ChrW(183) & " " & _
                    ChrW(193) & "GUA SANIT" & ChrW(193) & "RIA"
End Function

' Gióca Indústria & Comércio Ltda
Private Function RodapeEsquerdaTeste() As String
    RodapeEsquerdaTeste = "Gi" & ChrW(243) & "ca Ind" & ChrW(250) & "stria & Com" & ChrW(233) & "rcio Ltda"
End Function

Private Function RodapeDireitaTeste() As String
    RodapeDireitaTeste = Replace(MODELO_RODAPE_TESTE, "{a}", ChrW(225))
End Function

' JPEG baseline (SOF0) 16 x 8, RGB, metade azul e metade laranja, 662 bytes
Private Function JpegDeTeste() As Byte()
    JpegDeTeste = BytesDoHex(HexJpegDeTeste())
End Function

Private Function HexJpegDeTeste() As String
    Dim s As String
    s = "FFD8FFE000104A46494600010100004800480000FFC00011080008001003012200021101031101FFC4001F00000105010101"
    s = s & "01010100000000000000000102030405060708090A0BFFC400B5100002010303020403050504040000017D01020300041105"
    s = s & "122131410613516107227114328191A1082342B1C11552D1F02433627282090A161718191A25262728292A3435363738393A"
    s = s & "434445464748494A535455565758595A636465666768696A737475767778797A838485868788898A92939495969798999AA2"
    s = s & "A3A4A5A6A7A8A9AAB2B3B4B5B6B7B8B9BAC2C3C4C5C6C7C8C9CAD2D3D4D5D6D7D8D9DAE1E2E3E4E5E6E7E8E9EAF1F2F3F4F5"
    s = s & "F6F7F8F9FAFFC4001F0100030101010101010101010000000000000102030405060708090A0BFFC400B51100020102040403"
    s = s & "040705040400010277000102031104052131061241510761711322328108144291A1B1C109233352F0156272D10A162434E1"
    s = s & "25F11718191A262728292A35363738393A434445464748494A535455565758595A636465666768696A737475767778797A82"
    s = s & "838485868788898A92939495969798999AA2A3A4A5A6A7A8A9AAB2B3B4B5B6B7B8B9BAC2C3C4C5C6C7C8C9CAD2D3D4D5D6D7"
    s = s & "D8D9DAE2E3E4E5E6E7E8E9EAF2F3F4F5F6F7F8F9FAFFDB0043000404040404040604040609060606090C090909090C0F0C0C"
    s = s & "0C0C0C0F120F0F0F0F0F0F121212121212121215151515151519191919191C1C1C1C1C1C1C1C1C1CFFDB0043010405050707"
    s = s & "070C07070C1D1410141D1D1D1D1D1D1D1D1D1D1D1D1D1D1D1D1D1D1D1D1D1D1D1D1D1D1D1D1D1D1D1D1D1D1D1D1D1D1D1D1D"
    s = s & "1D1D1D1D1D1D1D1D1DFFDD00040001FFDA000C03010002110311003F00F9CEBECEAF8C6BECEAF93F13BFE613FEDFFF00DB0F"
    s = s & "A8F0EFFE62BFEDCFFDB8FFD9"
    HexJpegDeTeste = s
End Function

' ==============================================================================
' Auxiliares de inspeção do PDF
' ==============================================================================
' Valida a estrutura do PDF (Critério 8). Devolve "" se estiver correta, ou a
' primeira falha encontrada. outQtdObj recebe a quantidade de objetos.
Private Function ValidarEstruturaPdf(ByRef pdf() As Byte, ByRef outQtdObj As Long) As String
    Dim s As String, p As Long, q As Long, posXref As Long, n As Long, i As Long
    Dim ini As Long, entrada As String, desl As Long, esperado As String, falha As String

    outQtdObj = 0
    s = TextoDosBytes(pdf)
    If Left$(s, 9) <> "%PDF-1.4" & vbLf Then ValidarEstruturaPdf = "nao comeca com %PDF-1.4": Exit Function
    If Right$(s, 6) <> "%%EOF" & vbLf Then ValidarEstruturaPdf = "nao termina com %%EOF": Exit Function

    p = InStrRev(s, vbLf & "startxref" & vbLf)
    If p = 0 Then ValidarEstruturaPdf = "sem startxref": Exit Function
    p = p + 11
    q = InStr(p, s, vbLf)
    posXref = CLng(Mid$(s, p, q - p))
    If Mid$(s, posXref + 1, 5) <> "xref" & vbLf Then ValidarEstruturaPdf = "startxref nao aponta para xref": Exit Function

    p = posXref + 6
    q = InStr(p, s, vbLf)
    If Mid$(s, p, 2) <> "0 " Then ValidarEstruturaPdf = "subsecao do xref invalida": Exit Function
    n = CLng(Mid$(s, p + 2, q - p - 2))
    ini = q + 1
    If Mid$(s, ini, 20) <> "0000000000 65535 f " & vbLf Then ValidarEstruturaPdf = "entrada 0 do xref invalida": Exit Function

    For i = 1 To n - 1
        entrada = Mid$(s, ini + 20 * i, 20)
        If Mid$(entrada, 11, 10) <> " 00000 n " & vbLf Then
            ValidarEstruturaPdf = "entrada " & i & " do xref nao tem 20 bytes no formato nnnnnnnnnn 00000 n": Exit Function
        End If
        desl = CLng(Left$(entrada, 10))
        esperado = i & " 0 obj" & vbLf
        If Mid$(s, desl + 1, Len(esperado)) <> esperado Then
            ValidarEstruturaPdf = "deslocamento do objeto " & i & " nao aponta para '" & i & " 0 obj'": Exit Function
        End If
        falha = ValidarStream(s, desl + 1, i)
        If Len(falha) > 0 Then ValidarEstruturaPdf = falha: Exit Function
    Next i

    If Mid$(s, ini + 20 * n, 8) <> "trailer" & vbLf Then ValidarEstruturaPdf = "trailer fora do lugar": Exit Function
    If InStr(ini + 20 * n, s, "<< /Size " & n & " /Root 1 0 R >>") = 0 Then ValidarEstruturaPdf = "/Size do trailer errado": Exit Function
    outQtdObj = n - 1
End Function

' Se o objeto tem stream, confere que /Length bate com os bytes entre
' "stream" + LF e LF + "endstream"
Private Function ValidarStream(ByVal s As String, ByVal iniObj As Long, ByVal numObj As Long) As String
    Dim fimObj As Long, pStream As Long, pLen As Long, q As Long, tamanho As Long

    fimObj = InStr(iniObj, s, vbLf & "endobj" & vbLf)
    If fimObj = 0 Then ValidarStream = "objeto " & numObj & " sem endobj": Exit Function
    pStream = InStr(iniObj, s, ">>" & vbLf & "stream" & vbLf)
    If pStream = 0 Or pStream > fimObj Then Exit Function
    pLen = InStrRev(s, "/Length ", pStream)
    If pLen < iniObj Then ValidarStream = "objeto " & numObj & " com stream sem /Length": Exit Function
    q = InStr(pLen + 8, s, " ")
    tamanho = CLng(Mid$(s, pLen + 8, q - pLen - 8))
    pStream = pStream + 10
    If Mid$(s, pStream + tamanho, 10) <> vbLf & "endstream" Then
        ValidarStream = "objeto " & numObj & ": /Length " & tamanho & " nao bate com o stream"
    End If
End Function

' Texto do objeto n (de "n 0 obj" até "endobj")
Private Function ObjetoDoPdf(ByVal s As String, ByVal n As Long) As String
    Dim p As Long, q As Long
    p = InStr(s, vbLf & n & " 0 obj" & vbLf)
    If p = 0 Then Exit Function
    q = InStr(p, s, vbLf & "endobj" & vbLf)
    ObjetoDoPdf = Mid$(s, p, q - p)
End Function

Private Function ContarOcorrencias(ByVal s As String, ByVal trecho As String) As Long
    Dim p As Long
    p = InStr(1, s, trecho, vbBinaryCompare)
    Do While p > 0
        ContarOcorrencias = ContarOcorrencias + 1
        p = InStr(p + Len(trecho), s, trecho, vbBinaryCompare)
    Loop
End Function

' Bytes para uma string de 1 caractere por byte
Private Function TextoDosBytes(ByVal bytes As Variant) As String
    Dim b() As Byte, u() As Byte, i As Long, n As Long
    b = bytes
    n = UBound(b) - LBound(b) + 1
    If n <= 0 Then Exit Function
    ReDim u(0 To 2 * n - 1)
    For i = 0 To n - 1
        u(2 * i) = b(LBound(b) + i)
    Next i
    TextoDosBytes = u
End Function

Private Function BytesIguais(ByRef a() As Byte, ByRef b() As Byte) As Boolean
    Dim i As Long
    If UBound(a) <> UBound(b) Then Exit Function
    For i = 0 To UBound(a)
        If a(i) <> b(i) Then Exit Function
    Next i
    BytesIguais = True
End Function

Private Function BytesDoHex(ByVal hexa As String) As Byte()
    Dim b() As Byte, i As Long, n As Long
    n = Len(hexa) \ 2
    ReDim b(0 To n - 1)
    For i = 0 To n - 1
        b(i) = CByte(CLng("&H" & Mid$(hexa, 2 * i + 1, 2)))
    Next i
    BytesDoHex = b
End Function

' Número do erro de Pdf_GravarBytes (0 se gravou)
Private Function ErroAoGravar(ByVal caminho As String, ByRef bytes() As Byte) As Long
    On Error Resume Next
    Pdf_GravarBytes caminho, bytes
    ErroAoGravar = Err.Number
    On Error GoTo 0
End Function

' ==============================================================================
' Pasta temporária dos testes
' ==============================================================================
Private Function PastaTeste() As String
    PastaTeste = Environ$("TEMP") & "\" & PASTA_TESTE
    If Len(Dir$(PastaTeste, vbDirectory)) = 0 Then MkDir PastaTeste
End Function

Private Sub LimparPastaTeste()
    Dim pasta As String
    pasta = Environ$("TEMP") & "\" & PASTA_TESTE
    On Error Resume Next
    Kill pasta & "\*.*"
    RmDir pasta
    On Error GoTo 0
End Sub
