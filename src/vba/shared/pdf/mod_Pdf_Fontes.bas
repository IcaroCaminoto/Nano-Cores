Attribute VB_Name = "mod_Pdf_Fontes"
' ==============================================================================
' Módulo: mod_Pdf_Fontes                                 [spec-008, Module 1]
' Camada: serviço PURO e compartilhado (pronto para DLL, spec-013). Zero objetos
'         do Excel e zero MsgBox; usa apenas ADODB.Stream para ler e gravar bytes.
' Finalidade: utilidades de texto e arquivo para quem escreve PDF byte a byte
'             (cls_PdfDocumento e os layouts que o usam):
'   - larguras AFM de Helvetica e Helvetica-Bold (códigos 32 a 255 da
'     WinAnsiEncoding), carregadas uma vez por sessão (cache de módulo);
'   - conversão para WinAnsi, medida, quebra de linhas e ajuste de fonte;
'   - números e strings no formato do PDF;
'   - gravação dos bytes em arquivo e leitura de JPEG (logotipo).
' Origem: reorganizado de tests/poc/tabela_html/mod_Poc_TabelaPdf.bas (prova
'         aprovada no Windows). Novos em relação à prova: quebra por caracteres
'         de palavra maior que a largura, Pdf_TamanhoQueCabe (RF-13),
'         Pdf_LerJpeg e Pdf_AnalisarJpeg.
' Erros (vbObjectError + n): 1021 tabela de larguras inválida; 1031 arquivo de
'         saída aberto ou bloqueado; 1032 outra falha de gravação.
' Encoding: Windows-1252 + CRLF; nenhum literal acentuado em código (ChrW).
' ==============================================================================
Option Explicit

Public Const PDF_FONTE_NORMAL As Long = 0
Public Const PDF_FONTE_NEGRITO As Long = 1

Private Const ORIGEM As String = "mod_Pdf_Fontes"
Private Const PRIMEIRO_CODIGO As Long = 32
Private Const QTD_LARGURAS As Long = 224          ' códigos 32 a 255

Private Const ERR_LARGURAS As Long = 1021
Private Const ERR_ARQUIVO_BLOQUEADO As Long = 1031
Private Const ERR_GRAVACAO As Long = 1032

Private Const AD_TIPO_BINARIO As Long = 1         ' adTypeBinary
Private Const AD_SOBRESCREVER As Long = 2         ' adSaveCreateOverWrite

' Larguras em 1/1000 do tamanho da fonte, por fonte (0 normal, 1 negrito) e código WinAnsi
Private mLarguras(0 To 1, 0 To 255) As Long
Private mLargurasProntas As Boolean

' ==============================================================================
' Texto
' ==============================================================================
' Converte para a codificação WinAnsi: 1 caractere = 1 byte, código 0 a 255.
' Tabulação e quebras de linha viram espaço; o que não existe na WinAnsi vira "?".
' Recebe texto Unicode comum (não converter duas vezes: os códigos 128 a 159 já
' convertidos viram "?").
Public Function Pdf_W1252(ByVal s As String) As String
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
    Pdf_W1252 = r
End Function

' Largura, em pontos, de um texto já em WinAnsi
Public Function Pdf_LarguraTexto(ByVal s As String, ByVal fonte As Long, ByVal tamanho As Double) As Double
    If Len(s) = 0 Then Exit Function
    Pdf_LarguraTexto = SomaUnidades(s, fonte) * tamanho / 1000
End Function

' Quebra por palavras e devolve um Array (base 0) de linhas, cada uma com largura
' até larguraMax. Uma palavra maior que larguraMax é quebrada por caracteres, com
' pelo menos 1 caractere por linha. Texto que cabe inteiro volta como Array(s).
Public Function Pdf_QuebrarLinhas(ByVal s As String, ByVal fonte As Long, ByVal tamanho As Double, _
                                  ByVal larguraMax As Double) As Variant
    Dim palavras() As String, k As Long, p As String, linha As String, teste As String
    Dim linhas() As String, n As Long

    If Pdf_LarguraTexto(s, fonte, tamanho) <= larguraMax Then
        Pdf_QuebrarLinhas = Array(s)
        Exit Function
    End If

    ReDim linhas(0 To 7)
    palavras = Split(s, " ")
    For k = 0 To UBound(palavras)
        p = palavras(k)
        If Len(linha) = 0 Then
            teste = p
        Else
            teste = linha & " " & p
        End If
        If Pdf_LarguraTexto(teste, fonte, tamanho) <= larguraMax Then
            linha = teste
        Else
            If Len(linha) > 0 Then AcrescentarLinha linhas, n, linha
            linha = p
            If Pdf_LarguraTexto(p, fonte, tamanho) > larguraMax Then
                linha = QuebrarPalavra(p, fonte, tamanho, larguraMax, linhas, n)
            End If
        End If
    Next k
    AcrescentarLinha linhas, n, linha
    ReDim Preserve linhas(0 To n - 1)
    Pdf_QuebrarLinhas = linhas
End Function

' Tamanho de fonte para o texto caber em larguraMax (RF-13):
'   - o próprio tamanho, se o texto já cabe;
'   - senão, o maior tamanho em passos de 0,1 pt que cabe;
'   - nunca abaixo de minimo. Quem chama emite o aviso W7 quando
'     Pdf_LarguraTexto(s, fonte, resultado) > larguraMax.
Public Function Pdf_TamanhoQueCabe(ByVal s As String, ByVal fonte As Long, ByVal tamanho As Double, _
                                   ByVal larguraMax As Double, ByVal minimo As Double) As Double
    Dim w As Double, t As Double

    w = Pdf_LarguraTexto(s, fonte, tamanho)
    If w <= larguraMax Or w <= 0 Then
        Pdf_TamanhoQueCabe = tamanho
        Exit Function
    End If

    t = Int(tamanho * larguraMax / w * 10) / 10
    ' Defesa contra arredondamento de ponto flutuante na divisa do passo
    If t > minimo Then
        If Pdf_LarguraTexto(s, fonte, t) > larguraMax Then t = Round(t - 0.1, 1)
    End If
    If t < minimo Then t = minimo
    Pdf_TamanhoQueCabe = t
End Function

' Número para o PDF: sempre com ponto decimal, independente da configuração regional
Public Function Pdf_Num(ByVal v As Double) As String
    Pdf_Num = LTrim$(Str$(Round(v, 2)))
End Function

' Escapa \, ( e ) para uma string literal do PDF
Public Function Pdf_Escapar(ByVal s As String) As String
    If InStr(s, "\") > 0 Then s = Replace(s, "\", "\\")
    If InStr(s, "(") > 0 Then s = Replace(s, "(", "\(")
    If InStr(s, ")") > 0 Then s = Replace(s, ")", "\)")
    Pdf_Escapar = s
End Function

' ==============================================================================
' Arquivo
' ==============================================================================
' Grava os bytes de uma vez com ADODB.Stream (aceita caminhos com acento),
' substituindo o arquivo existente.
'   1031: o arquivo de destino está aberto ou bloqueado;
'   1032: qualquer outra falha de gravação (mensagem com o caminho completo).
Public Sub Pdf_GravarBytes(ByVal caminho As String, ByRef bytes() As Byte)
    Dim st As Object, descErro As String

    If ArquivoBloqueado(caminho) Then RaiseBloqueado caminho

    On Error GoTo Falha
    Set st = CreateObject("ADODB.Stream")
    st.Type = AD_TIPO_BINARIO
    st.Open
    st.Write bytes
    st.SaveToFile caminho, AD_SOBRESCREVER
    st.Close
    Set st = Nothing
    Exit Sub

Falha:
    descErro = Err.Description
    On Error Resume Next
    st.Close
    Set st = Nothing
    On Error GoTo 0
    If ArquivoBloqueado(caminho) Then RaiseBloqueado caminho
    Err.Raise vbObjectError + ERR_GRAVACAO, ORIGEM, _
              "Falha ao gravar o arquivo " & caminho & " (" & descErro & ")."
End Sub

' Lê um JPEG e devolve os bytes (Byte() dentro do Variant), com a largura e a
' altura em pixels lidas do marcador SOF0 ou SOF2. Arquivo ausente, vazio ou que
' não seja um JPEG suportado devolve Empty, com largura e altura 0 (W8 no layout).
Public Function Pdf_LerJpeg(ByVal caminho As String, ByRef outLarguraPx As Long, _
                            ByRef outAlturaPx As Long) As Variant
    Dim dados As Variant, b() As Byte, comp As Long, adobe As Boolean

    outLarguraPx = 0
    outAlturaPx = 0
    Pdf_LerJpeg = Empty

    dados = LerArquivoBinario(caminho)
    If VarType(dados) <> (vbArray Or vbByte) Then Exit Function
    b = dados
    If Not Pdf_AnalisarJpeg(b, outLarguraPx, outAlturaPx, comp, adobe) Then
        outLarguraPx = 0
        outAlturaPx = 0
        Exit Function
    End If
    Pdf_LerJpeg = dados
End Function

' Percorre os segmentos do JPEG até o marcador SOF. Aceita SOF0 (baseline) e
' SOF2 (progressivo) com 8 bits e 1, 3 ou 4 componentes, que o filtro DCTDecode
' do PDF lê sem recompressão. outAdobe indica o segmento APP14 "Adobe" (um JPEG
' CMYK com ele tem os valores invertidos). Usada por Pdf_LerJpeg e por
' cls_PdfDocumento.Imagem.
Public Function Pdf_AnalisarJpeg(ByRef bytes() As Byte, ByRef outLarguraPx As Long, ByRef outAlturaPx As Long, _
                                 ByRef outComponentes As Long, ByRef outAdobe As Boolean) As Boolean
    Dim n As Long, i As Long, marcador As Long, tamSeg As Long

    outLarguraPx = 0: outAlturaPx = 0: outComponentes = 0: outAdobe = False
    n = UBound(bytes) - LBound(bytes) + 1
    If LBound(bytes) <> 0 Or n < 4 Then Exit Function
    If bytes(0) <> &HFF Or bytes(1) <> &HD8 Then Exit Function

    i = 2
    Do While i < n
        If bytes(i) <> &HFF Then Exit Function
        Do                                          ' pula bytes de preenchimento &HFF
            i = i + 1
            If i >= n Then Exit Function
        Loop While bytes(i) = &HFF
        marcador = bytes(i)
        i = i + 1

        Select Case marcador
            Case &H1, &HD0 To &HD8                  ' marcadores sem comprimento
            Case &HD9, &HDA                         ' fim da imagem ou dados antes do SOF
                Exit Function
            Case Else
                If i + 1 >= n Then Exit Function
                tamSeg = CLng(bytes(i)) * 256 + bytes(i + 1)
                If tamSeg < 2 Or i + tamSeg > n Then Exit Function

                Select Case marcador
                    Case &HC0, &HC2                 ' SOF0 / SOF2
                        If tamSeg < 8 Then Exit Function
                        If bytes(i + 2) <> 8 Then Exit Function
                        outAlturaPx = CLng(bytes(i + 3)) * 256 + bytes(i + 4)
                        outLarguraPx = CLng(bytes(i + 5)) * 256 + bytes(i + 6)
                        outComponentes = bytes(i + 7)
                        If outLarguraPx > 0 And outAlturaPx > 0 And _
                           (outComponentes = 1 Or outComponentes = 3 Or outComponentes = 4) Then
                            Pdf_AnalisarJpeg = True
                        Else
                            outLarguraPx = 0: outAlturaPx = 0: outComponentes = 0
                        End If
                        Exit Function
                    Case &HC1, &HC3, &HC5 To &HC7, &HC9 To &HCB, &HCD To &HCF
                        Exit Function               ' outros SOF: não suportados
                    Case &HEE                       ' APP14
                        If tamSeg >= 7 Then
                            If bytes(i + 2) = 65 And bytes(i + 3) = 100 And bytes(i + 4) = 111 And _
                               bytes(i + 5) = 98 And bytes(i + 6) = 101 Then outAdobe = True   ' "Adobe"
                        End If
                End Select
                i = i + tamSeg
        End Select
    Loop
End Function

' ==============================================================================
' Auxiliares privados
' ==============================================================================
' Soma das larguras (unidades de 1/1000) de um texto em WinAnsi. O byte baixo de
' cada caractere UTF-16 é o código WinAnsi (equivale a AscW(c) And 255).
Private Function SomaUnidades(ByVal s As String, ByVal fonte As Long) As Long
    Dim u() As Byte, i As Long, soma As Long
    If Not mLargurasProntas Then CarregarTabelas
    u = s
    For i = 0 To UBound(u) Step 2
        soma = soma + mLarguras(fonte, u(i))
    Next i
    SomaUnidades = soma
End Function

' Quebra uma palavra larga por caracteres: acrescenta os pedaços cheios em linhas
' e devolve o último pedaço, que continua aberto para as palavras seguintes.
Private Function QuebrarPalavra(ByVal palavra As String, ByVal fonte As Long, ByVal tamanho As Double, _
                                ByVal larguraMax As Double, ByRef linhas() As String, ByRef n As Long) As String
    Dim u() As Byte, i As Long, pos As Long, ini As Long, somaU As Long, wc As Long

    u = palavra
    ini = 1
    For i = 0 To UBound(u) Step 2
        wc = mLarguras(fonte, u(i))
        pos = i \ 2 + 1
        If pos > ini Then
            If (somaU + wc) * tamanho / 1000 > larguraMax Then
                AcrescentarLinha linhas, n, Mid$(palavra, ini, pos - ini)
                ini = pos
                somaU = 0
            End If
        End If
        somaU = somaU + wc
    Next i
    QuebrarPalavra = Mid$(palavra, ini)
End Function

Private Sub AcrescentarLinha(ByRef linhas() As String, ByRef n As Long, ByVal linha As String)
    If n > UBound(linhas) Then ReDim Preserve linhas(0 To 2 * n + 1)
    linhas(n) = linha
    n = n + 1
End Sub

Private Sub CarregarTabelas()
    CarregarLarguras PDF_FONTE_NORMAL, LargurasHelvetica()
    CarregarLarguras PDF_FONTE_NEGRITO, LargurasHelveticaBold()
    mLargurasProntas = True
End Sub

' "valor*n" repete o valor n vezes. A tabela precisa ter exatamente 224 valores
' (códigos 32 a 255); senão, erro 1021 e o cache não é marcado como pronto.
Private Sub CarregarLarguras(ByVal fonte As Long, ByVal tabela As String)
    Dim partes() As String, k As Long, pos As Long, rep As Long, valor As Long, j As Long
    Dim valores(0 To QTD_LARGURAS - 1) As Long, qtd As Long

    partes = Split(tabela, ",")
    For k = 0 To UBound(partes)
        pos = InStr(partes(k), "*")
        If pos > 0 Then
            valor = CLng(Left$(partes(k), pos - 1))
            rep = CLng(Mid$(partes(k), pos + 1))
        Else
            valor = CLng(partes(k))
            rep = 1
        End If
        For j = 1 To rep
            If qtd >= QTD_LARGURAS Then RaiseLarguras fonte, qtd + 1
            valores(qtd) = valor
            qtd = qtd + 1
        Next j
    Next k
    If qtd <> QTD_LARGURAS Then RaiseLarguras fonte, qtd

    For j = 0 To QTD_LARGURAS - 1
        mLarguras(fonte, PRIMEIRO_CODIGO + j) = valores(j)
    Next j
End Sub

Private Sub RaiseLarguras(ByVal fonte As Long, ByVal qtd As Long)
    Err.Raise vbObjectError + ERR_LARGURAS, ORIGEM, _
              "Tabela de larguras da fonte " & fonte & " inv" & ChrW(225) & "lida: " & _
              IIf(qtd > QTD_LARGURAS, "mais de " & QTD_LARGURAS, CStr(qtd)) & _
              " valores (esperado " & QTD_LARGURAS & ")."
End Sub

Private Sub RaiseBloqueado(ByVal caminho As String)
    Err.Raise vbObjectError + ERR_ARQUIVO_BLOQUEADO, ORIGEM, _
              "Feche o arquivo " & NomeDoArquivo(caminho) & " antes de gerar a tabela novamente."
End Sub

Private Function NomeDoArquivo(ByVal caminho As String) As String
    Dim p As Long
    p = InStrRev(caminho, "\")
    If InStrRev(caminho, "/") > p Then p = InStrRev(caminho, "/")
    NomeDoArquivo = Mid$(caminho, p + 1)
End Function

' Verdadeiro se o arquivo existe e não pode ser aberto com acesso exclusivo
' (aberto no leitor de PDF, por exemplo). Caminho inválido ou inexistente: Falso.
Private Function ArquivoBloqueado(ByVal caminho As String) As Boolean
    Dim f As Long, existe As Boolean

    On Error GoTo NaoExiste
    existe = (Len(Dir$(caminho, vbNormal Or vbReadOnly Or vbHidden Or vbSystem)) > 0)
    On Error GoTo 0
    If Not existe Then Exit Function

    On Error GoTo Bloqueado
    f = FreeFile
    Open caminho For Binary Access Read Write Lock Read Write As #f
    Close #f
    Exit Function

Bloqueado:
    ArquivoBloqueado = True
    Exit Function
NaoExiste:
    ArquivoBloqueado = False
End Function

' Bytes de um arquivo (Byte() dentro do Variant) ou Empty se não puder ser lido
Private Function LerArquivoBinario(ByVal caminho As String) As Variant
    Dim st As Object

    If Len(caminho) = 0 Then Exit Function
    On Error GoTo Falha
    Set st = CreateObject("ADODB.Stream")
    st.Type = AD_TIPO_BINARIO
    st.Open
    st.LoadFromFile caminho
    If st.Size > 0 Then LerArquivoBinario = st.Read
    st.Close
    Set st = Nothing
    Exit Function

Falha:
    LerArquivoBinario = Empty
    On Error Resume Next
    st.Close
    Set st = Nothing
End Function

' ==============================================================================
' Larguras AFM (unidades de 1/1000 do tamanho), códigos 32 a 255 da WinAnsi.
' Copiadas da implementação de referência. Ordem: 32-47, 48-57, 58-64, 65-90,
' 91-96, 97-122, 123-127, 128-159, 160-191, 192-223, 224-255.
' ==============================================================================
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
