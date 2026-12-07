VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cls_PdfDocumento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ==============================================================================
' Módulo de Classe: cls_PdfDocumento                      [spec-008, Module 2]
' Camada: classe PURA e compartilhada (pronta para DLL, spec-013). Zero objetos
'         do Excel e zero MsgBox. Depende de mod_Pdf_Fontes.
' Finalidade: um documento PDF 1.4 em construção, página A4 retrato. Guarda os
'             operadores de cada página e monta o arquivo em bytes. Uma
'             instância por documento: vários documentos no mesmo lote sem
'             estado global.
' Coordenadas: recebidas de cima para baixo, em pontos (o PDF conta de baixo
'              para cima; a conversão é feita aqui).
' Páginas: o documento começa sem páginas. A primeira primitiva cria a página 1
'          se NovaPagina ainda não foi chamada; Finalizar sem nenhuma página
'          gera uma página em branco (só com o rodapé).
' Textos: Texto recebe o texto já em WinAnsi (Pdf_W1252); Finalizar recebe os
'         textos do rodapé em Unicode comum e converte.
' Arquivo (Output Contract 01): 1 Catalog, 2 Pages, 3 Helvetica, 4 Helvetica-
'         Bold, depois página e conteúdo de cada página (5/6, 7/8, ...) e, por
'         último, um XObject /DCTDecode por imagem distinta. Linhas em LF, xref
'         com entradas de 20 bytes, conteúdo sem compressão.
' Determinismo (Critério 11): sem data de criação nem identificador aleatório;
'         as mesmas chamadas geram os mesmos bytes. Finalizar não altera o
'         documento e pode ser chamado de novo com o mesmo resultado.
' Origem: reorganizado de tests/poc/tabela_html/mod_Poc_TabelaPdf.bas; sem
'         imagens, os bytes são os mesmos da prova aprovada.
' ==============================================================================
Option Explicit

Private Const ORIGEM As String = "cls_PdfDocumento"

' ---------- Página A4 e rodapé (pontos; 1 mm = 2,8346 pt) ----------
Private Const PAG_LARG As Double = 595.28
Private Const PAG_ALT As Double = 841.89
Private Const MARG_ESQ As Double = 34.02          ' 12 mm
Private Const MARG_DIR As Double = 34.02          ' 12 mm
Private Const RODAPE_BASE As Double = 21.26       ' linha de base do rodapé, 7,5 mm acima da borda
Private Const FONTE_RODAPE As Double = 7.5
Private Const COR_RODAPE As String = "0.357 0.42 0.486"   ' COR_SUAVE #5B6B7C

Private Const OBJ_FIXOS As Long = 4               ' Catalog, Pages, Helvetica, Helvetica-Bold
Private Const ERR_ARGUMENTO As Long = 5           ' Invalid procedure call or argument

' ---------- Páginas ----------
Private mConteudo() As String     ' 1..mQtdPag: operadores das páginas fechadas (a atual fica em mBuf)
Private mImgDaPag() As String     ' 1..mQtdPag: imagens usadas na página, como "|1||3|"
Private mQtdPag As Long
Private mBuf() As String          ' operadores da página atual
Private mN As Long

' ---------- Imagens (uma entrada por JPEG distinto) ----------
Private mImgDados() As String     ' bytes do JPEG, 1 caractere por byte
Private mImgLarg() As Long
Private mImgAlt() As Long
Private mImgComp() As Long
Private mImgAdobe() As Boolean
Private mQtdImg As Long

Private Sub Class_Initialize()
    ReDim mConteudo(1 To 8)
    ReDim mImgDaPag(1 To 8)
    mQtdPag = 0
    mN = 0
    mQtdImg = 0
End Sub

' ==============================================================================
' Páginas
' ==============================================================================
Public Sub NovaPagina()
    If mQtdPag > 0 Then mConteudo(mQtdPag) = ConteudoAtual()
    mQtdPag = mQtdPag + 1
    If mQtdPag > UBound(mConteudo) Then
        ReDim Preserve mConteudo(1 To 2 * UBound(mConteudo))
        ReDim Preserve mImgDaPag(1 To UBound(mConteudo))
    End If
    mImgDaPag(mQtdPag) = vbNullString
    ReDim mBuf(0 To 1023)
    mN = 0
End Sub

Public Property Get QtdPaginas() As Long
    QtdPaginas = mQtdPag
End Property

' ==============================================================================
' Primitivas de desenho (cor = "r g b", de 0 a 1)
' ==============================================================================
Public Sub Retangulo(ByVal x As Double, ByVal yTopo As Double, ByVal w As Double, ByVal h As Double, ByVal cor As String)
    Emitir cor & " rg " & Pdf_Num(x) & " " & Pdf_Num(PAG_ALT - yTopo - h) & " " & Pdf_Num(w) & " " & Pdf_Num(h) & " re f"
End Sub

Public Sub Linha(ByVal x1 As Double, ByVal x2 As Double, ByVal y As Double, ByVal espessura As Double, ByVal cor As String)
    Emitir Pdf_Num(espessura) & " w " & cor & " RG " & Pdf_Num(x1) & " " & Pdf_Num(PAG_ALT - y) & _
           " m " & Pdf_Num(x2) & " " & Pdf_Num(PAG_ALT - y) & " l S"
End Sub

' fonte: PDF_FONTE_NORMAL ou PDF_FONTE_NEGRITO. Texto vazio não emite nada.
Public Sub Texto(ByVal x As Double, ByVal yBase As Double, ByVal fonte As Long, ByVal tamanho As Double, _
                 ByVal cor As String, ByVal textoWinAnsi As String)
    If Len(textoWinAnsi) = 0 Then Exit Sub
    Emitir OperadorTexto(x, yBase, fonte, tamanho, cor, textoWinAnsi)
End Sub

' Desenha um JPEG (Pdf_LerJpeg) no retângulo x, yTopo, w, h. Os bytes vão para o
' arquivo sem recompressão, num XObject /DCTDecode; o mesmo JPEG desenhado várias
' vezes gera um único XObject. Bytes que não são um JPEG suportado, ou largura e
' altura diferentes das do arquivo, geram o erro 5 (erro de programação: o
' layout deve usar o resultado de Pdf_LerJpeg e omitir a imagem quando Empty).
Public Sub Imagem(ByVal jpegBytes As Variant, ByVal larguraPx As Long, ByVal alturaPx As Long, _
                  ByVal x As Double, ByVal yTopo As Double, ByVal w As Double, ByVal h As Double)
    Dim k As Long

    k = RegistrarImagem(jpegBytes, larguraPx, alturaPx)
    Emitir "q " & Pdf_Num(w) & " 0 0 " & Pdf_Num(h) & " " & Pdf_Num(x) & " " & Pdf_Num(PAG_ALT - yTopo - h) & _
           " cm /Im" & k & " Do Q"
    If InStr(mImgDaPag(mQtdPag), "|" & k & "|") = 0 Then
        mImgDaPag(mQtdPag) = mImgDaPag(mQtdPag) & "|" & k & "|"
    End If
End Sub

' ==============================================================================
' Montagem do arquivo PDF 1.4
' rodapeEsquerda: texto à esquerda, igual em todas as páginas.
' modeloRodapeDireita: texto alinhado à direita; {p} vira o número da página e
'                      {n} o total de páginas (ex.: "Página {p} de {n}").
' Os dois em 7,5 pt, cor suave, na linha de base do rodapé. Texto vazio é omitido.
' ==============================================================================
Public Function Finalizar(ByVal rodapeEsquerda As String, ByVal modeloRodapeDireita As String) As Byte()
    Dim nPag As Long, p As Long, k As Long, i As Long, nObj As Long, pos As Long
    Dim objs() As String, partes() As String, kids() As String, xref() As String
    Dim esquerda As String, direita As String, opsRodape As String, conteudo As String, xobjs As String

    If mQtdPag = 0 Then NovaPagina
    nPag = mQtdPag
    nObj = OBJ_FIXOS + 2 * nPag + mQtdImg
    ReDim objs(1 To nObj)
    ReDim kids(1 To nPag)
    esquerda = Pdf_W1252(rodapeEsquerda)

    For p = 1 To nPag
        kids(p) = (3 + 2 * p) & " 0 R "
    Next p
    objs(1) = "<< /Type /Catalog /Pages 2 0 R >>"
    objs(2) = "<< /Type /Pages /Kids [" & Join(kids, "") & "] /Count " & nPag & " >>"
    objs(3) = "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>"
    objs(4) = "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>"

    For p = 1 To nPag
        ' Rodapé da página p
        direita = Pdf_W1252(Replace(Replace(modeloRodapeDireita, "{p}", CStr(p)), "{n}", CStr(nPag)))
        opsRodape = vbNullString
        If Len(esquerda) > 0 Then
            opsRodape = OperadorTexto(MARG_ESQ, PAG_ALT - RODAPE_BASE, PDF_FONTE_NORMAL, FONTE_RODAPE, COR_RODAPE, esquerda)
        End If
        If Len(direita) > 0 Then
            If Len(opsRodape) > 0 Then opsRodape = opsRodape & vbLf
            opsRodape = opsRodape & OperadorTexto(PAG_LARG - MARG_DIR - Pdf_LarguraTexto(direita, PDF_FONTE_NORMAL, FONTE_RODAPE), _
                                                  PAG_ALT - RODAPE_BASE, PDF_FONTE_NORMAL, FONTE_RODAPE, COR_RODAPE, direita)
        End If
        If p < nPag Then
            conteudo = mConteudo(p) & vbLf & opsRodape
        Else
            conteudo = ConteudoAtual() & vbLf & opsRodape
        End If

        ' Imagens usadas na página
        xobjs = vbNullString
        If Len(mImgDaPag(p)) > 0 Then
            For k = 1 To mQtdImg
                If InStr(mImgDaPag(p), "|" & k & "|") > 0 Then
                    xobjs = xobjs & " /Im" & k & " " & (OBJ_FIXOS + 2 * nPag + k) & " 0 R"
                End If
            Next k
            xobjs = " /XObject <<" & xobjs & " >>"
        End If

        objs(3 + 2 * p) = "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 " & Pdf_Num(PAG_LARG) & " " & Pdf_Num(PAG_ALT) & "]" & _
                          " /Resources << /Font << /F1 3 0 R /F2 4 0 R >>" & xobjs & " >> /Contents " & (4 + 2 * p) & " 0 R >>"
        objs(4 + 2 * p) = "<< /Length " & Len(conteudo) & " >>" & vbLf & "stream" & vbLf & conteudo & vbLf & "endstream"
    Next p

    For k = 1 To mQtdImg
        objs(OBJ_FIXOS + 2 * nPag + k) = "<< /Type /XObject /Subtype /Image /Width " & mImgLarg(k) & _
                                         " /Height " & mImgAlt(k) & " /ColorSpace " & EspacoDeCor(k) & _
                                         " /BitsPerComponent 8" & DecodeDaImagem(k) & " /Filter /DCTDecode" & _
                                         " /Length " & Len(mImgDados(k)) & " >>" & vbLf & _
                                         "stream" & vbLf & mImgDados(k) & vbLf & "endstream"
    Next k

    ' Arquivo: cabeçalho, objetos, xref (entradas de 20 bytes) e trailer
    ReDim partes(0 To nObj + 1)
    ReDim xref(0 To nObj + 3)
    partes(0) = "%PDF-1.4" & vbLf & "%" & ChrW(226) & ChrW(227) & ChrW(207) & ChrW(211) & vbLf
    pos = Len(partes(0))
    xref(0) = "xref"
    xref(1) = "0 " & (nObj + 1)
    xref(2) = "0000000000 65535 f "
    For i = 1 To nObj
        partes(i) = i & " 0 obj" & vbLf & objs(i) & vbLf & "endobj" & vbLf
        xref(2 + i) = Format$(pos, "0000000000") & " 00000 n "
        pos = pos + Len(partes(i))
    Next i
    xref(nObj + 3) = vbNullString
    partes(nObj + 1) = Join(xref, vbLf) & "trailer" & vbLf & "<< /Size " & (nObj + 1) & " /Root 1 0 R >>" & vbLf & _
                       "startxref" & vbLf & pos & vbLf & "%%EOF" & vbLf

    Finalizar = ParaBytes(Join(partes, ""))
End Function

' ==============================================================================
' Auxiliares privados
' ==============================================================================
Private Sub Emitir(ByVal operador As String)
    If mQtdPag = 0 Then NovaPagina
    If mN > UBound(mBuf) Then ReDim Preserve mBuf(0 To 2 * (UBound(mBuf) + 1) - 1)
    mBuf(mN) = operador
    mN = mN + 1
End Sub

' Operadores da página atual, separados por LF (não altera o conteúdo)
Private Function ConteudoAtual() As String
    If mN = 0 Then Exit Function
    If UBound(mBuf) <> mN - 1 Then ReDim Preserve mBuf(0 To mN - 1)
    ConteudoAtual = Join(mBuf, vbLf)
End Function

Private Function OperadorTexto(ByVal x As Double, ByVal yBase As Double, ByVal fonte As Long, ByVal tamanho As Double, _
                               ByVal cor As String, ByVal textoWinAnsi As String) As String
    OperadorTexto = "BT /F" & (fonte + 1) & " " & Pdf_Num(tamanho) & " Tf " & cor & " rg " & Pdf_Num(x) & " " & _
                    Pdf_Num(PAG_ALT - yBase) & " Td (" & Pdf_Escapar(textoWinAnsi) & ") Tj ET"
End Function

' Índice da imagem no documento (reaproveita um JPEG idêntico já registrado)
Private Function RegistrarImagem(ByVal jpegBytes As Variant, ByVal larguraPx As Long, ByVal alturaPx As Long) As Long
    Dim b() As Byte, larg As Long, alt As Long, comp As Long, adobe As Boolean
    Dim dados As String, k As Long

    If VarType(jpegBytes) <> (vbArray Or vbByte) Then
        Err.Raise ERR_ARGUMENTO, ORIGEM, "Imagem: os bytes do JPEG n" & ChrW(227) & "o foram informados."
    End If
    b = jpegBytes
    If Not Pdf_AnalisarJpeg(b, larg, alt, comp, adobe) Then
        Err.Raise ERR_ARGUMENTO, ORIGEM, "Imagem: o arquivo n" & ChrW(227) & "o " & ChrW(233) & _
                  " um JPEG suportado (SOF0 ou SOF2, 8 bits)."
    End If
    If larg <> larguraPx Or alt <> alturaPx Then
        Err.Raise ERR_ARGUMENTO, ORIGEM, "Imagem: largura e altura informadas (" & larguraPx & "x" & alturaPx & _
                  ") diferentes das do JPEG (" & larg & "x" & alt & ")."
    End If

    dados = BytesParaTexto(b)
    For k = 1 To mQtdImg
        If Len(mImgDados(k)) = Len(dados) Then
            If StrComp(mImgDados(k), dados, vbBinaryCompare) = 0 Then
                RegistrarImagem = k
                Exit Function
            End If
        End If
    Next k

    mQtdImg = mQtdImg + 1
    ReDim Preserve mImgDados(1 To mQtdImg)
    ReDim Preserve mImgLarg(1 To mQtdImg)
    ReDim Preserve mImgAlt(1 To mQtdImg)
    ReDim Preserve mImgComp(1 To mQtdImg)
    ReDim Preserve mImgAdobe(1 To mQtdImg)
    mImgDados(mQtdImg) = dados
    mImgLarg(mQtdImg) = larg
    mImgAlt(mQtdImg) = alt
    mImgComp(mQtdImg) = comp
    mImgAdobe(mQtdImg) = adobe
    RegistrarImagem = mQtdImg
End Function

Private Function EspacoDeCor(ByVal k As Long) As String
    Select Case mImgComp(k)
        Case 1: EspacoDeCor = "/DeviceGray"
        Case 4: EspacoDeCor = "/DeviceCMYK"
        Case Else: EspacoDeCor = "/DeviceRGB"
    End Select
End Function

' JPEG CMYK gravado pelo Photoshop (APP14 "Adobe") tem os valores invertidos
Private Function DecodeDaImagem(ByVal k As Long) As String
    If mImgComp(k) = 4 And mImgAdobe(k) Then DecodeDaImagem = " /Decode [1 0 1 0 1 0 1 0]"
End Function

' Bytes para uma string de 1 caractere por byte (código 0 a 255), sem depender
' da página de código do Windows
Private Function BytesParaTexto(ByRef b() As Byte) As String
    Dim u() As Byte, i As Long, n As Long
    n = UBound(b) - LBound(b) + 1
    If n <= 0 Then Exit Function
    ReDim u(0 To 2 * n - 1)
    For i = 0 To n - 1
        u(2 * i) = b(LBound(b) + i)
    Next i
    BytesParaTexto = u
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
