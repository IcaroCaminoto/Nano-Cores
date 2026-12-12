Attribute VB_Name = "mod_PricingSetup"
' ==============================================================================
' Módulo: mod_PricingSetup
' Camada: Excel Adapter (rotinas de implantação, executar UMA vez via Alt+F8)
' Finalidade:
'   - Setup_RegistrarBotaoGrupo: cria a linha "Adicionar Grupo de Produtos" na
'     TabelaRotinas (aba sys_config). O painel do botão Opções
'     (frmPainelCerulean) gera o botão sozinho a partir dessa tabela.
'   - Setup_RegistrarBotaoPacoteCustos: idem para "Selecionar Pacote de Custos"
'     (spec-009).
'   - Setup_RegistrarBotaoTabelaPrecos: idem para "Gerar Tabela de Preços"
'     (spec-010, RF-09).
'   - Setup_CriarBotaoSalvarPrecificacao: cria a forma "Salvar Precificação"
'     à direita da forma Opções, no topo da aba da CfPcfic (spec-010, RF-01).
'   - Setup_CriarBotaoNovaRevisao: cria a forma "Nova revisão" à direita de
'     "Salvar Precificação" (spec-010, RF-19).
'   - Setup_MigrarParaBasesExternas: troca as fórmulas da CfPcfic por valores
'     vindos das bases externas e exclui as abas locais "Produtos" (dProdutos)
'     e "Impostos" (CfImpostos + CfExcecoesImpostos), com verificações antes.
' ==============================================================================

Option Explicit

Private Const ABA_CONFIG As String = "sys_config"
Private Const TABELA_ROTINAS As String = "TabelaRotinas"
Private Const ABA_LEGADA_PRODUTOS As String = "Produtos"
Private Const ABA_LEGADA_IMPOSTOS As String = "Impostos"

' ==============================================================================
' Procedimento: Setup_RegistrarBotaoGrupo
' ==============================================================================
Public Sub Setup_RegistrarBotaoGrupo()
    Call RegistrarBotaoNoPainel("Adicionar Grupo de Produtos", MACRO_ADICIONAR_GRUPO)
End Sub

' ==============================================================================
' Procedimento: Setup_RegistrarBotaoPacoteCustos
' ==============================================================================
Public Sub Setup_RegistrarBotaoPacoteCustos()
    Call RegistrarBotaoNoPainel("Selecionar Pacote de Custos", MACRO_SELECIONAR_PACOTE)
End Sub

' ==============================================================================
' Procedimento: Setup_RegistrarBotaoTabelaPrecos (spec-010, RF-09)
' ==============================================================================
Public Sub Setup_RegistrarBotaoTabelaPrecos()
    Call RegistrarBotaoNoPainel("Gerar Tabela de Pre" & ChrW(231) & "os", MACRO_GERAR_TABELA)
End Sub

' ==============================================================================
' Procedimento: Setup_CriarBotaoSalvarPrecificacao (spec-010, RF-01)
' Finalidade: Criar a forma botaoSalvarPrecificacao no topo da aba da CfPcfic,
'             à direita da forma Opções (Output Contract 03):
'   - estilo copiado de Opções (PickUp/Apply, mais a fonte do texto), mesmo
'     Top e Height, Left = Opções.Left + Opções.Width + 8;
'   - nunca sobre a caixa de identificação (A1:A8): Left mínimo em B1 + 8;
'   - sem a forma Opções: posição em B1, estilo cerúleo padrão e aviso;
'   - forma já existente: só avisa, sem duplicar.
' ==============================================================================
Public Sub Setup_CriarBotaoSalvarPrecificacao()
    Dim lista As New clsListState
    Dim ws As Worksheet
    Dim opcoes As Shape
    Dim esquerda As Double, topo As Double, altura As Double
    Dim textoBotao As String
    Dim errNum As Long, errDesc As String

    If Not lista.Init() Then
        MsgBox "Tabela " & TABELA_PRECIFICACAO & " n" & ChrW(227) & "o encontrada neste arquivo.", vbCritical
        Exit Sub
    End If
    Set ws = lista.Planilha

    If Not FormaPeloNome(ws, FORMA_SALVAR_PRECIFICACAO) Is Nothing Then
        MsgBox "O bot" & ChrW(227) & "o """ & FORMA_SALVAR_PRECIFICACAO & """ j" & ChrW(225) & " existe na aba " & _
               ws.Name & ". Nada foi criado.", vbInformation
        Exit Sub
    End If

    textoBotao = "Salvar Precifica" & ChrW(231) & ChrW(227) & "o"
    Set opcoes = FormaPeloTexto(ws, "Op" & ChrW(231) & ChrW(245) & "es")
    If opcoes Is Nothing Then
        esquerda = ws.Range("B1").Left + 8
        topo = ws.Range("B1").Top + 4
        altura = 26
    Else
        esquerda = opcoes.Left + opcoes.Width + 8
        topo = opcoes.Top
        altura = opcoes.Height
    End If
    If esquerda < ws.Range("B1").Left + 8 Then esquerda = ws.Range("B1").Left + 8

    If Not CriarBotaoDeRotina(ws, FORMA_SALVAR_PRECIFICACAO, textoBotao, MACRO_SALVAR_PRECIFICACAO, opcoes, _
                              esquerda, topo, altura, errNum, errDesc) Then
        MsgBox "N" & ChrW(227) & "o foi poss" & ChrW(237) & "vel criar o bot" & ChrW(227) & "o """ & textoBotao & """." & vbCrLf & _
               "Erro " & errNum & ": " & errDesc, vbCritical
        Exit Sub
    End If

    If opcoes Is Nothing Then
        MsgBox "A forma Op" & ChrW(231) & ChrW(245) & "es n" & ChrW(227) & "o foi encontrada na aba " & ws.Name & "." & vbCrLf & _
               "O bot" & ChrW(227) & "o """ & textoBotao & """ foi criado em B1 com o estilo padr" & ChrW(227) & "o. " & _
               "Mova-o se necess" & ChrW(225) & "rio.", vbExclamation
    Else
        MsgBox "Bot" & ChrW(227) & "o """ & textoBotao & """ criado " & ChrW(224) & " direita de Op" & ChrW(231) & ChrW(245) & "es.", _
               vbInformation
    End If
End Sub

' ==============================================================================
' Procedimento: Setup_CriarBotaoNovaRevisao (spec-010, RF-19)
' Finalidade: Criar a forma botaoNovaRevisao (texto "Nova revisão", macro
'             PriceTable_NovaRevisao) no topo da aba da CfPcfic
'             (Output Contract 03B):
'   - estilo copiado de Opções (PickUp/Apply, mais a fonte do texto);
'   - à direita de botaoSalvarPrecificacao (Left + Width + 8, mesmo Top e
'     Height); sem ele, à direita de Opções; sem as duas, em B1 com o estilo
'     cerúleo padrão e aviso;
'   - nunca sobre a caixa de identificação (A1:A8): Left mínimo em B1 + 8;
'   - forma já existente: só avisa, sem duplicar.
' ==============================================================================
Public Sub Setup_CriarBotaoNovaRevisao()
    Dim lista As New clsListState
    Dim ws As Worksheet
    Dim opcoes As Shape
    Dim referencia As Shape
    Dim esquerda As Double, topo As Double, altura As Double
    Dim textoBotao As String
    Dim textoReferencia As String
    Dim errNum As Long, errDesc As String

    If Not lista.Init() Then
        MsgBox "Tabela " & TABELA_PRECIFICACAO & " n" & ChrW(227) & "o encontrada neste arquivo.", vbCritical
        Exit Sub
    End If
    Set ws = lista.Planilha

    If Not FormaPeloNome(ws, FORMA_NOVA_REVISAO) Is Nothing Then
        MsgBox "O bot" & ChrW(227) & "o """ & FORMA_NOVA_REVISAO & """ j" & ChrW(225) & " existe na aba " & _
               ws.Name & ". Nada foi criado.", vbInformation
        Exit Sub
    End If

    textoBotao = "Nova revis" & ChrW(227) & "o"
    Set opcoes = FormaPeloTexto(ws, "Op" & ChrW(231) & ChrW(245) & "es")
    Set referencia = FormaPeloNome(ws, FORMA_SALVAR_PRECIFICACAO)
    If referencia Is Nothing Then
        Set referencia = opcoes
        textoReferencia = "Op" & ChrW(231) & ChrW(245) & "es"
    Else
        textoReferencia = "Salvar Precifica" & ChrW(231) & ChrW(227) & "o"
    End If

    If referencia Is Nothing Then
        esquerda = ws.Range("B1").Left + 8
        topo = ws.Range("B1").Top + 4
        altura = 26
    Else
        esquerda = referencia.Left + referencia.Width + 8
        topo = referencia.Top
        altura = referencia.Height
    End If
    If esquerda < ws.Range("B1").Left + 8 Then esquerda = ws.Range("B1").Left + 8

    If Not CriarBotaoDeRotina(ws, FORMA_NOVA_REVISAO, textoBotao, MACRO_NOVA_REVISAO, opcoes, _
                              esquerda, topo, altura, errNum, errDesc) Then
        MsgBox "N" & ChrW(227) & "o foi poss" & ChrW(237) & "vel criar o bot" & ChrW(227) & "o """ & textoBotao & """." & vbCrLf & _
               "Erro " & errNum & ": " & errDesc, vbCritical
        Exit Sub
    End If

    If referencia Is Nothing Then
        MsgBox "As formas Op" & ChrW(231) & ChrW(245) & "es e Salvar Precifica" & ChrW(231) & ChrW(227) & "o n" & ChrW(227) & _
               "o foram encontradas na aba " & ws.Name & "." & vbCrLf & _
               "O bot" & ChrW(227) & "o """ & textoBotao & """ foi criado em B1 com o estilo padr" & ChrW(227) & "o. " & _
               "Mova-o se necess" & ChrW(225) & "rio.", vbExclamation
    Else
        MsgBox "Bot" & ChrW(227) & "o """ & textoBotao & """ criado " & ChrW(224) & " direita de " & textoReferencia & "." & _
               vbCrLf & vbCrLf & "Para bloquear o ""Salvar como"", cole tamb" & ChrW(233) & "m o Workbook_BeforeSave de " & _
               "src/vba/pricing/services/workbook_BeforeSave.vb no ThisWorkbook.", vbInformation
    End If
End Sub

' ==============================================================================
' Função Privada: CriarBotaoDeRotina
' Finalidade: Criar uma forma-botão na posição informada, com o estilo da forma
'             Opções (PickUp/Apply e fonte do texto) ou, sem ela, o estilo
'             cerúleo padrão; largura ajustada ao texto. Usada pelos botões
'             Salvar Precificação e Nova revisão (Output Contracts 03 e 03B).
'             A aba é desprotegida durante a operação e protegida de novo no
'             fim, inclusive em erro; em erro, a forma criada é removida.
' Retorno: True se criou; False com o erro em outErrNum/outErrDesc.
' ==============================================================================
Private Function CriarBotaoDeRotina(ByVal ws As Worksheet, ByVal nomeForma As String, ByVal textoBotao As String, _
                                    ByVal macro As String, ByVal opcoes As Shape, _
                                    ByVal esquerda As Double, ByVal topo As Double, ByVal altura As Double, _
                                    ByRef outErrNum As Long, ByRef outErrDesc As String) As Boolean
    Dim botao As Shape
    Dim protecao As Variant

    protecao = PriceTable_DesprotegerAba(ws)
    On Error GoTo Falha

    If opcoes Is Nothing Then
        Set botao = ws.Shapes.AddShape(msoShapeRoundedRectangle, esquerda, topo, 140, altura)
        Call AplicarEstiloPadrao(botao)
    Else
        Set botao = ws.Shapes.AddShape(TipoDaForma(opcoes), esquerda, topo, 140, altura)
        opcoes.PickUp
        botao.Apply
    End If

    botao.Name = nomeForma

    botao.TextFrame2.TextRange.Text = textoBotao
    If Not opcoes Is Nothing Then Call CopiarFormatacaoTexto(opcoes, botao)

    ' Largura ajustada ao texto, depois tamanho fixo
    With botao.TextFrame2
        .WordWrap = msoFalse
        .AutoSize = msoAutoSizeShapeToFitText
        .AutoSize = msoAutoSizeNone
    End With
    botao.Left = esquerda
    botao.Top = topo
    botao.Height = altura
    botao.OnAction = macro
    botao.AlternativeText = textoBotao
    If opcoes Is Nothing Then
        botao.Placement = xlFreeFloating
    Else
        botao.Placement = opcoes.Placement
        botao.Locked = opcoes.Locked
    End If

    Call PriceTable_RestaurarProtecaoAba(ws, protecao)
    CriarBotaoDeRotina = True
    Exit Function

Falha:
    outErrNum = Err.Number
    outErrDesc = Err.Description
    On Error Resume Next
    If Not botao Is Nothing Then botao.Delete
    Call PriceTable_RestaurarProtecaoAba(ws, protecao)
    On Error GoTo 0
End Function

' Forma pelo nome; Nothing se não existir.
Private Function FormaPeloNome(ByVal ws As Worksheet, ByVal nomeForma As String) As Shape
    On Error Resume Next
    Set FormaPeloNome = ws.Shapes(nomeForma)
    On Error GoTo 0
End Function

' Primeira forma cujo texto (sem espaços e quebras nas pontas) é igual ao
' informado, sem diferenciar maiúsculas (Input Contract 02 da spec-010).
Private Function FormaPeloTexto(ByVal ws As Worksheet, ByVal textoProcurado As String) As Shape
    Dim shp As Shape
    Dim t As String

    For Each shp In ws.Shapes
        t = vbNullString
        On Error Resume Next
        If shp.TextFrame2.HasText Then t = shp.TextFrame2.TextRange.Text
        On Error GoTo 0
        t = Trim$(Replace(Replace(Replace(t, vbCr, " "), vbLf, " "), Chr$(11), " "))
        If Len(t) > 0 Then
            If StrComp(t, textoProcurado, vbTextCompare) = 0 Then
                Set FormaPeloTexto = shp
                Exit Function
            End If
        End If
    Next shp
End Function

' Tipo de AutoForma da forma Opções; retângulo arredondado se não for AutoForma.
Private Function TipoDaForma(ByVal shp As Shape) As MsoAutoShapeType
    TipoDaForma = msoShapeRoundedRectangle
    On Error Resume Next
    If shp.Type = msoAutoShape Or shp.Type = msoTextBox Then
        If shp.AutoShapeType <> msoShapeMixed And shp.AutoShapeType <> msoShapeNotPrimitive Then
            TipoDaForma = shp.AutoShapeType
        End If
    End If
    On Error GoTo 0
End Function

' PickUp/Apply nem sempre leva a fonte do texto: copia fonte, cor, alinhamento
' e margens do primeiro caractere de Opções.
Private Sub CopiarFormatacaoTexto(ByVal origem As Shape, ByVal destino As Shape)
    Dim fonteOrigem As Object

    On Error Resume Next
    Set fonteOrigem = origem.TextFrame2.TextRange.Characters(1, 1).Font
    With destino.TextFrame2
        .VerticalAnchor = origem.TextFrame2.VerticalAnchor
        .MarginLeft = origem.TextFrame2.MarginLeft
        .MarginRight = origem.TextFrame2.MarginRight
        .MarginTop = origem.TextFrame2.MarginTop
        .MarginBottom = origem.TextFrame2.MarginBottom
        .TextRange.ParagraphFormat.Alignment = origem.TextFrame2.TextRange.Paragraphs(1).ParagraphFormat.Alignment
        With .TextRange.Font
            .Name = fonteOrigem.Name
            .Size = fonteOrigem.Size
            .Bold = fonteOrigem.Bold
            .Italic = fonteOrigem.Italic
            .Fill.Visible = msoTrue
            .Fill.Solid
            .Fill.ForeColor.RGB = fonteOrigem.Fill.ForeColor.RGB
        End With
    End With
    On Error GoTo 0
End Sub

' Estilo usado quando a forma Opções não existe: cerúleo, texto branco.
Private Sub AplicarEstiloPadrao(ByVal shp As Shape)
    With shp
        .Fill.Visible = msoTrue
        .Fill.Solid
        .Fill.ForeColor.RGB = RGB(20, 66, 114)
        .Line.Visible = msoFalse
        With .TextFrame2
            .VerticalAnchor = msoAnchorMiddle
            .TextRange.ParagraphFormat.Alignment = msoAlignCenter
            With .TextRange.Font
                .Name = "Aptos"
                .Size = 10
                .Bold = msoTrue
                .Fill.ForeColor.RGB = RGB(255, 255, 255)
            End With
        End With
    End With
End Sub

' ==============================================================================
' Procedimento Privado: RegistrarBotaoNoPainel
' Finalidade: Acrescentar (uma única vez) uma linha ativa na TabelaRotinas.
' ==============================================================================
Private Sub RegistrarBotaoNoPainel(ByVal nomeBotao As String, ByVal nomeMacro As String)
    Dim lo As ListObject
    Dim nova As ListRow
    Dim arr As Variant
    Dim idxID As Long, idxNome As Long, idxMacro As Long, idxStatus As Long
    Dim maiorID As Double
    Dim i As Long

    On Error Resume Next
    Set lo = ThisWorkbook.Worksheets(ABA_CONFIG).ListObjects(TABELA_ROTINAS)
    On Error GoTo 0
    If lo Is Nothing Then
        MsgBox "Tabela " & TABELA_ROTINAS & " n" & ChrW(227) & "o encontrada na aba " & ABA_CONFIG & ".", vbCritical
        Exit Sub
    End If

    idxID = IndiceDe(lo, "ID_Rotina")
    idxNome = IndiceDe(lo, "Nome_Botao")
    idxMacro = IndiceDe(lo, "Nome_Macro")
    idxStatus = IndiceDe(lo, "Status")
    If idxNome = 0 Or idxMacro = 0 Or idxStatus = 0 Then
        MsgBox "A " & TABELA_ROTINAS & " precisa das colunas Nome_Botao, Nome_Macro e Status.", vbCritical
        Exit Sub
    End If

    If Not lo.DataBodyRange Is Nothing Then
        arr = lo.DataBodyRange.Value2
        If Not IsArray(arr) Then
            Dim umaCelula(1 To 1, 1 To 1) As Variant
            umaCelula(1, 1) = arr
            arr = umaCelula
        End If
        For i = 1 To UBound(arr, 1)
            If StrComp(Util_Texto(arr(i, idxMacro)), nomeMacro, vbTextCompare) = 0 Then
                MsgBox "O bot" & ChrW(227) & "o """ & nomeBotao & """ j" & ChrW(225) & " est" & ChrW(225) & _
                       " cadastrado na " & TABELA_ROTINAS & ".", vbInformation
                Exit Sub
            End If
            If idxID > 0 Then
                If Util_ToDouble(arr(i, idxID)) > maiorID Then maiorID = Util_ToDouble(arr(i, idxID))
            End If
        Next i
    End If

    Set nova = lo.ListRows.Add
    If idxID > 0 Then nova.Range(1, idxID).Value2 = maiorID + 1
    nova.Range(1, idxNome).Value2 = nomeBotao
    nova.Range(1, idxMacro).Value2 = nomeMacro
    nova.Range(1, idxStatus).Value2 = "Ativo"

    MsgBox "Bot" & ChrW(227) & "o """ & nomeBotao & """ cadastrado. Feche e abra o painel (Op" & ChrW(231) & ChrW(245) & _
           "es) para v" & ChrW(234) & "-lo.", vbInformation
End Sub

' ==============================================================================
' Procedimento: Setup_MigrarParaBasesExternas
' Passos:
'   1. Confere as bases externas (existem? têm as colunas do contrato?)
'   2. Grava cadastro e impostos como valores na CfPcfic (remove PROCV/ÍNDICE)
'   3. Procura fórmulas e nomes que ainda apontem para as abas locais
'   4. Pede confirmação e exclui as abas "Produtos" e "Impostos"
' ==============================================================================
Public Sub Setup_MigrarParaBasesExternas()
    Dim caminhoProd As String, caminhoImp As String
    Dim faltam As Collection
    Dim referencias As Collection
    Dim abas As Collection
    Dim nomeAba As Variant
    Dim ws As Worksheet

    ' ---- 1. Bases externas -----------------------------------------------------
    caminhoProd = Config_ResolveDatabaseFile(DB_FILE_PRODUTOS)
    caminhoImp = Config_ResolveDatabaseFile(DB_FILE_IMPOSTOS)

    On Error GoTo ErroBase
    Set faltam = Produtos_ColunasAusentes(caminhoProd)
    If faltam.Count > 0 Then
        MsgBox "A base de produtos n" & ChrW(227) & "o tem as colunas: " & Util_JuntarLista(faltam) & _
               vbCrLf & caminhoProd & vbCrLf & vbCrLf & "Migra" & ChrW(231) & ChrW(227) & "o cancelada.", vbCritical
        Exit Sub
    End If
    If Not Impostos_TemColunasExcecao(caminhoImp) Then
        MsgBox "A base de impostos ainda n" & ChrW(227) & "o tem as colunas de exce" & ChrW(231) & ChrW(227) & "o " & _
               "(calc_icms, calc_pis_cofins, calc_ipi, calc_st) na aba " & DB_ABA_IMPOSTOS_PRODUTO & "." & vbCrLf & _
               "Sem elas, as exce" & ChrW(231) & ChrW(245) & "es da tabela CfExcecoesImpostos seriam perdidas." & vbCrLf & _
               caminhoImp & vbCrLf & vbCrLf & "Migra" & ChrW(231) & ChrW(227) & "o cancelada.", vbCritical
        Exit Sub
    End If
    On Error GoTo 0

    If MsgBox("A migra" & ChrW(231) & ChrW(227) & "o vai:" & vbCrLf & _
              "1. Gravar cadastro e impostos da CfPcfic como valores (bases externas);" & vbCrLf & _
              "2. Excluir as abas """ & ABA_LEGADA_PRODUTOS & """ e """ & ABA_LEGADA_IMPOSTOS & """." & vbCrLf & vbCrLf & _
              "Salve uma c" & ChrW(243) & "pia do arquivo antes. Continuar?", _
              vbQuestion + vbYesNo + vbDefaultButton2) <> vbYes Then Exit Sub

    ' ---- 2. Valores no lugar das fórmulas --------------------------------------
    Call Pricing_LimparCacheImpostos
    If Not Pricing_PreencherCadastro() Then Exit Sub
    Call Pricing_RecalcularTabela

    ' ---- 3. Referências restantes às abas locais -------------------------------
    Set abas = New Collection
    For Each nomeAba In Array(ABA_LEGADA_PRODUTOS, ABA_LEGADA_IMPOSTOS)
        Set ws = Nothing
        On Error Resume Next
        Set ws = ThisWorkbook.Worksheets(CStr(nomeAba))
        On Error GoTo 0
        If Not ws Is Nothing Then abas.Add ws
    Next nomeAba

    If abas.Count = 0 Then
        MsgBox "Cadastro e impostos gravados como valores. As abas locais j" & ChrW(225) & " tinham sido exclu" & ChrW(237) & "das.", vbInformation
        Exit Sub
    End If

    Set referencias = ReferenciasAsAbasLegadas(abas)
    If referencias.Count > 0 Then
        MsgBox "Ainda h" & ChrW(225) & " f" & ChrW(243) & "rmulas ou nomes usando as abas locais:" & vbCrLf & _
               Util_JuntarLista(referencias, 20) & vbCrLf & vbCrLf & _
               "Ajuste-os e rode a migra" & ChrW(231) & ChrW(227) & "o de novo. Nenhuma aba foi exclu" & ChrW(237) & "da.", vbExclamation
        Exit Sub
    End If

    ' ---- 4. Exclusão das abas --------------------------------------------------
    On Error GoTo ErroExclusao
    Application.DisplayAlerts = False
    For Each ws In abas
        ws.Delete
    Next ws
    Application.DisplayAlerts = True
    On Error GoTo 0

    MsgBox "Migra" & ChrW(231) & ChrW(227) & "o conclu" & ChrW(237) & "da. A planilha agora usa s" & ChrW(243) & _
           " as bases externas de produtos e impostos.", vbInformation
    Exit Sub

ErroBase:
    MsgBox "Erro ao ler as bases externas:" & vbCrLf & Err.Description, vbCritical
    Exit Sub

ErroExclusao:
    Application.DisplayAlerts = True
    MsgBox "N" & ChrW(227) & "o foi poss" & ChrW(237) & "vel excluir a aba (estrutura do arquivo protegida?): " & _
           Err.Description, vbCritical
End Sub

' ==============================================================================
' Função Privada: ReferenciasAsAbasLegadas
' Finalidade: Listar células com fórmula e nomes definidos (fora das próprias
'             abas a excluir) que citam as abas ou suas tabelas.
' ==============================================================================
Private Function ReferenciasAsAbasLegadas(ByVal abas As Collection) As Collection
    Dim achados As New Collection
    Dim termos As New Collection
    Dim ws As Worksheet
    Dim lo As ListObject
    Dim formulas As Range
    Dim celula As Range
    Dim nm As Name
    Dim termo As Variant
    Dim alvo As Worksheet
    Dim ehLegada As Boolean

    ' Termos procurados: "Produtos!", "'Produtos'!" e os nomes das tabelas
    For Each alvo In abas
        termos.Add alvo.Name & "!"
        termos.Add "'" & alvo.Name & "'!"
        For Each lo In alvo.ListObjects
            termos.Add lo.Name & "["
        Next lo
    Next alvo

    For Each ws In ThisWorkbook.Worksheets
        ehLegada = False
        For Each alvo In abas
            If alvo Is ws Then ehLegada = True
        Next alvo

        If Not ehLegada Then
            Set formulas = Nothing
            On Error Resume Next
            Set formulas = ws.UsedRange.SpecialCells(xlCellTypeFormulas)
            On Error GoTo 0
            If Not formulas Is Nothing Then
                For Each celula In formulas.Cells
                    For Each termo In termos
                        If InStr(1, celula.Formula, CStr(termo), vbTextCompare) > 0 Then
                            achados.Add ws.Name & "!" & celula.Address(False, False)
                            Exit For
                        End If
                    Next termo
                Next celula
            End If
        End If
    Next ws

    For Each nm In ThisWorkbook.Names
        ehLegada = False
        If TypeOf nm.Parent Is Worksheet Then
            For Each alvo In abas
                If nm.Parent Is alvo Then ehLegada = True
            Next alvo
        End If
        If Not ehLegada Then
            For Each termo In termos
                If InStr(1, nm.RefersTo, CStr(termo), vbTextCompare) > 0 Then
                    achados.Add "Nome " & nm.Name
                    Exit For
                End If
            Next termo
        End If
    Next nm

    Set ReferenciasAsAbasLegadas = achados
End Function

Private Function IndiceDe(ByVal lo As ListObject, ByVal nomeColuna As String) As Long
    On Error Resume Next
    IndiceDe = lo.ListColumns(nomeColuna).Index
    On Error GoTo 0
End Function
