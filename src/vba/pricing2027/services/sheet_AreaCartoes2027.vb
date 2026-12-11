' ==============================================================================
' Módulo de Planilha: AreaCartoes (aba de parâmetros)              [spec-015]
' Versão do demonstrativo de 2027 (RF-14). Recalcula a precificação quando muda:
'   - a UF (REGIÃO, célula E9);
'   - a data de vigência da tabela (nome definido cfg_DataVigencia);
'   - o município (nome definido cfg_MunicipioIBGE; opcional).
' Os dois nomes são criados pelo Setup_Preparar2027 e podem ser movidos para
' outra célula da aba (basta redefinir o nome): o gatilho acompanha o nome.
' Dependências: mod_PricingSchema, mod_PricingSchema2027, mod_Pricing2027_Engine
' Instalação: colar no módulo da aba "AreaCartoes" do modelo de 2027.
' ==============================================================================
Option Explicit

Private Sub Worksheet_Change(ByVal Target As Range)
    Dim gatilho As Boolean

    gatilho = Not (Intersect(Target, Me.Range(CELULA_UF)) Is Nothing)
    If Not gatilho Then gatilho = TocaNome(Target, NOME_CFG_DATA_VIGENCIA)
    If Not gatilho Then gatilho = TocaNome(Target, NOME_CFG_MUNICIPIO)
    If Not gatilho Then Exit Sub

    Call Pricing_LimparCacheImpostos
    Call Pricing_RecalcularTabela
End Sub

' True se a edição atinge a célula do nome definido (e o nome aponta para esta aba)
Private Function TocaNome(ByVal Target As Range, ByVal nome As String) As Boolean
    Dim rng As Range

    Set rng = Pricing_CelulaDoNome(nome)
    If rng Is Nothing Then Exit Function
    If rng.Worksheet.Name <> Me.Name Then Exit Function
    TocaNome = Not (Intersect(Target, rng) Is Nothing)
End Function
