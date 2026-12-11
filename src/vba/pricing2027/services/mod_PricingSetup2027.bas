Attribute VB_Name = "mod_PricingSetup2027"
' ==============================================================================
' Módulo: mod_PricingSetup2027                                     [spec-015]
' Camada: Adapter Excel (preparação do modelo de 2027)
' Finalidade: Setup_Preparar2027 converte a cópia do modelo de 2026 no modelo de
'             2027 (RF-16) e pode ser executada mais de uma vez sem duplicar nada:
'   - na CfPcfic, renomeia "P. Base - Ex IPI/ST" -> "Preço NF Caixa",
'     "P.Base Un - Ex IPI/ST" -> "Preço NF Unitário" e "Pis/Cofins" (ou "CBS",
'     como vem no modelo de 2027 atual) -> "CBS/IBS", na mesma posição (D18);
'     IPI, ICMS ST, IPIF e STF ficam como estão;
'   - cria os nomes cfg_DataVigencia e cfg_MunicipioIBGE (células com rótulo na
'     aba AreaCartoes, se ainda não existirem) e o nome oculto cfg_RegimeModelo
'     = "RTC_2027";
'   - confere a base de impostos (RF-06) e mostra o resumo do que fez e do que falta.
'   Recusa o arquivo (sem alterar nada) se cfg_RegimeModelo existir com valor
'   diferente de RTC_2027.
' Posição das células novas: AreaCartoes!U5 (rótulo) e V5 (data), U7 e V7
'   (município). São células livres; para mudar, redefina o nome em
'   Fórmulas > Gerenciador de Nomes (o gatilho da aba acompanha o nome).
' Dependências: clsListState, mod_PricingSchema, mod_PricingSchema2027,
'   mod_Imposto2027Repository, mod_Config.
' Encoding: strings funcionais em ASCII; acentos via ChrW (encoding-rules).
' ==============================================================================

Option Explicit

Private Const CELULA_ROTULO_DATA As String = "U5"
Private Const CELULA_DATA As String = "V5"
Private Const CELULA_ROTULO_MUN As String = "U7"
Private Const CELULA_MUN As String = "V7"

' ==============================================================================
' Macro de menu
' ==============================================================================
Public Sub Setup_Preparar2027()
    Dim recusado As Boolean
    Dim texto As String

    texto = Setup2027_Preparar(vbNullString, recusado)
    If recusado Then
        MsgBox texto, vbExclamation, "Preparar o demonstrativo de 2027"
    Else
        MsgBox texto, vbInformation, "Preparar o demonstrativo de 2027"
    End If
End Sub

' ==============================================================================
' Setup2027_Preparar
' Parâmetros:
'   - caminhoBase: base de impostos a conferir; vazio = Config_ResolveDatabaseFile
'   - outRecusado: True se a conversão foi recusada (nada foi alterado)
' Retorno: o resumo (uma linha por item) que a macro mostra.
' ==============================================================================
Public Function Setup2027_Preparar(Optional ByVal caminhoBase As String = vbNullString, _
                                   Optional ByRef outRecusado As Boolean) As String
    Dim linhas As New Collection
    Dim lo As New clsListState
    Dim regime As String
    Dim temRegime As Boolean
    Dim faltantes As Collection
    Dim i As Long
    Dim texto As String
    Dim item As Variant
    Dim errNum As Long, errDesc As String

    outRecusado = False

    ' ---- Recusa: arquivo marcado com outro regime ------------------------------
    regime = LerRegimeModelo(temRegime)
    If temRegime And StrComp(regime, REGIME_RTC, vbBinaryCompare) <> 0 Then
        outRecusado = True
        Setup2027_Preparar = "Convers" & ChrW(227) & "o recusada: o nome " & NOME_CFG_REGIME & " vale """ & regime & """, e este " & _
                             "assistente s" & ChrW(243) & " prepara arquivos de " & REGIME_RTC & ". Nada foi alterado."
        Exit Function
    End If

    If Not lo.Init() Then
        outRecusado = True
        Setup2027_Preparar = "Convers" & ChrW(227) & "o recusada: a tabela " & TABELA_PRECIFICACAO & " n" & ChrW(227) & "o foi encontrada. Nada foi alterado."
        Exit Function
    End If

    ' ---- Colunas da CfPcfic ---------------------------------------------------
    linhas.Add "Colunas da " & TABELA_PRECIFICACAO & ":"
    Renomear lo.Tabela, Array("P. Base - Ex IPI/ST"), Col_PrecoNFCaixa(), linhas
    Renomear lo.Tabela, Array("P.Base Un - Ex IPI/ST"), Col_PrecoNFUnitario(), linhas
    Renomear lo.Tabela, Array("Pis/Cofins", "CBS"), Col_CBSIBS(), linhas
    For Each item In Array(Col_IPI(), Col_ICMSST(), Col_IPIF(), Col_STF())
        If lo.IndiceColuna(CStr(item)) = 0 Then linhas.Add "  FALTA a coluna """ & CStr(item) & """ (o motor de 2027 a exige)."
    Next item

    ' ---- Nomes definidos -------------------------------------------------------
    linhas.Add "Par" & ChrW(226) & "metros:"
    GarantirNomeCelula NOME_CFG_DATA_VIGENCIA, CELULA_ROTULO_DATA, CELULA_DATA, _
                       "VIG" & ChrW(202) & "NCIA DA TABELA:", "dd/mm/yyyy", linhas
    GarantirNomeCelula NOME_CFG_MUNICIPIO, CELULA_ROTULO_MUN, CELULA_MUN, _
                       "MUNIC" & ChrW(205) & "PIO (C" & ChrW(211) & "D. IBGE):", "@", linhas
    If temRegime Then
        linhas.Add "  " & NOME_CFG_REGIME & ": j" & ChrW(225) & " existe (" & REGIME_RTC & ")."
    Else
        ThisWorkbook.Names.Add Name:=NOME_CFG_REGIME, RefersTo:="=""" & REGIME_RTC & """", Visible:=False
        linhas.Add "  " & NOME_CFG_REGIME & ": criado (oculto) = " & REGIME_RTC & "."
    End If

    ' ---- Base de impostos ------------------------------------------------------
    linhas.Add "Base de impostos:"
    If Len(caminhoBase) = 0 Then caminhoBase = Config_ResolveDatabaseFile(DB_FILE_IMPOSTOS)
    On Error Resume Next
    Set faltantes = Impostos2027_ColunasFaltantes(caminhoBase)
    errNum = Err.Number: errDesc = Err.Description
    On Error GoTo 0
    If errNum <> 0 Then
        linhas.Add "  N" & ChrW(227) & "o consegui conferir " & caminhoBase & ": " & errDesc
    ElseIf faltantes.Count > 0 Then
        linhas.Add "  FALTA na base: " & Util_JuntarLista(faltantes, 20) & ". Use data\Cerulean_DB_Impostos_2027.xlsx."
    Else
        linhas.Add "  OK: " & caminhoBase & " tem as abas e colunas de 2027."
    End If

    For i = 1 To linhas.Count
        If Len(texto) > 0 Then texto = texto & vbCrLf
        texto = texto & linhas(i)
    Next i
    Setup2027_Preparar = texto
End Function

' ------------------------------------------------------------------------------
' Renomeia a primeira coluna de origem que existir; idempotente.
' ------------------------------------------------------------------------------
Private Sub Renomear(ByVal lo As ListObject, ByVal origens As Variant, ByVal novo As String, ByVal linhas As Collection)
    Dim o As Variant
    Dim temNovo As Boolean

    temNovo = ColunaExiste(lo, novo)
    If temNovo Then
        For Each o In origens
            If ColunaExiste(lo, CStr(o)) Then
                linhas.Add "  CONFLITO: existem """ & novo & """ e """ & CStr(o) & """; nada foi renomeado. Remova uma delas."
                Exit Sub
            End If
        Next o
        linhas.Add "  """ & novo & """: j" & ChrW(225) & " estava pronta."
        Exit Sub
    End If

    For Each o In origens
        If ColunaExiste(lo, CStr(o)) Then
            lo.ListColumns(CStr(o)).Name = novo
            linhas.Add "  """ & CStr(o) & """ renomeada para """ & novo & """."
            Exit Sub
        End If
    Next o
    linhas.Add "  FALTA: n" & ChrW(227) & "o achei """ & CStr(origens(LBound(origens))) & """ para virar """ & novo & """."
End Sub

Private Function ColunaExiste(ByVal lo As ListObject, ByVal nome As String) As Boolean
    Dim lc As ListColumn

    For Each lc In lo.ListColumns
        If StrComp(lc.Name, nome, vbTextCompare) = 0 Then
            ColunaExiste = True
            Exit Function
        End If
    Next lc
End Function

' ------------------------------------------------------------------------------
' Cria o nome (e o rótulo) se o nome ainda não existir.
' ------------------------------------------------------------------------------
Private Sub GarantirNomeCelula(ByVal nome As String, ByVal celulaRotulo As String, ByVal celula As String, _
                               ByVal rotulo As String, ByVal formato As String, ByVal linhas As Collection)
    Dim ws As Worksheet
    Dim rng As Range
    Dim existente As Boolean

    On Error Resume Next
    existente = Not (ThisWorkbook.Names(nome) Is Nothing)
    If Err.Number <> 0 Then existente = False
    Err.Clear
    On Error GoTo 0
    If existente Then
        linhas.Add "  " & nome & ": j" & ChrW(225) & " existe."
        Exit Sub
    End If

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(ABA_PARAMETROS)
    On Error GoTo 0
    If ws Is Nothing Then
        linhas.Add "  FALTA o nome " & nome & ": a aba " & ABA_PARAMETROS & " n" & ChrW(227) & "o existe."
        Exit Sub
    End If

    If Len(Util_Texto(ws.Range(celulaRotulo).Value2)) = 0 Then ws.Range(celulaRotulo).Value2 = rotulo
    Set rng = ws.Range(celula)
    If Len(formato) > 0 Then rng.NumberFormat = formato
    ThisWorkbook.Names.Add Name:=nome, RefersTo:="='" & ws.Name & "'!" & rng.Address
    linhas.Add "  " & nome & ": criado em " & ws.Name & "!" & rng.Address(False, False) & " (mova o nome para outra c" & ChrW(233) & "lula, se preferir)."
End Sub

' ------------------------------------------------------------------------------
' Valor do nome oculto cfg_RegimeModelo ("=""RTC_2027""" -> RTC_2027).
' ------------------------------------------------------------------------------
Private Function LerRegimeModelo(ByRef outExiste As Boolean) As String
    Dim nm As Name
    Dim s As String

    outExiste = False
    On Error Resume Next
    Set nm = ThisWorkbook.Names(NOME_CFG_REGIME)
    On Error GoTo 0
    If nm Is Nothing Then Exit Function

    outExiste = True
    s = Trim$(nm.RefersTo)
    If Left$(s, 1) = "=" Then s = Mid$(s, 2)
    If Len(s) >= 2 Then
        If Left$(s, 1) = """" And Right$(s, 1) = """" Then s = Mid$(s, 2, Len(s) - 2)
    End If
    LerRegimeModelo = s
End Function
