Attribute VB_Name = "mod_Imposto2027Repository"
' ==============================================================================
' Módulo: mod_Imposto2027Repository                                [spec-015]
' Camada: Data Repository (PURA - pronta para DLL)
' Finalidade: Ler Cerulean_DB_Impostos.xlsx por ADO/SQL e escolher as alíquotas
'             de 2027 pela "pinça" de quatro níveis (spec-015, seção 3.2):
'               1. data de vigência -> Regimes_Vigencia (regime RTC_2027)
'               2. UF               -> Matriz_ICMS_ST e Aliquotas_IBS_UF
'               3. município (IBGE) -> Aliquotas_IBS_Municipal
'               4. SKU              -> Impostos_Federais
'             Toda alíquota passa por Util_AliquotaFracaoEstrita: valor ausente
'             ou inválido é erro de dados (1403), nunca zero nem padrão. Os erros
'             de linha são acumulados e disparados UMA vez (até 20 itens).
' Estrutura: as rotinas Impostos2027_Resolver* e Impostos2027_Montar trabalham
'            sobre coleções em memória (o que Ado_ConsultarRegistros devolve) e
'            são públicas só para o teste; a leitura da base está em
'            Impostos2027_Carregar e Impostos2027_VigenciaDaData.
' Regra DLL: recebe caminho, UF, município e data por parâmetro; sem objetos do
'            Excel e sem MsgBox. Só Err.Raise vbObjectError + 1401..1407
'            (ERR_RTC_*); o texto do erro já é a mensagem para o usuário.
' Dependências: mod_AdoExcel, mod_DataUtils, mod_PricingSchema (DBIMP_*),
'               mod_PricingSchema2027, clsRegime2027DTO, clsAliquotas2027DTO.
' ==============================================================================

Option Explicit

Private Const MAX_ITENS_MSG As Long = 20
Private Const FONTE As String = "mod_Imposto2027Repository"

' ==============================================================================
' Leitura da base
' ==============================================================================

' RF-04: linha de Regimes_Vigencia que cobre a data.
Public Function Impostos2027_VigenciaDaData(ByVal caminhoDb As String, ByVal data As Date) As clsRegime2027DTO
    Dim conn As Object
    Dim regs As Collection
    Dim faltantes As Collection
    Dim errNum As Long, errDesc As String

    Impostos2027_ValidarDataRtc data

    Set conn = Ado_AbrirConexaoExcel(caminhoDb)
    On Error GoTo Falha
    Set faltantes = New Collection
    ColunasDaAba conn, DB_ABA_REGIMES, ColunasRegimes(), True, faltantes
    If faltantes.Count > 0 Then Err.Raise vbObjectError + ERR_RTC_COLUNA_AUSENTE, FONTE, MensagemColunas(faltantes)
    Set regs = Ado_ConsultarRegistros(conn, "SELECT * FROM " & Ado_Aba(DB_ABA_REGIMES))
    Ado_FecharConexao conn
    On Error GoTo 0

    Set Impostos2027_VigenciaDaData = Impostos2027_ResolverRegime(regs, data)
    Exit Function

Falha:
    errNum = Err.Number: errDesc = Err.Description
    Ado_FecharConexao conn
    Err.Raise errNum, FONTE, errDesc
End Function

' RF-06: lista de "aba.coluna" (ou "aba (aba ausente)") que faltam na base.
' As abas Aliquotas_IBS_UF e Aliquotas_IBS_Municipal são opcionais: se existirem,
' as colunas delas também são conferidas.
Public Function Impostos2027_ColunasFaltantes(ByVal caminhoDb As String) As Collection
    Dim conn As Object
    Dim faltantes As Collection
    Dim errNum As Long, errDesc As String

    Set conn = Ado_AbrirConexaoExcel(caminhoDb)
    On Error GoTo Falha
    Set faltantes = FaltantesNaConexao(conn)
    Ado_FecharConexao conn
    On Error GoTo 0
    Set Impostos2027_ColunasFaltantes = faltantes
    Exit Function

Falha:
    errNum = Err.Number: errDesc = Err.Description
    Ado_FecharConexao conn
    Err.Raise errNum, FONTE, errDesc
End Function

' RF-07: Dictionary SKU -> clsAliquotas2027DTO. Uma conexão, parâmetros "?" e
' conexão fechada em todo caminho de saída.
Public Function Impostos2027_Carregar(ByVal caminhoDb As String, ByVal siglaUF As String, _
                                      ByVal codIbge As String, ByVal data As Date) As Object
    Dim conn As Object
    Dim faltantes As Collection
    Dim regsRegimes As Collection
    Dim regsIbsUF As Collection
    Dim regsIbsMun As Collection
    Dim regsMatriz As Collection
    Dim regsFederais As Collection
    Dim temIbsUF As Boolean, temIbsMun As Boolean
    Dim errNum As Long, errDesc As String

    siglaUF = UCase$(Trim$(siglaUF))
    If Not (Len(siglaUF) = 2 And siglaUF Like "[A-Z][A-Z]") Then
        Err.Raise ERR_IMPOSTOS_UF_INVALIDA, FONTE, "UF inv" & ChrW(225) & "lida: " & siglaUF
    End If
    codIbge = Trim$(codIbge)
    Impostos2027_ValidarMunicipio siglaUF, codIbge
    Impostos2027_ValidarDataRtc data

    Set conn = Ado_AbrirConexaoExcel(caminhoDb)
    On Error GoTo Falha

    Set faltantes = FaltantesNaConexao(conn, temIbsUF, temIbsMun)
    If faltantes.Count > 0 Then Err.Raise vbObjectError + ERR_RTC_COLUNA_AUSENTE, FONTE, MensagemColunas(faltantes)

    Set regsRegimes = Ado_ConsultarRegistros(conn, "SELECT * FROM " & Ado_Aba(DB_ABA_REGIMES))
    If temIbsUF Then
        Set regsIbsUF = Ado_ConsultarRegistros(conn, "SELECT * FROM " & Ado_Aba(DB_ABA_IBS_UF) & _
                                               " WHERE Trim(" & Ado_Campo(DBIBSUF_UF) & ") = ?", Array(siglaUF))
    End If
    If temIbsMun Then
        Set regsIbsMun = Ado_ConsultarRegistros(conn, "SELECT * FROM " & Ado_Aba(DB_ABA_IBS_MUN) & _
                                                " WHERE Trim(" & Ado_Campo(DBIBSMUN_UF) & ") = ?", Array(siglaUF))
    End If
    Set regsMatriz = Ado_ConsultarRegistros(conn, "SELECT * FROM " & Ado_Aba(DB_ABA_IMPOSTOS_UF) & _
                                            " WHERE Trim(" & Ado_Campo(DBIMP_UF) & ") = ?", Array(siglaUF))
    Set regsFederais = Ado_ConsultarRegistros(conn, "SELECT * FROM " & Ado_Aba(DB_ABA_IMPOSTOS_PRODUTO))
    Ado_FecharConexao conn
    On Error GoTo 0

    Set Impostos2027_Carregar = Impostos2027_Montar(regsRegimes, regsIbsUF, regsIbsMun, regsMatriz, regsFederais, _
                                                    siglaUF, codIbge, data)
    Exit Function

Falha:
    errNum = Err.Number: errDesc = Err.Description
    Ado_FecharConexao conn
    Err.Raise errNum, FONTE, errDesc
End Function

' ==============================================================================
' Validações (RF-02, RF-03)
' ==============================================================================

' RF-02: o demonstrativo de 2027 só conhece 2027.
Public Sub Impostos2027_ValidarDataRtc(ByVal data As Date)
    If data < DATA_INICIO_RTC Then
        Err.Raise vbObjectError + ERR_RTC_SEM_VIGENCIA, FONTE, _
                  "Este demonstrativo calcula s" & ChrW(243) & " o regime de 2027. Para vig" & ChrW(234) & "ncia anterior a 01/01/2027, " & _
                  "use o demonstrativo de 2026."
    End If
End Sub

' RF-03: município vazio é permitido; preenchido, precisa ser da UF.
Public Sub Impostos2027_ValidarMunicipio(ByVal siglaUF As String, ByVal codIbge As String)
    codIbge = Trim$(codIbge)
    If Len(codIbge) = 0 Then Exit Sub
    If Not Ibge_MunicipioValido(siglaUF, codIbge) Then
        Err.Raise vbObjectError + ERR_RTC_MUNICIPIO_INVALIDO, FONTE, _
                  "O c" & ChrW(243) & "digo IBGE do munic" & ChrW(237) & "pio (" & codIbge & ") precisa ter 7 d" & ChrW(237) & "gitos e come" & _
                  ChrW(231) & "ar com " & Ibge_CodigoUF(siglaUF) & ", o c" & ChrW(243) & "digo da UF " & UCase$(Trim$(siglaUF)) & _
                  ". Corrija ou apague o campo (vazio vale o maior IBS municipal da UF)."
    End If
End Sub

' ==============================================================================
' Cruzamento em memória (nível 4 e matriz UF x SKU)
' Parâmetros: regsIbsUF e regsIbsMun podem ser Nothing (abas opcionais ausentes).
' ==============================================================================
Public Function Impostos2027_Montar(ByVal regsRegimes As Collection, ByVal regsIbsUF As Collection, _
                                    ByVal regsIbsMun As Collection, ByVal regsMatriz As Collection, _
                                    ByVal regsFederais As Collection, ByVal siglaUF As String, _
                                    ByVal codIbge As String, ByVal data As Date) As Object
    Dim erros As New Collection
    Dim faltantes As Collection
    Dim regime As clsRegime2027DTO
    Dim ibsUF As Double, ibsMun As Double
    Dim federais As Object
    Dim resultado As Object
    Dim reg As Object, regF As Object
    Dim dto As clsAliquotas2027DTO
    Dim chave As String
    Dim rotulo As String

    siglaUF = UCase$(Trim$(siglaUF))
    codIbge = Trim$(codIbge)
    Impostos2027_ValidarMunicipio siglaUF, codIbge
    Impostos2027_ValidarDataRtc data

    Set faltantes = Impostos2027_ColunasFaltantesEmRegistros(regsRegimes, regsIbsUF, regsIbsMun, regsMatriz, regsFederais)
    If faltantes.Count > 0 Then Err.Raise vbObjectError + ERR_RTC_COLUNA_AUSENTE, FONTE, MensagemColunas(faltantes)

    ' Níveis 1 a 3 (uma vez por execução)
    Set regime = Impostos2027_ResolverRegime(regsRegimes, data)
    ibsUF = Impostos2027_ResolverIBSUF(regsIbsUF, siglaUF, data, regime.AliquotaIBSUF, erros)
    ibsMun = Impostos2027_ResolverIBSMun(regsIbsMun, siglaUF, codIbge, data, regime.AliquotaIBSMun, erros)

    ' Nível 4: índice por SKU (a primeira linha de cada SKU vale)
    Set federais = NovoDicionario()
    For Each regF In regsFederais
        chave = Util_ChaveSKU(Util_Campo(regF, DBIMP_SKU))
        If Len(chave) > 0 And Not federais.Exists(chave) Then federais.Add chave, regF
    Next regF

    ' Cruzamento UF x SKU: só entram SKUs presentes nas duas abas
    Set resultado = NovoDicionario()
    For Each reg In regsMatriz
        If StrComp(Trim$(Util_Texto(Util_Campo(reg, DBIMP_UF))), siglaUF, vbTextCompare) = 0 Then
            chave = Util_ChaveSKU(Util_Campo(reg, DBIMP_SKU))
            If Len(chave) > 0 And Not resultado.Exists(chave) Then
                If federais.Exists(chave) Then
                    Set regF = federais(chave)
                    rotulo = siglaUF & "/" & chave
                    Set dto = New clsAliquotas2027DTO
                    dto.Chave = chave
                    dto.ICMS = Util_AliquotaFracaoEstrita(Util_Campo(reg, DBIMP_ICMS), DBIMP_ICMS, rotulo, False, ALIQ_MAX_ICMS, erros)
                    If Len(Util_Texto(Util_Campo(reg, DBIMP_ST_RTC))) > 0 Then
                        dto.ST = Util_AliquotaFracaoEstrita(Util_Campo(reg, DBIMP_ST_RTC), DBIMP_ST_RTC, rotulo, True, ALIQ_MAX_ST, erros)
                    Else
                        dto.ST = Util_AliquotaFracaoEstrita(Util_Campo(reg, DBIMP_ST), DBIMP_ST, rotulo, True, ALIQ_MAX_ST, erros)
                    End If
                    dto.IPI = Util_AliquotaFracaoEstrita(Util_Campo(regF, DBIMP_IPI), DBIMP_IPI, chave, True, ALIQ_MAX_IPI, erros)
                    dto.ReducaoIBSCBS = Util_AliquotaFracaoEstrita(Util_Campo(regF, DBIMP_REDUCAO_IBS_CBS), DBIMP_REDUCAO_IBS_CBS, chave, True, REDUCAO_MAX, erros)
                    dto.ClassTrib = Util_Texto(Util_Campo(regF, DBIMP_CCLASS_TRIB))
                    dto.CBS = regime.AliquotaCBS
                    dto.IBSUF = ibsUF
                    dto.IBSMun = ibsMun
                    dto.CalcICMS = Not Util_EhNao(Util_Campo(regF, DBIMP_CALC_ICMS))
                    dto.CalcIPI = Not Util_EhNao(Util_Campo(regF, DBIMP_CALC_IPI))
                    dto.CalcST = Not Util_EhNao(Util_Campo(regF, DBIMP_CALC_ST))
                    dto.CalcCBS = Not Util_EhNao(Util_Campo(regF, DBIMP_CALC_CBS))
                    dto.CalcIBS = Not Util_EhNao(Util_Campo(regF, DBIMP_CALC_IBS))
                    resultado.Add chave, dto
                End If
            End If
        End If
    Next reg

    If erros.Count > 0 Then LevantarAgregado erros
    Set Impostos2027_Montar = resultado
End Function

' ==============================================================================
' Nível 1: Regimes_Vigencia
' ==============================================================================
Public Function Impostos2027_ResolverRegime(ByVal regs As Collection, ByVal data As Date) As clsRegime2027DTO
    Dim erros As New Collection
    Dim reg As Object
    Dim achada As Object
    Dim ini As Date, fim As Date, temFim As Boolean
    Dim iniAch As Date, fimAch As Date, temFimAch As Boolean
    Dim n As Long, linha As Long
    Dim rotulo As String
    Dim dto As clsRegime2027DTO

    For Each reg In regs
        linha = linha + 1
        If StrComp(Util_Texto(Util_Campo(reg, DBREG_REGIME)), REGIME_RTC, vbTextCompare) = 0 Then
            rotulo = DB_ABA_REGIMES & " linha " & (linha + 1)
            If LerPeriodo(reg, DBREG_INICIO, DBREG_FIM, rotulo, ini, fim, temFim, erros) Then
                If Cobre(ini, fim, temFim, data) Then
                    n = n + 1
                    Set achada = reg
                    iniAch = ini: fimAch = fim: temFimAch = temFim
                    If n = 1 Then rotulo = DB_ABA_REGIMES & " linha " & (linha + 1)
                End If
            End If
        End If
    Next reg
    If erros.Count > 0 Then LevantarAgregado erros

    If n = 0 Then
        Err.Raise vbObjectError + ERR_RTC_SEM_VIGENCIA, FONTE, _
                  "Nenhuma linha de " & DB_ABA_REGIMES & " (regime " & REGIME_RTC & ") cobre a data " & Rtc_TextoData(data) & _
                  ". Cadastre a vig" & ChrW(234) & "ncia na base de impostos."
    End If
    If n > 1 Then
        Err.Raise vbObjectError + ERR_RTC_VIGENCIA_SOBREPOSTA, FONTE, _
                  "Mais de uma linha de " & DB_ABA_REGIMES & " (regime " & REGIME_RTC & ") cobre a data " & Rtc_TextoData(data) & _
                  ". Corrija as datas de in" & ChrW(237) & "cio e fim da vig" & ChrW(234) & "ncia."
    End If

    Set dto = New clsRegime2027DTO
    dto.InicioVigencia = iniAch
    dto.TemFim = temFimAch
    If temFimAch Then dto.FimVigencia = fimAch
    rotulo = REGIME_RTC & " em " & Rtc_TextoData(data)
    dto.AliquotaCBS = Util_AliquotaFracaoEstrita(Util_Campo(achada, DBREG_CBS), DBREG_CBS, rotulo, False, ALIQ_MAX_CBS, erros)
    dto.AliquotaIBSUF = Util_AliquotaFracaoEstrita(Util_Campo(achada, DBREG_IBS_UF), DBREG_IBS_UF, rotulo, False, ALIQ_MAX_IBS, erros)
    dto.AliquotaIBSMun = Util_AliquotaFracaoEstrita(Util_Campo(achada, DBREG_IBS_MUN), DBREG_IBS_MUN, rotulo, False, ALIQ_MAX_IBS, erros)
    If erros.Count > 0 Then LevantarAgregado erros
    Set Impostos2027_ResolverRegime = dto
End Function

' ==============================================================================
' Nível 2: Aliquotas_IBS_UF (opcional). Sem linha que cubra a data, vale a
' referência de Regimes_Vigencia.
' ==============================================================================
Public Function Impostos2027_ResolverIBSUF(ByVal regs As Collection, ByVal siglaUF As String, ByVal data As Date, _
                                           ByVal refUF As Double, ByRef erros As Collection) As Double
    Dim reg As Object
    Dim ini As Date, fim As Date, temFim As Boolean
    Dim n As Long, linha As Long
    Dim achada As Object
    Dim rotulo As String

    Impostos2027_ResolverIBSUF = refUF
    If regs Is Nothing Then Exit Function
    If erros Is Nothing Then Set erros = New Collection

    siglaUF = UCase$(Trim$(siglaUF))
    For Each reg In regs
        linha = linha + 1
        If StrComp(Trim$(Util_Texto(Util_Campo(reg, DBIBSUF_UF))), siglaUF, vbTextCompare) = 0 Then
            rotulo = DB_ABA_IBS_UF & " linha " & (linha + 1)
            If LerPeriodo(reg, DBIBSUF_INICIO, DBIBSUF_FIM, rotulo, ini, fim, temFim, erros) Then
                If Cobre(ini, fim, temFim, data) Then
                    n = n + 1
                    Set achada = reg
                End If
            End If
        End If
    Next reg

    If n > 1 Then
        Err.Raise vbObjectError + ERR_RTC_VIGENCIA_SOBREPOSTA, FONTE, _
                  "Mais de uma linha de " & DB_ABA_IBS_UF & " cobre a UF " & siglaUF & " em " & Rtc_TextoData(data) & "."
    End If
    If n = 1 Then
        Impostos2027_ResolverIBSUF = Util_AliquotaFracaoEstrita(Util_Campo(achada, DBIBSUF_ALIQ), DBIBSUF_ALIQ, _
                                                                siglaUF & " em " & Rtc_TextoData(data), False, ALIQ_MAX_IBS, erros)
    End If
End Function

' ==============================================================================
' Nível 3: Aliquotas_IBS_Municipal (opcional; seção 3.2)
'   município informado: linha dele que cobre a data; senão a referência
'   município vazio    : maior entre a referência e as linhas da UF que cobrem a data
' ==============================================================================
Public Function Impostos2027_ResolverIBSMun(ByVal regs As Collection, ByVal siglaUF As String, ByVal codIbge As String, _
                                            ByVal data As Date, ByVal refMun As Double, ByRef erros As Collection) As Double
    Dim reg As Object
    Dim ini As Date, fim As Date, temFim As Boolean
    Dim linha As Long
    Dim cod As String, uf As String
    Dim rotulo As String
    Dim cobertos As Object
    Dim aliq As Double
    Dim maior As Double
    Dim achou As Boolean
    Dim valorDoMun As Double

    Impostos2027_ResolverIBSMun = refMun
    If regs Is Nothing Then Exit Function
    If erros Is Nothing Then Set erros = New Collection

    siglaUF = UCase$(Trim$(siglaUF))
    codIbge = Trim$(codIbge)
    Set cobertos = NovoDicionario()
    maior = refMun

    For Each reg In regs
        linha = linha + 1
        uf = UCase$(Trim$(Util_Texto(Util_Campo(reg, DBIBSMUN_UF))))
        If uf = siglaUF Then
            cod = Util_Texto(Util_Campo(reg, DBIBSMUN_IBGE))
            rotulo = DB_ABA_IBS_MUN & " linha " & (linha + 1) & " (" & cod & ")"
            If Not Ibge_MunicipioValido(uf, cod) Then
                erros.Add rotulo & ": cod_ibge precisa ter 7 d" & ChrW(237) & "gitos e come" & ChrW(231) & "ar com " & _
                          Ibge_CodigoUF(uf) & " (UF " & uf & ")"
            ElseIf LerPeriodo(reg, DBIBSMUN_INICIO, DBIBSMUN_FIM, rotulo, ini, fim, temFim, erros) Then
                If Cobre(ini, fim, temFim, data) Then
                    If Len(codIbge) = 0 Or cod = codIbge Then
                        If cobertos.Exists(cod) Then
                            Err.Raise vbObjectError + ERR_RTC_VIGENCIA_SOBREPOSTA, FONTE, _
                                      "Mais de uma linha de " & DB_ABA_IBS_MUN & " cobre o munic" & ChrW(237) & "pio " & cod & _
                                      " em " & Rtc_TextoData(data) & "."
                        End If
                        aliq = Util_AliquotaFracaoEstrita(Util_Campo(reg, DBIBSMUN_ALIQ), DBIBSMUN_ALIQ, cod & " em " & Rtc_TextoData(data), _
                                                          False, ALIQ_MAX_IBS, erros)
                        cobertos.Add cod, aliq
                        If aliq > maior Then maior = aliq
                        If cod = codIbge Then
                            achou = True
                            valorDoMun = aliq
                        End If
                    End If
                End If
            End If
        End If
    Next reg

    If Len(codIbge) > 0 Then
        If achou Then Impostos2027_ResolverIBSMun = valorDoMun
    Else
        Impostos2027_ResolverIBSMun = maior
    End If
End Function

' ==============================================================================
' Colunas (RF-06)
' ==============================================================================
Private Function ColunasRegimes() As Variant
    ColunasRegimes = Array(DBREG_REGIME, DBREG_INICIO, DBREG_FIM, DBREG_CBS, DBREG_IBS_UF, DBREG_IBS_MUN)
End Function

Private Function ColunasIbsUF() As Variant
    ColunasIbsUF = Array(DBIBSUF_UF, DBIBSUF_INICIO, DBIBSUF_FIM, DBIBSUF_ALIQ)
End Function

Private Function ColunasIbsMun() As Variant
    ColunasIbsMun = Array(DBIBSMUN_IBGE, DBIBSMUN_UF, DBIBSMUN_INICIO, DBIBSMUN_FIM, DBIBSMUN_ALIQ)
End Function

Private Function ColunasMatriz() As Variant
    ColunasMatriz = Array(DBIMP_UF, DBIMP_SKU, DBIMP_ICMS, DBIMP_ST)
End Function

Private Function ColunasFederais() As Variant
    ColunasFederais = Array(DBIMP_SKU, DBIMP_IPI, DBIMP_REDUCAO_IBS_CBS, DBIMP_CALC_ICMS, DBIMP_CALC_IPI, _
                            DBIMP_CALC_ST, DBIMP_CALC_CBS, DBIMP_CALC_IBS)
End Function

' Confere, na conexão, as 3 abas obrigatórias e as 2 opcionais (se existirem).
Private Function FaltantesNaConexao(ByVal conn As Object, Optional ByRef outTemIbsUF As Boolean, _
                                    Optional ByRef outTemIbsMun As Boolean) As Collection
    Dim faltantes As New Collection

    ColunasDaAba conn, DB_ABA_REGIMES, ColunasRegimes(), True, faltantes
    ColunasDaAba conn, DB_ABA_IMPOSTOS_UF, ColunasMatriz(), True, faltantes
    ColunasDaAba conn, DB_ABA_IMPOSTOS_PRODUTO, ColunasFederais(), True, faltantes
    outTemIbsUF = ColunasDaAba(conn, DB_ABA_IBS_UF, ColunasIbsUF(), False, faltantes)
    outTemIbsMun = ColunasDaAba(conn, DB_ABA_IBS_MUN, ColunasIbsMun(), False, faltantes)
    Set FaltantesNaConexao = faltantes
End Function

' Abre a aba só com os campos (SELECT ... WHERE 1=0). Devolve se a aba existe.
' Aba obrigatória ausente, ou opcional com colunas faltando, entra em faltantes.
Private Function ColunasDaAba(ByVal conn As Object, ByVal aba As String, ByVal obrigatorias As Variant, _
                              ByVal abaObrigatoria As Boolean, ByVal faltantes As Collection) As Boolean
    Dim rs As Object
    Dim campos As Object
    Dim nome As Variant
    Dim j As Long
    Dim existe As Boolean

    Set campos = NovoDicionario()
    On Error Resume Next
    Set rs = conn.Execute("SELECT * FROM " & Ado_Aba(aba) & " WHERE 1=0")
    existe = (Err.Number = 0)
    Err.Clear
    If existe Then
        For j = 0 To rs.Fields.Count - 1
            campos(rs.Fields(j).Name) = True
        Next j
        rs.Close
    End If
    Err.Clear
    On Error GoTo 0

    If Not existe Then
        If abaObrigatoria Then faltantes.Add aba & " (aba ausente)"
        Exit Function
    End If
    For Each nome In obrigatorias
        If Not campos.Exists(CStr(nome)) Then faltantes.Add aba & "." & CStr(nome)
    Next nome
    ColunasDaAba = True
End Function

' Mesma conferência sobre registros em memória (usa as chaves da 1ª linha de
' cada coleção; coleção vazia não tem como ser conferida aqui).
Public Function Impostos2027_ColunasFaltantesEmRegistros(ByVal regsRegimes As Collection, ByVal regsIbsUF As Collection, _
                                                         ByVal regsIbsMun As Collection, ByVal regsMatriz As Collection, _
                                                         ByVal regsFederais As Collection) As Collection
    Dim faltantes As New Collection

    ChecarRegistros regsRegimes, DB_ABA_REGIMES, ColunasRegimes(), faltantes
    ChecarRegistros regsIbsUF, DB_ABA_IBS_UF, ColunasIbsUF(), faltantes
    ChecarRegistros regsIbsMun, DB_ABA_IBS_MUN, ColunasIbsMun(), faltantes
    ChecarRegistros regsMatriz, DB_ABA_IMPOSTOS_UF, ColunasMatriz(), faltantes
    ChecarRegistros regsFederais, DB_ABA_IMPOSTOS_PRODUTO, ColunasFederais(), faltantes
    Set Impostos2027_ColunasFaltantesEmRegistros = faltantes
End Function

Private Sub ChecarRegistros(ByVal regs As Collection, ByVal aba As String, ByVal obrigatorias As Variant, _
                            ByVal faltantes As Collection)
    Dim nome As Variant
    Dim primeiro As Object

    If regs Is Nothing Then Exit Sub
    If regs.Count = 0 Then Exit Sub
    Set primeiro = regs(1)
    For Each nome In obrigatorias
        If Not primeiro.Exists(CStr(nome)) Then faltantes.Add aba & "." & CStr(nome)
    Next nome
End Sub

Private Function MensagemColunas(ByVal faltantes As Collection) As String
    MensagemColunas = "A base de impostos n" & ChrW(227) & "o tem o que o demonstrativo de 2027 exige: " & _
                      Util_JuntarLista(faltantes, MAX_ITENS_MSG) & ". Use a base preparada para 2027 (data\Cerulean_DB_Impostos_2027.xlsx)."
End Function

' ==============================================================================
' Períodos de vigência
' ==============================================================================

' Lê início (obrigatório) e fim (opcional). Falhas vão para erros (1403).
Private Function LerPeriodo(ByVal reg As Object, ByVal campoIni As String, ByVal campoFim As String, _
                            ByVal rotulo As String, ByRef outIni As Date, ByRef outFim As Date, _
                            ByRef outTemFim As Boolean, ByVal erros As Collection) As Boolean
    Dim vIni As Variant, vFim As Variant
    Dim okIni As Boolean

    vIni = Util_Campo(reg, campoIni)
    vFim = Util_Campo(reg, campoFim)
    outTemFim = False

    okIni = Util_TentarData(vIni, outIni)
    If Not okIni Then
        erros.Add rotulo & ": " & campoIni & " vazio ou n" & ChrW(227) & "o " & ChrW(233) & " uma data (dd/mm/aaaa)"
        Exit Function
    End If
    If Len(Util_Texto(vFim)) > 0 Then
        If Not Util_TentarData(vFim, outFim) Then
            erros.Add rotulo & ": " & campoFim & " n" & ChrW(227) & "o " & ChrW(233) & " uma data (dd/mm/aaaa)"
            Exit Function
        End If
        If outFim < outIni Then
            erros.Add rotulo & ": " & campoFim & " anterior a " & campoIni
            Exit Function
        End If
        outTemFim = True
    End If
    LerPeriodo = True
End Function

Private Function Cobre(ByVal ini As Date, ByVal fim As Date, ByVal temFim As Boolean, ByVal data As Date) As Boolean
    If data < ini Then Exit Function
    If temFim Then
        If data > fim Then Exit Function
    End If
    Cobre = True
End Function

' ==============================================================================
' Erros acumulados (RF-05): uma mensagem só, até 20 itens e o total
' ==============================================================================
Private Sub LevantarAgregado(ByVal erros As Collection)
    Dim msg As String

    msg = "Dados inv" & ChrW(225) & "lidos na base de impostos de 2027 (" & erros.Count & " problema(s)): " & _
          Util_JuntarLista(erros, MAX_ITENS_MSG) & ". Corrija a base; nenhuma al" & ChrW(237) & "quota assume valor padr" & ChrW(227) & "o."
    Err.Raise vbObjectError + ERR_RTC_ALIQUOTA_INVALIDA, FONTE, msg
End Sub

Private Function NovoDicionario() As Object
    Dim d As Object

    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbTextCompare
    Set NovoDicionario = d
End Function
