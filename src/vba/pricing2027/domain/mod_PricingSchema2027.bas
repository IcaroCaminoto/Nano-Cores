Attribute VB_Name = "mod_PricingSchema2027"
' ==============================================================================
' Módulo: mod_PricingSchema2027                                    [spec-015]
' Camada: Domain Schema (PURA - pronta para DLL)
' Finalidade: Identificadores, nomes de coluna e de campo, tetos de alíquota,
'             modos-âncora e códigos de erro do regime de 2027 (Reforma
'             Tributária: ICMS + IPI + ST + CBS + IBS). Complementa o
'             mod_PricingSchema, que continua sendo a fonte das colunas e dos
'             modos comuns aos dois demonstrativos e NÃO é alterado.
' Regra DLL: nenhum objeto do Excel e nenhuma MsgBox neste módulo. Valores
'            ASCII e estáveis, que serão os mesmos na DLL.
' Encoding: nomes de coluna acentuados via ChrW (skill encoding-rules).
' ==============================================================================

Option Explicit

' ------------------------------------------------------------------------------
' RF-01: regime e modos-âncora
' ------------------------------------------------------------------------------
Public Const REGIME_RTC As String = "RTC_2027"
Public Const DATA_INICIO_RTC As Date = #1/1/2027#

Public Const MODO_PRECO_NF_CAIXA As String = "PRECO_NF_CAIXA"
Public Const MODO_PRECO_NF_UNITARIO As String = "PRECO_NF_UNITARIO"

' ------------------------------------------------------------------------------
' RF-05: tetos da leitura estrita (fração)
' ------------------------------------------------------------------------------
Public Const ALIQ_MAX_ICMS As Double = 0.4
Public Const ALIQ_MAX_IPI As Double = 0.5
Public Const ALIQ_MAX_ST As Double = 0.5
Public Const ALIQ_MAX_CBS As Double = 0.3
Public Const ALIQ_MAX_IBS As Double = 0.3
Public Const REDUCAO_MAX As Double = 1#

' ------------------------------------------------------------------------------
' Abas e campos da base de impostos (Input Contracts 01 a 04)
' ------------------------------------------------------------------------------
Public Const DB_ABA_REGIMES As String = "Regimes_Vigencia"
Public Const DB_ABA_IBS_UF As String = "Aliquotas_IBS_UF"
Public Const DB_ABA_IBS_MUN As String = "Aliquotas_IBS_Municipal"

Public Const DBREG_REGIME As String = "regime"
Public Const DBREG_INICIO As String = "inicio_vigencia"
Public Const DBREG_FIM As String = "fim_vigencia"
Public Const DBREG_CBS As String = "aliquota_cbs"
Public Const DBREG_IBS_UF As String = "aliquota_ibs_uf"
Public Const DBREG_IBS_MUN As String = "aliquota_ibs_mun"

Public Const DBIBSUF_UF As String = "uf"
Public Const DBIBSUF_INICIO As String = "inicio_vigencia"
Public Const DBIBSUF_FIM As String = "fim_vigencia"
Public Const DBIBSUF_ALIQ As String = "aliquota_ibs_uf"

Public Const DBIBSMUN_IBGE As String = "cod_ibge"
Public Const DBIBSMUN_UF As String = "uf"
Public Const DBIBSMUN_NOME As String = "municipio"
Public Const DBIBSMUN_INICIO As String = "inicio_vigencia"
Public Const DBIBSMUN_FIM As String = "fim_vigencia"
Public Const DBIBSMUN_ALIQ As String = "aliquota_ibs_mun"

Public Const DBIMP_ST_RTC As String = "aliquota_st_rtc"
Public Const DBIMP_REDUCAO_IBS_CBS As String = "reducao_ibs_cbs"
Public Const DBIMP_CCLASS_TRIB As String = "cclass_trib"
Public Const DBIMP_CALC_CBS As String = "calc_cbs"
Public Const DBIMP_CALC_IBS As String = "calc_ibs"

' ------------------------------------------------------------------------------
' Nomes definidos do demonstrativo de 2027 (Input Contract 05)
' ------------------------------------------------------------------------------
Public Const NOME_CFG_DATA_VIGENCIA As String = "cfg_DataVigencia"
Public Const NOME_CFG_MUNICIPIO As String = "cfg_MunicipioIBGE"
Public Const NOME_CFG_REGIME As String = "cfg_RegimeModelo"

' ------------------------------------------------------------------------------
' Códigos de erro 1401-1407 (somar vbObjectError ao levantar)
' ------------------------------------------------------------------------------
Public Const ERR_RTC_SEM_VIGENCIA As Long = 1401
Public Const ERR_RTC_COLUNA_AUSENTE As Long = 1402
Public Const ERR_RTC_ALIQUOTA_INVALIDA As Long = 1403
Public Const ERR_RTC_DATA_VIGENCIA As Long = 1404
Public Const ERR_RTC_VIGENCIA_SOBREPOSTA As Long = 1405
Public Const ERR_RTC_MUNICIPIO_INVALIDO As Long = 1406
Public Const ERR_RTC_HERANCA_INVALIDA As Long = 1407

' ------------------------------------------------------------------------------
' Colunas da CfPcfic de 2027 que mudam em relação a 2026 (Output Contract 01)
' ------------------------------------------------------------------------------
Public Function Col_CBSIBS() As String
    Col_CBSIBS = "CBS/IBS"
End Function

Public Function Col_PrecoNFCaixa() As String
    Col_PrecoNFCaixa = "Pre" & ChrW(231) & "o NF Caixa"                  ' Preço NF Caixa
End Function

Public Function Col_PrecoNFUnitario() As String
    Col_PrecoNFUnitario = "Pre" & ChrW(231) & "o NF Unit" & ChrW(225) & "rio"   ' Preço NF Unitário
End Function

' ==============================================================================
' Modos-âncora de 2027 (RF-01)
' ==============================================================================
Public Function ModoPorColuna2027(ByVal nomeColuna As String) As String
    Select Case nomeColuna
        Case Col_MargemBruta():         ModoPorColuna2027 = MODO_MARGEM_BRUTA
        Case Col_PrecoFinalCaixa():     ModoPorColuna2027 = MODO_PRECO_FINAL_CAIXA
        Case Col_PrecoFinalUnitario():  ModoPorColuna2027 = MODO_PRECO_FINAL_UNITARIO
        Case Col_PrecoNFCaixa():        ModoPorColuna2027 = MODO_PRECO_NF_CAIXA
        Case Col_PrecoNFUnitario():     ModoPorColuna2027 = MODO_PRECO_NF_UNITARIO
        Case Else:                      ModoPorColuna2027 = vbNullString
    End Select
End Function

Public Function ColunaAncoraDoModo2027(ByVal modo As String) As String
    Select Case modo
        Case MODO_MARGEM_BRUTA:         ColunaAncoraDoModo2027 = Col_MargemBruta()
        Case MODO_PRECO_FINAL_CAIXA:    ColunaAncoraDoModo2027 = Col_PrecoFinalCaixa()
        Case MODO_PRECO_FINAL_UNITARIO: ColunaAncoraDoModo2027 = Col_PrecoFinalUnitario()
        Case MODO_PRECO_NF_CAIXA:       ColunaAncoraDoModo2027 = Col_PrecoNFCaixa()
        Case MODO_PRECO_NF_UNITARIO:    ColunaAncoraDoModo2027 = Col_PrecoNFUnitario()
        Case Else:                      ColunaAncoraDoModo2027 = vbNullString
    End Select
End Function

Public Function TodosOsModos2027() As Variant
    TodosOsModos2027 = Array(MODO_MARGEM_BRUTA, MODO_PRECO_FINAL_CAIXA, MODO_PRECO_FINAL_UNITARIO, _
                             MODO_PRECO_NF_CAIXA, MODO_PRECO_NF_UNITARIO)
End Function

Public Function ModoValido2027(ByVal modo As String) As Boolean
    ModoValido2027 = (Len(ColunaAncoraDoModo2027(modo)) > 0)
End Function

' Traduz os modos de 2026 (usados pelo código compartilhado) para os de 2027.
Public Function Modo2027_Normalizar(ByVal modo As String) As String
    Select Case modo
        Case MODO_PRECO_BASE_CAIXA:     Modo2027_Normalizar = MODO_PRECO_NF_CAIXA
        Case MODO_PRECO_BASE_UNITARIO:  Modo2027_Normalizar = MODO_PRECO_NF_UNITARIO
        Case Else:                      Modo2027_Normalizar = modo
    End Select
End Function

' ==============================================================================
' Código IBGE da UF (2 primeiros dígitos do código do município)
' Retorno: "" se a sigla não existir.
' ==============================================================================
Public Function Ibge_CodigoUF(ByVal siglaUF As String) As String
    Select Case UCase$(Trim$(siglaUF))
        Case "RO": Ibge_CodigoUF = "11"
        Case "AC": Ibge_CodigoUF = "12"
        Case "AM": Ibge_CodigoUF = "13"
        Case "RR": Ibge_CodigoUF = "14"
        Case "PA": Ibge_CodigoUF = "15"
        Case "AP": Ibge_CodigoUF = "16"
        Case "TO": Ibge_CodigoUF = "17"
        Case "MA": Ibge_CodigoUF = "21"
        Case "PI": Ibge_CodigoUF = "22"
        Case "CE": Ibge_CodigoUF = "23"
        Case "RN": Ibge_CodigoUF = "24"
        Case "PB": Ibge_CodigoUF = "25"
        Case "PE": Ibge_CodigoUF = "26"
        Case "AL": Ibge_CodigoUF = "27"
        Case "SE": Ibge_CodigoUF = "28"
        Case "BA": Ibge_CodigoUF = "29"
        Case "MG": Ibge_CodigoUF = "31"
        Case "ES": Ibge_CodigoUF = "32"
        Case "RJ": Ibge_CodigoUF = "33"
        Case "SP": Ibge_CodigoUF = "35"
        Case "PR": Ibge_CodigoUF = "41"
        Case "SC": Ibge_CodigoUF = "42"
        Case "RS": Ibge_CodigoUF = "43"
        Case "MS": Ibge_CodigoUF = "50"
        Case "MT": Ibge_CodigoUF = "51"
        Case "GO": Ibge_CodigoUF = "52"
        Case "DF": Ibge_CodigoUF = "53"
        Case Else: Ibge_CodigoUF = vbNullString
    End Select
End Function

' ==============================================================================
' Código de município válido para a UF (RF-03): 7 dígitos e os 2 primeiros
' iguais ao código IBGE da UF. Texto vazio NÃO é válido aqui (o município é
' opcional; quem chama decide antes).
' ==============================================================================
Public Function Ibge_MunicipioValido(ByVal siglaUF As String, ByVal codIbge As String) As Boolean
    Dim uf As String

    codIbge = Trim$(codIbge)
    If Len(codIbge) <> 7 Then Exit Function
    If codIbge Like "*[!0-9]*" Then Exit Function
    uf = Ibge_CodigoUF(siglaUF)
    If Len(uf) = 0 Then Exit Function
    Ibge_MunicipioValido = (Left$(codIbge, 2) = uf)
End Function

' Data no formato dd/mm/aaaa, sem depender da localidade do Windows.
Public Function Rtc_TextoData(ByVal d As Date) As String
    Rtc_TextoData = Right$("0" & CStr(Day(d)), 2) & "/" & Right$("0" & CStr(Month(d)), 2) & "/" & CStr(Year(d))
End Function

' Número do erro da faixa 1401-1407 a partir de Err.Number; 0 se for de outra faixa.
Public Function Rtc_CodigoDoErro(ByVal errNumber As Long) As Long
    Dim n As Double

    n = CDbl(errNumber) - CDbl(vbObjectError)
    If n >= ERR_RTC_SEM_VIGENCIA And n <= ERR_RTC_HERANCA_INVALIDA Then Rtc_CodigoDoErro = CLng(n)
End Function
