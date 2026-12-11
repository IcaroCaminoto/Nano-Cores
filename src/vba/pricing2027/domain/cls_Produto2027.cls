VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsProduto2027"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ==============================================================================
' Módulo de Classe: clsProduto2027                                 [spec-015]
' Camada: Domain (PURA - pronta para DLL)
' Finalidade: Alíquotas efetivas e frações do Preço Final Caixa (PFC) de um SKU
'             em 2027 (spec-015, seção 3.3). O fator da operação e as exceções
'             (calc_*) entram ANTES do cálculo por dentro (RF-08), porque a CBS
'             e o IBS efetivos entram na base do ICMS, no beta do Preço de NF e
'             no gamma da Base IPI/ST.
'   Efetivas : x* = x * fator * (1 se calc_x, senão 0); CBS e IBS também * (1 - redução)
'   K     = 1 + cbs* + ibs*             beta  = icms* + (1 - icms*) / K
'   gamma = 1 / K                       D     = 1 + (ipi* + st*) * gamma
'   Frações do PFC: ICMS_d = icms*/D; CBS_d = cbs*(1-icms*)/(K D); IBS_d igual;
'                   IPI_d = ipi* gamma/D; ST_d = st* gamma/D
'   beta/D = 1 - CBS_d - IBS_d - IPI_d - ST_d  (Preço de NF / PFC)
' Regra DLL: sem objetos do Excel e sem MsgBox.
' ==============================================================================
Option Explicit

Private p_dto As clsAliquotas2027DTO
Private p_fator As Double

Private p_icms As Double            ' alíquotas efetivas (fração)
Private p_ipi As Double
Private p_st As Double
Private p_cbs As Double
Private p_ibsUF As Double
Private p_ibsMun As Double

Private p_K As Double
Private p_beta As Double
Private p_gamma As Double
Private p_D As Double

Private p_icmsD As Double           ' frações do PFC
Private p_cbsD As Double
Private p_ibsUFD As Double
Private p_ibsMunD As Double
Private p_ipiD As Double
Private p_stD As Double

' ==============================================================================
' Init: guarda o DTO e calcula com fator 1 (operação integral).
' ==============================================================================
Public Sub Init(ByVal dto As clsAliquotas2027DTO)
    If dto Is Nothing Then
        Err.Raise vbObjectError + 1403, "clsProduto2027", "Al" & ChrW(237) & "quotas de 2027 n" & ChrW(227) & "o informadas."
    End If
    Set p_dto = dto
    Call AplicarOperacao(1#)
End Sub

' ==============================================================================
' AplicarOperacao: recalcula tudo com o fator de CfOperações (D12).
' ==============================================================================
Public Sub AplicarOperacao(ByVal fator As Double)
    Dim red As Double

    If p_dto Is Nothing Then
        Err.Raise vbObjectError + 1403, "clsProduto2027", "Chame Init antes de AplicarOperacao."
    End If
    p_fator = fator
    red = 1# - p_dto.ReducaoIBSCBS

    p_icms = p_dto.ICMS * fator * Liga(p_dto.CalcICMS)
    p_ipi = p_dto.IPI * fator * Liga(p_dto.CalcIPI)
    p_st = p_dto.ST * fator * Liga(p_dto.CalcST)
    p_cbs = p_dto.CBS * red * fator * Liga(p_dto.CalcCBS)
    p_ibsUF = p_dto.IBSUF * red * fator * Liga(p_dto.CalcIBS)
    p_ibsMun = p_dto.IBSMun * red * fator * Liga(p_dto.CalcIBS)

    p_K = 1# + p_cbs + p_ibsUF + p_ibsMun
    p_beta = p_icms + (1# - p_icms) / p_K
    p_gamma = 1# / p_K
    p_D = 1# + (p_ipi + p_st) * p_gamma

    p_icmsD = p_icms / p_D
    p_cbsD = p_cbs * (1# - p_icms) / (p_K * p_D)
    p_ibsUFD = p_ibsUF * (1# - p_icms) / (p_K * p_D)
    p_ibsMunD = p_ibsMun * (1# - p_icms) / (p_K * p_D)
    p_ipiD = p_ipi * p_gamma / p_D
    p_stD = p_st * p_gamma / p_D
End Sub

Private Function Liga(ByVal calcula As Boolean) As Double
    If calcula Then Liga = 1# Else Liga = 0#
End Function

' ------------------------------------------------------------------------------
' Frações do PFC
' ------------------------------------------------------------------------------
Public Property Get ICMS() As Double
    ICMS = p_icmsD
End Property

Public Property Get CBS() As Double
    CBS = p_cbsD
End Property

Public Property Get IBS() As Double
    IBS = p_ibsUFD + p_ibsMunD
End Property

Public Property Get IBSUF() As Double
    IBSUF = p_ibsUFD
End Property

Public Property Get IBSMun() As Double
    IBSMun = p_ibsMunD
End Property

' Coluna CBS/IBS da CfPcfic (D18)
Public Property Get CBSIBS() As Double
    CBSIBS = p_cbsD + p_ibsUFD + p_ibsMunD
End Property

Public Property Get IPI() As Double
    IPI = p_ipiD
End Property

Public Property Get ST() As Double
    ST = p_stD
End Property

' Cadastrais, sem fator (colunas informativas IPIF e STF)
Public Property Get IPIFora() As Double
    IPIFora = p_dto.IPI
End Property

Public Property Get STFora() As Double
    STFora = p_dto.ST
End Property

' ------------------------------------------------------------------------------
' Fatores
' ------------------------------------------------------------------------------
Public Property Get Fator() As Double
    Fator = p_fator
End Property

Public Property Get K() As Double
    K = p_K
End Property

Public Property Get Beta() As Double
    Beta = p_beta
End Property

Public Property Get Gamma() As Double
    Gamma = p_gamma
End Property

Public Property Get D() As Double
    D = p_D
End Property

' T / PFC (valor sem IPI e ST)
Public Property Get FatorValorSemIPIST() As Double
    FatorValorSemIPIST = 1# / p_D
End Property

' V / PFC (valor líquido, base da CBS e do IBS)
Public Property Get FatorValorLiquido() As Double
    FatorValorLiquido = (1# - p_icms) / (p_K * p_D)
End Property

' Preço de NF / PFC (base da comissão e do acordo)
Public Property Get FatorPrecoNF() As Double
    FatorPrecoNF = p_beta / p_D
End Property

' Base IPI/ST / PFC
Public Property Get FatorBaseIPIST() As Double
    FatorBaseIPIST = p_gamma / p_D
End Property

Public Property Get TotalTributos() As Double
    TotalTributos = p_icmsD + p_cbsD + p_ibsUFD + p_ibsMunD + p_ipiD + p_stD
End Property
