VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsAliquotas2027DTO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ==============================================================================
' Módulo de Classe: clsAliquotas2027DTO                            [spec-015]
' Camada: Domain DTO (PURA - pronta para DLL)
' Finalidade: Alíquotas de um SKU em 2027, já resolvidas pela pinça (data, UF,
'             município, SKU). Tudo em fração, sem fator de operação nem
'             exceção aplicados (isso é do clsProduto2027).
'   ICMS, ST   : Matriz_ICMS_ST (ST = aliquota_st_rtc, se preenchida)
'   IPI        : Impostos_Federais
'   CBS        : referência da vigência (Regimes_Vigencia)
'   IBSUF, IBSMun : IBS estadual e municipal já escolhidos para a UF e o município
'   ReducaoIBSCBS : redução do SKU, de 0 a 1 (cClassTrib)
'   Calc*      : False quando a base diz "Não" para o imposto
' ==============================================================================
Option Explicit

Public Chave As String
Public ICMS As Double
Public IPI As Double
Public ST As Double
Public CBS As Double
Public IBSUF As Double
Public IBSMun As Double
Public ReducaoIBSCBS As Double
Public ClassTrib As String
Public CalcICMS As Boolean
Public CalcIPI As Boolean
Public CalcST As Boolean
Public CalcCBS As Boolean
Public CalcIBS As Boolean

Private Sub Class_Initialize()
    CalcICMS = True
    CalcIPI = True
    CalcST = True
    CalcCBS = True
    CalcIBS = True
End Sub
