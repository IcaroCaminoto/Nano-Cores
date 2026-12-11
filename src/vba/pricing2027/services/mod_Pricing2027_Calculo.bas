Attribute VB_Name = "mod_Pricing2027_Calculo"
' ==============================================================================
' Módulo: mod_Pricing2027_Calculo                                  [spec-015]
' Camada: Pricing Core (PURA - pronta para DLL)
' Finalidade: Cálculo de uma linha da CfPcfic de 2027 (seções 3.4 e 3.5):
'             encargos, Preço Final Caixa a partir de cada âncora e margem.
'             É a peça que migra para a DLL (Action precificacao2027.recalcular).
' Modelo (frações do PFC; fp = clsProduto2027.FatorPrecoNF = beta/D):
'   E   = frete + outros + (comissão + acordo) * fp + ICMS + CBS/IBS + IPI + ST
'   PFC = Custo / (1 - E - M)         M = 1 - E - Custo / PFC
'   Âncora -> PFC: Margem: Custo/(1-E-M); PFC: âncora; PFU: âncora*Qtd;
'                  PNC: âncora/fp; PNU: âncora*Qtd/fp
' Regra DLL: sem objetos do Excel, sem acesso a planilha e sem MsgBox.
' ==============================================================================

Option Explicit

' ==============================================================================
' Calc2027_Encargos (seção 3.4)
' Parâmetros: frete, comissao, acordo e outros são alíquotas (fração). Frete e
'   outros incidem sobre o PFC; comissão e acordo, sobre o Preço de NF (D4, D5).
' ==============================================================================
Public Function Calc2027_Encargos(ByVal frete As Double, ByVal comissao As Double, ByVal acordo As Double, _
                                  ByVal outros As Double, ByVal prod As clsProduto2027) As Double
    Calc2027_Encargos = frete + outros + (comissao + acordo) * prod.FatorPrecoNF + _
                        prod.ICMS + prod.CBSIBS + prod.IPI + prod.ST
End Function

' ==============================================================================
' Calc2027_PFCDaAncora (seção 3.5)
' Retorno: True se outPFC é um Preço Final Caixa válido (> 0).
'   False com outLimpar = False : linha ignorada (custo <= 0, Qtd <= 0 num modo
'                                 unitário, modo desconhecido): nada é alterado.
'   False com outLimpar = True  : derivadas devem ser limpas (divisor <= 0,
'                                 fator do Preço de NF <= 0 ou PFC <= 0).
' ==============================================================================
Public Function Calc2027_PFCDaAncora(ByVal modo As String, ByVal ancora As Double, ByVal custo As Double, _
                                     ByVal qtd As Double, ByVal encargos As Double, ByVal fatorPrecoNF As Double, _
                                     ByRef outPFC As Double, Optional ByRef outLimpar As Boolean) As Boolean
    Dim divisor As Double

    outPFC = 0#
    outLimpar = False
    If custo <= 0# Then Exit Function

    Select Case modo
        Case MODO_MARGEM_BRUTA
            divisor = 1# - (encargos + ancora)
            If divisor <= 0# Then outLimpar = True: Exit Function
            outPFC = custo / divisor

        Case MODO_PRECO_FINAL_CAIXA
            outPFC = ancora

        Case MODO_PRECO_FINAL_UNITARIO
            If qtd <= 0# Then Exit Function
            outPFC = ancora * qtd

        Case MODO_PRECO_NF_CAIXA
            If fatorPrecoNF <= 0# Then outLimpar = True: Exit Function
            outPFC = ancora / fatorPrecoNF

        Case MODO_PRECO_NF_UNITARIO
            If qtd <= 0# Then Exit Function
            If fatorPrecoNF <= 0# Then outLimpar = True: Exit Function
            outPFC = ancora * qtd / fatorPrecoNF

        Case Else
            Exit Function
    End Select

    If outPFC <= 0# Then
        outPFC = 0#
        outLimpar = True
        Exit Function
    End If
    Calc2027_PFCDaAncora = True
End Function

' Margem (fração do PFC): M = 1 - E - Custo / PFC (D10). Vale em todos os modos.
Public Function Calc2027_Margem(ByVal custo As Double, ByVal encargos As Double, ByVal pfc As Double) As Double
    Calc2027_Margem = 1# - encargos - custo / pfc
End Function
