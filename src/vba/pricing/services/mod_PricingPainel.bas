Attribute VB_Name = "mod_PricingPainel"
' ==============================================================================
' Módulo: mod_PricingPainel
' Camada: Excel Adapter (Precificação) - NÃO vai para a DLL
' Finalidade: Macro do botão "Opções" da aba TabelaCustos.
'   - Pricing_AbrirPainel : abre o frmPainelCerulean. O formulário monta os
'     botões a partir da TabelaRotinas (aba sys_config) no próprio
'     UserForm_Initialize, que roda quando a instância é criada; por isso não
'     há método de carga a chamar.
' Cada clique cria uma instância nova (UserForms.Add): o painel sempre relê a
' TabelaRotinas e não guarda estado de uma abertura para a outra.
' O formulário é aberto por nome (late binding), como nos outros adapters, para
' o projeto compilar mesmo sem ele.
' Botões: cada botão do painel é um clsBotaoDinamico (src/vba/pricing/domain),
' que roda Application.Run NomeMacro no clique. O painel continua aberto por
' baixo enquanto a rotina roda, e os formulários dela abrem por cima.
' Fechamento: se o painel se descarregar (Unload Me), não sobra nada a fazer;
' se só se esconder (Me.Hide), o Unload abaixo o descarrega.
' Dependência: o frmPainelCerulean usa o mod_WinAPI (FindWindow/SetWindowLong)
' para tirar a barra de título. Sem ela não há botão X, e por isso o painel
' precisa fechar pelos próprios botões.
' Instalação: no Editor VBA, Arquivo > Importar arquivo; depois, na forma
'   "Opções" da TabelaCustos, Atribuir macro > Pricing_AbrirPainel.
' ==============================================================================
Option Explicit

Private Const NOME_FORM_PAINEL As String = "frmPainelCerulean"

Public Sub Pricing_AbrirPainel()
    Dim frm As Object

    On Error Resume Next
    Set frm = VBA.UserForms.Add(NOME_FORM_PAINEL)      ' dispara o UserForm_Initialize
    On Error GoTo 0
    If frm Is Nothing Then
        MsgBox "Formul" & ChrW(225) & "rio """ & NOME_FORM_PAINEL & """ n" & ChrW(227) & _
               "o encontrado no projeto VBA.", vbCritical
        Exit Sub
    End If

    frm.Show vbModal
    If FormularioCarregado(frm) Then Unload frm          ' só quando o painel usou Me.Hide
    Set frm = Nothing
End Sub

' ==============================================================================
' Função: FormularioCarregado
' Finalidade: Saber se a instância ainda está na coleção UserForms, isto é, se o
'             painel não se descarregou com Unload Me. Comparar a referência
'             (Is) não recria o formulário.
' ==============================================================================
Private Function FormularioCarregado(ByVal frm As Object) As Boolean
    Dim i As Long
    For i = 0 To VBA.UserForms.Count - 1
        If VBA.UserForms(i) Is frm Then
            FormularioCarregado = True
            Exit Function
        End If
    Next i
End Function
