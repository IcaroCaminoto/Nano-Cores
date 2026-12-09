' ==============================================================================
' Módulo de Pasta de Trabalho: ThisWorkbook                          [spec-010]
' Finalidade: Ao abrir o demonstrativo, recuperar ou conferir a identificação da
'             precificação (spec-010, Step 6):
'               - identificação gravada na mesma pasta: sincroniza a caixa da
'                 coluna A (e atualiza a origem em silêncio numa nova revisão,
'                 RF-17);
'               - identificação vinda de outra pasta: a caixa ganha a linha
'                 "(confirme a identificação)" (RF-14);
'               - sem identificação: recupera a do último .csv salvo deste
'                 demonstrativo, se a spec-011 estiver instalada (RF-13).
'             Nunca exibe formulário nem MsgBox e nunca impede a abertura.
'             Ao fechar, cancela o temporizador da barra de status (um
'             Application.OnTime pendente reabriria o arquivo).
' Dependências: mod_PriceTable_UiAdapter (PriceTable_AoAbrirDemonstrativo,
'               PriceTable_AoFecharDemonstrativo).
' Instalação: no Editor VBA, abra "ThisWorkbook" e cole as rotinas abaixo. Se o
'   arquivo de produção JÁ tiver Workbook_Open ou Workbook_BeforeClose, não crie
'   outra: copie apenas a linha "Call PriceTable_..." para dentro da existente.
' ==============================================================================
Option Explicit

Private Sub Workbook_Open()
    Call PriceTable_AoAbrirDemonstrativo
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    Call PriceTable_AoFecharDemonstrativo
End Sub
