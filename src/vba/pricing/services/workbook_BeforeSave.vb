' ==============================================================================
' Módulo de Pasta de Trabalho: ThisWorkbook                 [spec-010, RF-19]
' Finalidade: Bloquear o "Salvar como" do Excel no demonstrativo. Outra tabela
'             nasce pelo Nano Cores Engine, e a próxima revisão desta tabela
'             pelo botão Nova revisão (PriceTable_NovaRevisao), que libera o
'             SaveAs só durante a própria execução. O Ctrl+S comum continua
'             livre. Um arquivo aberto como somente leitura também cai no aviso.
' Dependências: mod_PriceTable_UiAdapter (PriceTable_AntesDeSalvar).
' Instalação: no Editor VBA, abra "ThisWorkbook" e cole a rotina abaixo. Se o
'   arquivo de produção JÁ tiver Workbook_BeforeSave, não crie outra: copie
'   apenas a linha "Call PriceTable_AntesDeSalvar(SaveAsUI, Cancel)" para o
'   INÍCIO da existente.
' ==============================================================================
Option Explicit

Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, Cancel As Boolean)
    Call PriceTable_AntesDeSalvar(SaveAsUI, Cancel)
End Sub
