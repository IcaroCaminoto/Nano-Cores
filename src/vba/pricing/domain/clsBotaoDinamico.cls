VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsBotaoDinamico"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ==========================================
' Módulo de Classe: clsBotaoDinamico
' ==========================================
Option Explicit

' Intercepta os eventos de botões do formulário
Public WithEvents Botao As MSForms.CommandButton
Attribute Botao.VB_VarHelpID = -1

' Variável para guardar o nome da macro que o botão deve rodar
Public NomeMacro As String

Private Sub Botao_Click()
    ' Quando o usuário clica no botão gerado, ele roda a macro associada.
    ' A chamada leva o nome deste arquivo: com outro demonstrativo aberto (2026 e
    ' 2027 têm macros de mesmo nome), a macro roda sempre no arquivo do painel.
    ' O painel continua aberto por baixo enquanto a rotina roda.
    Dim nomeDaMacro As String
    nomeDaMacro = Trim$(NomeMacro)
    If Len(nomeDaMacro) = 0 Then
        MsgBox "Este bot" & ChrW(227) & "o n" & ChrW(227) & "o tem macro associada na TabelaRotinas.", vbExclamation
        Exit Sub
    End If

    ' O tratamento pega a macro inexistente e também um erro não tratado dentro dela.
    On Error GoTo Falha
    Application.Run "'" & ThisWorkbook.Name & "'!" & nomeDaMacro
    Exit Sub

Falha:
    MsgBox "A macro """ & nomeDaMacro & """ n" & ChrW(227) & "o p" & ChrW(244) & "de ser executada ou parou com erro." & vbCrLf & vbCrLf & _
           "Confira o nome na TabelaRotinas (aba sys_config)." & vbCrLf & vbCrLf & _
           "Erro " & Err.Number & ": " & Err.Description, vbExclamation
End Sub
