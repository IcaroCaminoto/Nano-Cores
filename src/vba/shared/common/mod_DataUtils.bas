Attribute VB_Name = "mod_DataUtils"
' ==============================================================================
' Módulo: mod_DataUtils
' Camada: Shared (PURA - pronta para DLL)
' Finalidade: Conversões de valores comuns à camada de dados e ao motor.
' Regra DLL: nenhum objeto do Excel (Range, Worksheet, Application,
'            ThisWorkbook) e nenhuma MsgBox neste módulo.
' ==============================================================================

Option Explicit

' Texto aparado; "" para vazio, nulo ou erro (#N/D etc.)
Public Function Util_Texto(ByVal valor As Variant) As String
    If IsError(valor) Or IsEmpty(valor) Or IsNull(valor) Then Exit Function
    If IsObject(valor) Then Exit Function
    Util_Texto = Trim$(CStr(valor))
End Function

' Chave de SKU comparável entre planilha (texto ou número) e base (número):
' 40001 (Double) e "40001" (texto) geram a mesma chave.
Public Function Util_ChaveSKU(ByVal valor As Variant) As String
    Util_ChaveSKU = Util_Texto(valor)
End Function

' Número digitado numa célula (respeita a localidade: "0,18" = 0,18 em pt-BR).
' Substitui Val(), que ignora a vírgula decimal.
Public Function Util_ToDouble(ByVal valor As Variant) As Double
    If IsError(valor) Or IsEmpty(valor) Or IsNull(valor) Then Exit Function
    If IsObject(valor) Then Exit Function
    If IsNumeric(valor) Then Util_ToDouble = CDbl(valor)
End Function

' Número vindo de uma base via ADO. Colunas mistas (IMEX=1) chegam como texto
' com ponto decimal ("0.065"); CDbl leria "65" em pt-BR, por isso o texto é
' convertido com Val() (que sempre usa ponto), aceitando também vírgula.
Public Function Util_NumeroDaBase(ByVal valor As Variant) As Double
    Dim s As String
    If IsError(valor) Or IsEmpty(valor) Or IsNull(valor) Then Exit Function
    If IsObject(valor) Then Exit Function
    If VarType(valor) = vbString Then
        s = Trim$(valor)
        If Len(s) = 0 Then Exit Function
        If InStr(s, ",") > 0 And InStr(s, ".") = 0 Then s = Replace(s, ",", ".")
        Util_NumeroDaBase = Val(s)
    ElseIf IsNumeric(valor) Then
        Util_NumeroDaBase = CDbl(valor)
    End If
End Function

' True se o valor vindo da base É um número (nulo, vazio, erro e texto como
' "abc" ou "R$ 5" não são). Aceita "12.5" e "12,5". Usado para decidir se um
' custo/valor da base é válido antes de converter com Util_NumeroDaBase.
Public Function Util_EhNumeroDaBase(ByVal valor As Variant) As Boolean
    Dim s As String
    Dim c As String
    Dim inicio As Long, i As Long
    Dim pontos As Long, digitos As Long

    If IsError(valor) Or IsEmpty(valor) Or IsNull(valor) Then Exit Function
    If IsObject(valor) Then Exit Function

    If VarType(valor) <> vbString Then
        Util_EhNumeroDaBase = IsNumeric(valor)
        Exit Function
    End If

    s = Trim$(valor)
    If Len(s) = 0 Then Exit Function
    If InStr(s, ",") > 0 And InStr(s, ".") = 0 Then s = Replace(s, ",", ".")

    inicio = 1
    c = Left$(s, 1)
    If c = "-" Or c = "+" Then inicio = 2

    For i = inicio To Len(s)
        c = Mid$(s, i, 1)
        If c = "." Then
            pontos = pontos + 1
            If pontos > 1 Then Exit Function
        ElseIf c >= "0" And c <= "9" Then
            digitos = digitos + 1
        Else
            Exit Function
        End If
    Next i
    Util_EhNumeroDaBase = (digitos > 0)
End Function

' Alíquota em fração; valores > 1 são pontos percentuais (7,6 -> 0,076)
Public Function Util_NormalizarAliquota(ByVal valor As Variant) As Double
    Dim v As Double
    v = Util_NumeroDaBase(valor)
    If v > 1# Then v = v / 100#
    Util_NormalizarAliquota = v
End Function

' "Não" (qualquer caixa) -> True. Vazio, "Sim" ou ausente -> False.
Public Function Util_EhNao(ByVal valor As Variant) As Boolean
    Util_EhNao = (StrComp(Util_Texto(valor), "N" & ChrW(227) & "o", vbTextCompare) = 0)
End Function

Public Function Util_ArquivoExiste(ByVal caminho As String) As Boolean
    If Len(caminho) = 0 Then Exit Function
    On Error Resume Next
    Util_ArquivoExiste = (Len(Dir(caminho)) > 0)
    If Err.Number <> 0 Then Util_ArquivoExiste = False
    On Error GoTo 0
End Function

' Valor de um campo de registro ADO (Scripting.Dictionary campo -> valor);
' Empty se o campo não existir na base ou vier nulo.
Public Function Util_Campo(ByVal registro As Object, ByVal nomeCampo As String) As Variant
    If registro Is Nothing Then Exit Function
    If Not registro.Exists(nomeCampo) Then Exit Function
    If IsNull(registro(nomeCampo)) Then Exit Function
    Util_Campo = registro(nomeCampo)
End Function

' Junta os itens de uma Collection de textos ("a, b, c"), limitado a maxItens
Public Function Util_JuntarLista(ByVal itens As Collection, Optional ByVal maxItens As Long = 15) As String
    Dim item As Variant
    Dim n As Long
    Dim s As String

    For Each item In itens
        n = n + 1
        If n > maxItens Then
            s = s & " (+" & (itens.Count - maxItens) & ")"
            Exit For
        End If
        If Len(s) > 0 Then s = s & ", "
        s = s & CStr(item)
    Next item
    Util_JuntarLista = s
End Function

' ==============================================================================
' spec-015 (demonstrativo de 2027): leitura estrita de alíquotas e datas.
' Funções novas; nenhuma das anteriores muda de comportamento.
' ==============================================================================

' ------------------------------------------------------------------------------
' Util_AliquotaFracaoEstrita (RF-05)
' Finalidade: Ler uma alíquota JÁ em fração, sem a heurística "> 1 divide por
'             100" de Util_NormalizarAliquota. Nunca assume zero para um valor
'             inválido: a falha é acumulada em erros e a função devolve 0.
' Parâmetros:
'   - valor: célula/campo da base (número, ou texto com ponto ou vírgula)
'   - campo, chave: aparecem na mensagem (por exemplo "aliquota_icms", "PR/40001")
'   - permiteVazio: True = vazio vale 0 (campo opcional); False = vazio é erro
'   - maximo: teto do campo, em fração (inclusive)
'   - erros: Collection de textos; criada aqui se estiver Nothing
' Erros acumulados: vazio obrigatório, texto não numérico, negativo, acima do teto.
' ------------------------------------------------------------------------------
Public Function Util_AliquotaFracaoEstrita(ByVal valor As Variant, ByVal campo As String, ByVal chave As String, _
                                           ByVal permiteVazio As Boolean, ByVal maximo As Double, _
                                           ByRef erros As Collection) As Double
    Dim s As String
    Dim v As Double
    Dim rotulo As String

    If erros Is Nothing Then Set erros = New Collection
    rotulo = campo & " (" & chave & "): "

    If IsObject(valor) Then
        erros.Add rotulo & "valor inv" & ChrW(225) & "lido"
        Exit Function
    End If
    If IsError(valor) Then
        erros.Add rotulo & "c" & ChrW(233) & "lula com erro (#N/D, #VALOR! etc.)"
        Exit Function
    End If

    If IsEmpty(valor) Or IsNull(valor) Then
        If Not permiteVazio Then erros.Add rotulo & "obrigat" & ChrW(243) & "rio e est" & ChrW(225) & " vazio"
        Exit Function
    End If

    If VarType(valor) = vbString Then
        s = Trim$(valor)
        If Len(s) = 0 Then
            If Not permiteVazio Then erros.Add rotulo & "obrigat" & ChrW(243) & "rio e est" & ChrW(225) & " vazio"
            Exit Function
        End If
        If Not Util_EhNumeroDaBase(s) Then
            erros.Add rotulo & """" & s & """ n" & ChrW(227) & "o " & ChrW(233) & " um n" & ChrW(250) & "mero"
            Exit Function
        End If
        v = Util_NumeroDaBase(s)
    ElseIf VarType(valor) = vbBoolean Then
        erros.Add rotulo & "valor l" & ChrW(243) & "gico n" & ChrW(227) & "o " & ChrW(233) & " um n" & ChrW(250) & "mero"
        Exit Function
    ElseIf IsNumeric(valor) Then
        v = CDbl(valor)
    Else
        erros.Add rotulo & "n" & ChrW(227) & "o " & ChrW(233) & " um n" & ChrW(250) & "mero"
        Exit Function
    End If

    If v < 0# Then
        erros.Add rotulo & "negativo (" & Util_TextoNumero(v) & ")"
        Exit Function
    End If
    If v > maximo Then
        erros.Add rotulo & Util_TextoNumero(v) & " acima do m" & ChrW(225) & "ximo permitido (" & Util_TextoNumero(maximo) & _
                  "); as al" & ChrW(237) & "quotas de 2027 s" & ChrW(227) & "o fra" & ChrW(231) & ChrW(245) & "es (12% = 0,12)"
        Exit Function
    End If
    Util_AliquotaFracaoEstrita = v
End Function

' Número com vírgula decimal, sem depender da localidade (só para mensagens)
Private Function Util_TextoNumero(ByVal v As Double) As String
    Util_TextoNumero = Replace(Trim$(Str$(v)), ".", ",")
End Function

' ------------------------------------------------------------------------------
' Util_TentarData
' Finalidade: Converter para Date, sem depender da localidade do Windows:
'   - Date do VBA; serial do Excel (Double/Long, a partir de 61 = 01/03/1900);
'   - texto dd/mm/aaaa, d/m/aaaa ou aaaa-mm-dd (com hora depois, que é ignorada);
'   - texto só de dígitos com 5 a 7 algarismos = serial do Excel (colunas mistas
'     lidas por ADO com IMEX=1 trazem os números como texto).
' Retorno: True se converteu; outData recebe só a parte da data. Dia ou mês
'          impossível (31/02) devolve False.
' ------------------------------------------------------------------------------
Public Function Util_TentarData(ByVal valor As Variant, ByRef outData As Date) As Boolean
    Dim d As Double

    If IsObject(valor) Then Exit Function
    If IsError(valor) Or IsEmpty(valor) Or IsNull(valor) Then Exit Function

    Select Case VarType(valor)
        Case vbDate
            d = Int(CDbl(valor))
            If d < 1# Then Exit Function
            outData = CDate(d)
            Util_TentarData = True
        Case vbDouble, vbSingle, vbLong, vbInteger, vbCurrency, vbDecimal, vbByte
            Util_TentarData = SerialParaData(CDbl(valor), outData)
        Case vbString
            Util_TentarData = TextoParaData(Trim$(CStr(valor)), outData)
    End Select
End Function

Private Function SerialParaData(ByVal serial As Double, ByRef outData As Date) As Boolean
    serial = Int(serial)
    If serial < 61# Or serial > 2958465# Then Exit Function
    outData = CDate(serial)
    SerialParaData = True
End Function

Private Function TextoParaData(ByVal s As String, ByRef outData As Date) As Boolean
    Dim partes() As String
    Dim corte As Long
    Dim a As Long, m As Long, dia As Long
    Dim t As Date

    If Len(s) = 0 Then Exit Function

    ' só dígitos: serial do Excel guardado como texto
    If Not (s Like "*[!0-9]*") Then
        If Len(s) >= 5 And Len(s) <= 7 Then TextoParaData = SerialParaData(CDbl(s), outData)
        Exit Function
    End If

    ' hora depois da data: ignorada
    corte = InStr(1, s, " ")
    If corte = 0 Then corte = InStr(1, s, "T")
    If corte > 0 Then s = Left$(s, corte - 1)

    If InStr(1, s, "/") > 0 Then                         ' dd/mm/aaaa
        partes = Split(s, "/")
        If UBound(partes) <> 2 Then Exit Function
        If Not ParteNumerica(partes(0), 1, 2) Or Not ParteNumerica(partes(1), 1, 2) Or Not ParteNumerica(partes(2), 4, 4) Then Exit Function
        dia = CLng(partes(0)): m = CLng(partes(1)): a = CLng(partes(2))
    ElseIf InStr(1, s, "-") > 0 Then                     ' aaaa-mm-dd
        partes = Split(s, "-")
        If UBound(partes) <> 2 Then Exit Function
        If Not ParteNumerica(partes(0), 4, 4) Or Not ParteNumerica(partes(1), 1, 2) Or Not ParteNumerica(partes(2), 1, 2) Then Exit Function
        a = CLng(partes(0)): m = CLng(partes(1)): dia = CLng(partes(2))
    Else
        Exit Function
    End If

    If a < 1900 Or a > 9999 Or m < 1 Or m > 12 Or dia < 1 Or dia > 31 Then Exit Function
    t = DateSerial(a, m, dia)
    If Year(t) <> a Or Month(t) <> m Or Day(t) <> dia Then Exit Function    ' 31/02 viraria 03/03
    outData = t
    TextoParaData = True
End Function

Private Function ParteNumerica(ByVal s As String, ByVal minLen As Long, ByVal maxLen As Long) As Boolean
    If Len(s) < minLen Or Len(s) > maxLen Then Exit Function
    ParteNumerica = Not (s Like "*[!0-9]*")
End Function
