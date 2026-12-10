# Guia de Testes por Spec

Roteiro para testar o `Nano_Cores_CoreEngine.xlsm` e o `Demonstrativo de Precificacao.xlsm` sempre que uma spec nova for implementada.

**Princípio:** a fonte da verdade é `src/`. Os `.xlsm` são só hospedeiros e ficam fora do git (`.gitignore`). Por isso todo teste começa instalando o código de `src/` numa **cópia de teste** do arquivo certo, nunca no arquivo de produção.

---

## 1. Em qual arquivo a spec roda

Cada spec declara o hospedeiro no campo `host_file` do cabeçalho (`.agent/specs/spec-NNN.md`).

| Arquivo | Specs |
|---|---|
| `Nano_Cores_CoreEngine.xlsm` | 001, 002, 003, 006, 007, 012, 013 e a geração em lote da 008 |
| `Demonstrativo de Precificacao.xlsm` | 004, 005, 008 (geração unitária), 009, 010, 011, 014 |

Os módulos de `src/vba/shared/` (por exemplo `mod_AppExecution`, `mod_Config`, `mod_AdoExcel`, `tst_RunAll`) vão para **os dois** arquivos.

Specs que ligam os dois arquivos (por exemplo a 012, em que o Engine cria e gerencia demonstrativos, com contratos via `Application.Run`) exigem também o teste conjunto do passo 6.

## 2. Montar a pasta de teste

1. Use o **Excel do Windows**. ADO/OLEDB e as DLLs da spec-013 não funcionam no Excel do Mac.
2. Copie o arquivo base para uma pasta de teste:
   - Engine: a cópia de trabalho do `Nano_Cores_CoreEngine.xlsm` (o arquivo em `dist/` está vazio, com 0 bytes; use o do servidor ou o seu de trabalho)
   - Demonstrativo: `assets/templates/@Demonstrativo de precificação.xlsm`
3. Crie uma pasta `data\` ao lado da cópia. `Config_ResolveDatabaseFile` procura as bases em `ThisWorkbook.Path\data\` (entre outros caminhos).
4. Gere as bases sintéticas da spec. Os `.xlsx` não vão para o git, então recrie sempre:

   ```bash
   python3 tests/fixtures/gen_mock_custos.py
   ```

   Cada spec que precisa de dados traz o próprio `tests/fixtures/gen_*.py`. Testes de integração usam **apenas** essas bases sintéticas, nunca as de produção.

## 3. Ver o que a spec mudou

```bash
git show --stat HEAD
```

ou, para o branch inteiro:

```bash
git diff main --stat
```

Só os arquivos listados precisam ser reinstalados.

## 4. Instalar o código e rodar os testes pelo script (recomendado)

O `tools/run_vba_tests.ps1` faz os passos 4 e 5 de uma vez e devolve o resultado pelo git:

1. atualiza a branch `testes` (`git pull --ff-only`);
2. abre a cópia de teste no Excel com os eventos desligados, então o `Workbook_Open` não roda;
3. reinstala todo `.bas`/`.cls` de `src/vba` que já existe no arquivo, importa os de `tools/vba_modulos.txt` que ainda faltam e troca o código dos UserForms (`frm_*.vb`);
4. salva a cópia e roda `RunAllTests`;
5. grava `tests/results/ultimo-<host>.log` e faz commit e push **só desse log**.

**Uma vez por máquina:**

- No Excel de teste: Arquivo > Opções > Central de Confiabilidade > Configurações da Central de Confiabilidade > Configurações de Macro > **"Confiar no acesso ao modelo de objeto do projeto do VBA"**. Essa opção deixa programas alterarem código VBA; ative-a só no Windows de teste.
- No Editor VBA: Ferramentas > Opções > Geral > **"Interromper em erros não tratados"** (ver abaixo).
- O repositório clonado na branch `testes`, e a cópia de teste do `.xlsm` **fora** da pasta do repositório.

**Primeira execução** (o caminho fica guardado em `tools/run_vba_tests.local.json`, que não vai para o git):

```
powershell -ExecutionPolicy Bypass -File tools\run_vba_tests.ps1 -Arquivo "C:\Testes\Demonstrativo de Precificacao.xlsm"
```

**Próximas vezes**, na raiz do repositório:

```
powershell -ExecutionPolicy Bypass -File tools\run_vba_tests.ps1
powershell -ExecutionPolicy Bypass -File tools\run_vba_tests.ps1 -Hospedeiro ENGINE
```

O `-ExecutionPolicy Bypass` vale só para esse comando e não muda a configuração do Windows.

Opções: `-ManterAberto` deixa o Excel aberto para os testes manuais; `-SemEnviar` não faz commit do log; `-SemGit` não usa o git; `-SemImportar` só roda os testes; `-NaoSalvar` não salva a cópia depois de instalar.

**O que o script não faz:**

- Não instala `sheet_*.vb` nem `workbook_*.vb`, que são colados em módulos de aba e no `ThisWorkbook`. Ele lista esses arquivos no log e avisa quando algum **mudou** desde a última execução; nesse caso, cole à mão como na tabela abaixo.
- Não compila o projeto antes, porque o Excel não oferece isso por automação. Um erro de compilação aparece numa janela quando o `RunAllTests` começa: clique OK, e o log registra o erro e o ponto em que o cursor do Editor VBA parou.
- Não roda o `Workbook_Open`. Se uma spec precisa dele, teste-o à mão (por exemplo com `-ManterAberto`, fechando e abrindo o arquivo).

O console mostra o resumo e as linhas `[FAIL]` e `[PERF]`. Termina com código 0 quando tudo passou e 1 quando houve falha, ausência ou erro.

## 4b. Instalar o código à mão (Editor VBA, Alt+F11)

| Tipo | Como instalar |
|---|---|
| `.bas`, `.cls` | **Remova** o módulo antigo de mesmo nome (senão o Excel cria `mod_X1` e você testa o código velho) e use Arquivo > Importar. |
| `sheet_*.vb` | Cole no módulo da aba indicada no cabeçalho (`Instalação:`), substituindo todo o código. |
| `workbook_*.vb` | Cole no `ThisWorkbook`. Se o evento já existir (por exemplo `Workbook_BeforePrint`), acrescente só a chamada. |
| `frm_*.vb` | Inserir > UserForm, mude o (Name) conforme o cabeçalho e cole o código. Os controles são criados em tempo de execução, então não há `.frx`. |

Depois:

- **Depurar > Compilar VBAProject**: precisa terminar sem nenhum erro.
- **Ferramentas > Opções > Geral > "Interromper em erros não tratados"**. Com "Interromper em todos os erros", os testes que verificam erros esperados param no depurador.

## 5. Rodar os testes automáticos (Janela Imediata, Ctrl+G)

### Tudo de uma vez

```
RunAllTests
```

O `tst_RunAll` descobre o host pelo nome do arquivo (`coreengine` ou `demonstrativo`) e roda só os testes desse host. Para forçar o host:

```
RunAllTests "ENGINE"
RunAllTests "DEMONSTRATIVO"
```

No fim ele imprime um resumo, uma linha por teste:

- **OK**: rodou sem erro e restaurou `ScreenUpdating`, `EnableEvents` e `Calculation`.
- **FALHA**: o teste levantou erro (asserção reprovada ou erro de execução) ou deixou o estado do Application alterado. O estado é restaurado antes do próximo teste.
- **AUSENTE**: a macro não existe no arquivo, ou seja, o módulo de teste não foi importado.

Se houver falha ou ausência, o `RunAllTests` levanta um erro no fim, para não passar despercebido. Linhas `[SKIP]` ou `[WARN]` na saída indicam testes que rodaram sem encontrar a base. Confira essas linhas antes de dar a spec por testada.

### Um teste de cada vez

| Host | Ponto de entrada | Spec |
|---|---|---|
| Ambos | `Test_AppExecution_SafeZone` | 003 |
| Engine | `RunAllCostEngineContractTests` | 003 |
| Engine | `Test_CostEngine_Persistence_SafeZone` | 003 |
| Demonstrativo | `RunCostPackageContractTests` | 009 |
| Demonstrativo | `RunCostPackageIntegrationTests` (aceita o caminho da base sintética como argumento) | 009 |
| Ambos | `RunPriceTablePureContractTests` | 010 |
| Demonstrativo | `RunPriceTableUiContractTests` (guarda e devolve a identificação e a caixa que já existirem; inclui a abertura do demonstrativo, testes 21 e 22, que exigem o arquivo salvo em pasta local) | 010 |
| Demonstrativo | `RunPdfCoreContractTests` | 008 |
| Demonstrativo | `RunPriceTableCsvContractTests` (formato do `.csv`: nomes, serialização, gravação e leitura; usa uma pasta temporária em `%TEMP%`, apagada no fim; os testes de disco exigem o Excel do Windows) | 011 |
| Demonstrativo | `RunPriceTableCatalogContractTests` (catálogo central via ADO: cria as próprias bases em `%TEMP%` e testa também a `mock_Cerulean_DB_TabelasPrecos.xlsx`, se encontrada; aceita o caminho dela como argumento; exige o provedor ACE) | 011 |
| Engine | `RunEngineInfraContractTests` (aceita o caminho da base sintética de log como argumento) | 013 |

Ordem recomendada: contratos (em memória), depois integração (base sintética), depois regressão das specs anteriores do mesmo arquivo. O `RunAllTests` já segue essa ordem.

## 6. Testes manuais: critérios de aceite

Abra a spec e percorra cada checkbox de **Critérios de aceite** usando a interface de verdade (botões, formulários, impressão). Exemplo da spec-009:

- escolher o pacote no `frmPacoteCustos`;
- digitar ou colar um código na `CfPcfic` e conferir o custo do pacote ativo;
- usar o botão Atualizar;
- abrir a Visualização de Impressão e conferir o cabeçalho `Custos: [pacote]`.

**Specs que ligam os dois arquivos:** abra o Engine de teste e deixe **ele** criar ou abrir o Demonstrativo de teste. Confira se as chamadas `Application.Run` chegam e se as respostas voltam.

## 7. Fechar o ciclo

1. Se você corrigiu algo direto no Editor VBA durante o teste, **leve a correção de volta para `src/`**. Se não fizer isso, a próxima instalação apaga a correção.
2. Marque os critérios atendidos na spec.
3. Faça o commit.

---

## Etapa 1 da implementação (specs 010, 008 e 013): roteiro de 2026-11-28

Código das fundações, ainda não testado no Windows. Rode nas duas cópias de teste, seguindo os passos 2 a 5.

**Gere a base sintética do log** (spec-013):

```bash
python3 tests/fixtures/gen_mock_log.py
```

**Demonstrativo de teste:**
- Reimporte, por terem sido alterados: `src/vba/shared/common/mod_Config.bas`, `src/vba/shared/data/mod_AdoExcel.bas` e `src/vba/shared/tests/tst_RunAll.bas`.
- Importe, por serem novos:
  - spec-010: `src/vba/reports/domain/mod_PriceTable_Regioes.bas`, `src/vba/reports/services/mod_PriceTable_ParamService.bas` e `src/vba/reports/services/tst_PriceTable_UiContractTests.bas`;
  - spec-008: `src/vba/shared/pdf/mod_Pdf_Fontes.bas`, `src/vba/shared/pdf/cls_PdfDocumento.cls` e `src/vba/reports/services/tst_PriceList_ContractTests.bas`.
- Rode `RunAllTests`. Os testes da spec-009 continuam lá e verificam que a reorganização do `mod_AdoExcel` não quebrou a leitura das bases.

**Engine de teste:**
- **Antes de importar:** Ferramentas > Referências > marque **Microsoft Scripting Runtime**. Sem ela, o `JsonConverter` não compila.
- Reimporte `mod_Config.bas`, `mod_AdoExcel.bas` e `tst_RunAll.bas`.
- Importe os três módulos da spec-010 listados acima, que também são usados no Engine.
- Importe os da spec-013:
  - `src/vba/shared/lib/JsonConverter.bas`;
  - `src/vba/shared/dto/mod_Dto_Envelope.bas` e `src/vba/shared/dto/mod_Dto_Catalogo.bas`;
  - `src/vba/engine/services/mod_Engine_Despachante.bas`, `src/vba/engine/services/mod_Engine_SetupInfra.bas` e `src/vba/engine/services/tst_Engine_InfraContractTests.bas`;
  - `src/vba/engine/data/mod_Engine_Log.bas`.
- Rode `RunAllTests`. Para apontar a base sintética do log: `RunEngineInfraContractTests "<caminho>\mock_Cerulean_DB_Log.xlsx"`.

**Confira também, porque só o Windows mostra:**
- **spec-008:**
  - os PDFs temporários do teste, gravados em `%TEMP%\NanoCores_tst_Pdf` durante a execução, abrem sem aviso no Edge e no Acrobat;
  - os erros 1031 (arquivo bloqueado) e 1032 (pasta inexistente) aparecem como esperado.
- **spec-013:**
  - o ACE cria um `.xlsx` novo com `CREATE TABLE`;
  - a conexão de escrita com `Mode=ReadWrite` é aceita;
  - o tempo do Critério 13.

Ao terminar, mande o resumo do `RunAllTests` de cada arquivo, ou as linhas `[FAIL]` e o ponto em que a compilação parou, se parar.

---

## spec-010, lote A (Steps 2 a 5): roteiro de 2026-12-07

Interface da identificação da precificação: botão **Salvar Precificação**, caixa de identificação em A1:A8, `frmSalvarPrecificacao`, `frmSelecionarPrecificacao` e o botão **Gerar Tabela de Preços** no painel Opções. Roda só no **Demonstrativo de teste**.

**Instalar:**

1. Reimporte, por terem sido alterados:
   - `src/vba/pricing/services/mod_PricingSetup.bas`;
   - `src/vba/reports/services/tst_PriceTable_UiContractTests.bas`;
   - `src/vba/shared/tests/tst_RunAll.bas`.
2. Importe, por ser novo: `src/vba/reports/services/mod_PriceTable_UiAdapter.bas`.
3. Crie os dois formulários (Inserir > UserForm, mude o (Name) e cole o código):
   - `frmSalvarPrecificacao`, com o código de `src/vba/reports/ui/frm_SalvarPrecificacao.vb`;
   - `frmSelecionarPrecificacao`, com o código de `src/vba/reports/ui/frm_SelecionarPrecificacao.vb`.
4. Rode **Depurar > Compilar VBAProject**.
5. Na Janela Imediata, rode uma vez cada linha:
   ```
   Setup_CriarBotaoSalvarPrecificacao
   Setup_RegistrarBotaoTabelaPrecos
   ```
   A primeira cria o botão à direita de Opções, com o mesmo estilo. A segunda cadastra "Gerar Tabela de Preços" na `TabelaRotinas`; feche e abra o painel para ver o botão. Rodar de novo só avisa, sem duplicar.
6. Rode `RunAllTests`. A linha nova `RunPriceTableUiContractTests` deve dar OK.

**Testes manuais**, nesta ordem (o Critério 1 precisa de um demonstrativo ainda sem identificação):

- **Critério 1:** Opções > Gerar Tabela de Preços. Aparece o aviso "Antes de gerar a tabela de preços..." e, logo depois, o formulário.
  - Cancelar encerra sem abrir o seletor.
  - Salvar cria a caixa em A1:A8 e mostra uma única vez "Esta etapa depende da spec-011, que ainda não está instalada.".
  - O seletor não abre, porque a lista de precificações vem da spec-011. Por enquanto, o seletor só é testado pelo teste automático, com uma lista sintética.
- **Critérios 15 e 16:** clique em Salvar Precificação.
  - Nome e número vêm sugeridos pelo nome do arquivo e da pasta, se seguirem o padrão `NÚMERO - UF - NOME - REVn`.
  - O frete começa sem seleção e o Salvar fica desabilitado até você escolher CIF ou FOB.
  - Um número de outro estado (por exemplo `2005` numa pasta do Paraná) mostra o aviso em laranja e pede confirmação ao salvar.
  - Com `999`, o Salvar fica desabilitado.
- **Critério 17:** digite `28001`. O campo da cotação aparece e o Salvar só habilita com uma cotação válida. Com `5,15`, a caixa mostra `... · EX · FOB · US$ 5,1500 · REVn`.
- **Critérios 5 e 6:** clique na caixa. O formulário abre com os valores atuais. Troque de FOB para CIF e salve; repita pelo botão. Continua existindo uma única caixa, com o texto da última confirmação.
- **Critério 4:** oculte e reexiba a coluna A. A caixa some e volta no lugar.

**O que ainda não funciona (esperado):**

- O `.csv`, a lista de precificações e o PDF dependem das specs 011 e 008. Até lá, essas etapas mostram a mensagem de dependência e a identificação continua gravada.
- A recuperação na abertura e a cópia para outra pasta (Step 6) foram implementadas no lote B (roteiro abaixo). O botão Nova revisão (Step 8) ainda não foi implementado.

**Diferenças em relação à spec:**

- A condição de pagamento vazia volta a `30 dias` ao clicar em Gerar, e não ao sair do campo. Os controles criados em tempo de execução não têm o evento Exit.
- A data de publicação é lida por um leitor local de `dd/mm/aaaa`, porque o `Util_TentarData` (spec-015) ainda não existe.
- Se a coluna A estiver oculta, a caixa é sincronizada com a coluna reexibida por um instante, para ficar ancorada na largura certa.

Ao terminar, mande o resumo do `RunAllTests`, ou as linhas `[FAIL]` e o ponto em que a compilação parou, se parar.

---

## spec-010, lote B (Step 6) e testes do Step 9: roteiro de 2026-12-09

Abertura do demonstrativo: recuperação da identificação, herança por cópia para outra pasta e nova revisão silenciosa (RF-13, RF-14 e RF-17). Roda só no **Demonstrativo de teste**, e o arquivo precisa estar **salvo numa pasta local** (o `Workbook_Open` não age em arquivo novo nem na nuvem).

**Instalar:**

1. Reimporte, por terem sido alterados:
   - `src/vba/reports/services/mod_PriceTable_UiAdapter.bas`;
   - `src/vba/reports/services/tst_PriceTable_UiContractTests.bas`.
2. Abra **ThisWorkbook** (Editor VBA) e cole as duas rotinas de `src/vba/pricing/services/workbook_Open.vb` (`Workbook_Open` e `Workbook_BeforeClose`). Se o arquivo já tiver uma das duas, copie só a linha `Call PriceTable_...` para dentro da existente.
3. Rode **Depurar > Compilar VBAProject**.
4. Rode `RunAllTests`. `RunPriceTableUiContractTests` agora inclui os testes 21 e 22 (Critérios 12 e 13 e a barra de status). Os testes de interface fazem [SKIP] se o arquivo nunca foi salvo.

**Testes manuais**, depois de salvar o demonstrativo numa pasta como `...\Paraná\1002 - Demais Regiões\1002 - PR - DEMAIS REGIÕES - REV1.xlsm`:

- **Critério 10:** identifique a precificação (Salvar Precificação), salve, feche e reabra. Nome, número, frete e caixa continuam lá, sem formulário na abertura.
- **Critério 13:** "Salvar como" `... - REV2.xlsm` na mesma pasta (o bloqueio do Salvar como é do Step 8, então por enquanto ele ainda funciona). Reabra a REV2: nenhum formulário nem aviso, a caixa mostra `... · REV2`.
- **Critério 12:** copie o arquivo para a pasta `...\Paraná\1004 - Curitiba e Região Metropolitana\` com o nome `1004 - PR - CURITIBA E RM - REV1.xlsm` e abra a cópia. A caixa ganha a linha `(confirme a identificação)`. Em Opções > Gerar Tabela de Preços aparece o aviso do RF-14 e o formulário abre com número `1004` e nome `CURITIBA E RM`. Depois de confirmar, a linha some.
- **Critério 11 (só com a spec-011 instalada):** identifique e salve o `.csv`, feche **sem salvar** o `.xlsm` e reabra. A caixa e os nomes voltam do `.csv` mais recente deste demonstrativo e a barra de status mostra "Identificação recuperada da última precificação salva: ..." por cerca de 5 segundos. Sem a spec-011 a abertura não pode dar erro nem aviso.
- Ao fechar o arquivo logo depois de abrir, ele não pode reabrir sozinho (o `Workbook_BeforeClose` cancela o temporizador da barra de status).

Ao abrir um demonstrativo identificado, o Excel passa a perguntar se quer salvar na hora de fechar: a abertura regrava origem e caixa (spec, seção 3.6).

**O que ainda não funciona (esperado):**

- Bloqueio de "Salvar como" e botão Nova revisão (Step 8, depende do Module 1 da spec-012): Critério 20.
- A recuperação (Critério 11) depende da spec-011.

**Diferenças em relação à spec:**

- `LimparBarraDeStatus` virou `PriceTable_LimparBarraDeStatus` e é **Public**: o `Application.OnTime` não encontra procedimento Private.
- Acrescentados `PriceTable_AoFecharDemonstrativo` e o `Workbook_BeforeClose` no `workbook_Open.vb`: sem eles, fechar o arquivo dentro dos 5 segundos faria o `OnTime` pendente reabri-lo.
- A recuperação na abertura exige nome **e** número vazios (RF-13), e não apenas o estado "ausente": com identificação parcial, nada é recuperado nem gravado.

**Auditoria do Step 9 (skill `code-spec-validator`), situação em 2026-12-09 (depois do teste no Windows):**

| Estágio | Resultado |
|---|---|
| 1. Contratos e assinaturas | `PriceTable_AoAbrirDemonstrativo`, nomes `cfg_*`, `ID_*` e snippet conferem com a spec; desvios listados acima. |
| 2. Escopo e referências soltas | Sem `TODO` nem stub. Único acréscimo fora da spec: `PriceTable_AoFecharDemonstrativo`, justificado acima. |
| 3. Resiliência e estado do Excel | `PriceTable_AoAbrirDemonstrativo` nunca propaga erro e restaura `ScreenUpdating`, `EnableEvents` e `Calculation` em todas as saídas (teste 21x). Spec-011 ausente não gera erro nem mensagem (teste 21q a 21t). |
| 4. Testes automáticos | Critérios 2, 3, 4, 5, 7, 8, 12, 13, 14 a 19 cobertos. Rodado no Windows em 2026-12-09: interface 163/164; a falha (22c) era do próprio teste: ele lia `Application.StatusBar` como se fosse sempre `False` (Boolean), mas essa leitura muda com a plataforma e o idioma (no macOS volta como texto, e `CStr(False)` dá `"Falso"` em português). O teste agora usa o auxiliar `BarraPertenceAoExcel`, que aceita as duas formas, e devolve a barra ao Excel no fim, em vez de gravar o texto `"FALSE"` nela. As rotinas de produção não dependem do tipo, porque só comparam com a própria mensagem. Reteste no mesmo dia: 164/164. Pendentes: 20 (Step 8); 1, 6, 10 e 11 são manuais. |

Ao terminar, mande o resumo do `RunAllTests` ou as linhas `[FAIL]` e o ponto em que a compilação parou, se parar.

---

## spec-011, lote 1 (Steps 1 e 2): roteiro de 2026-12-09

Formato do `.csv` da precificação, no módulo puro `mod_PriceTable_CsvService`: nome do arquivo, pasta `.csv`, serialização (layouts 1 e 2), checksum, gravação UTF-8 e leitura validada. **Ainda não foi compilado nem rodado**: foi escrito no macOS (conferido só por análise estrutural e por uma réplica em Python do parser). Roda no **Demonstrativo de teste**, mas não toca na `CfPcfic`, na `TabelaCustos` nem em base nenhuma. Os testes que gravam e leem arquivo usam `ADODB.Stream`, então exigem o **Excel do Windows** (no macOS aparecem como `[SKIP]`).

**Instalar:**

1. Importe, por serem novos:
   - `src/vba/reports/services/mod_PriceTable_CsvService.bas`;
   - `src/vba/reports/services/tst_PriceTable_CsvContractTests.bas`.
2. Reimporte `src/vba/shared/tests/tst_RunAll.bas` (uma linha nova).
3. Rode **Depurar > Compilar VBAProject**.
4. Rode `RunAllTests` (ou só `RunPriceTableCsvContractTests`). O teste cria `%TEMP%\nc_spec011_<data e hora>` e apaga a pasta no fim, mesmo se houver erro. Não precisa de pasta `data\` nem de base sintética.

**O que conferir na saída:**

- A linha `[INFO]` mostra o separador decimal do Windows (`,` em pt-BR) e se o `ADODB.Stream` existe. Nenhuma linha `[SKIP]` deve aparecer no Windows.
- As linhas `[PERF]` mostram os tempos reais: leitura de 2.000 linhas, `LerMetadados` desse arquivo e serializar + gravar 2.000 linhas. Só a gravação tem limite na spec (Critério 10, menos de 1,0 s) e vira asserção (17a).
- Resultado esperado: cerca de 220 asserções, todas `[PASS]`.

**Testes manuais (opcionais):**

- **Critério 9 em en-US:** mude **Região > Formato** do Windows para Inglês (Estados Unidos), reabra o Excel e rode `RunPriceTableCsvContractTests` de novo. O resultado tem de ser o mesmo (o formato é invariante), e a linha `[INFO]` passa a mostrar `.`. Volte a região para Português (Brasil) depois.
- **Abrir um arquivo gravado:** os arquivos do teste são apagados. Para olhar um, rode na Janela Imediata `PriceTable_GravarTextoUtf8 Environ$("TEMP") & "\exemplo.csv", "#versao;1" & vbCrLf & "codigo;descricao" & vbCrLf`, abra no Bloco de Notas e confira que ele reconhece UTF-8 com BOM; depois apague o arquivo.

**Cobertura por critério (teste automático):**

| Critério | Teste | Observação |
|---|---|---|
| 1 (pasta sob demanda) | 09a a 09h | só `PriceTable_GarantirPasta`; a pasta `.csv` do demonstrativo vem no lote 3 |
| 2 (nome único) | 01, 09i a 09n | `/ : _` no nome, mesmo segundo gera `-2`, `-3`; nada sobrescrito (10h) |
| 3 (fidelidade dos preços) | 04a, 11h, 12n | 2.000 linhas, layouts 1 e 2 |
| 4 (checksum) | 06, 11p, 13u a 13x | adulterado dispara 1114; tolerância de 0,01 |
| 5 (contagem) | 02m, 11e, 13w | `#registros` = linhas = `qtd_produtos` (a coluna do catálogo é do lote 2) |
| 6 (sigilo) | 05a a 05d | colunas do cabeçalho; o catálogo é conferido no lote 2 |
| 6D e 6E (regime e layout 2027) | 03, 12, 14a a 14h, 13e | `#versao;3` dispara 1111; arquivo 1.3 é lido sem erro |
| 9 (ida e volta) | 11, 12 | metadados e registros idênticos; roda no idioma atual do Windows |
| 10 (gravação) | 17a | catálogo e listagem ficam para os lotes 2 e 3 |
| Erros 1111 a 1114 | 13 | incluindo o número da linha na mensagem do 1112 |

**O que ainda não existe (esperado):**

- `PriceTable_SalvarInstantaneo`, `PriceTable_ListarPrecificacoes`, `PriceTable_RecuperarIdentificacao` e `PriceTable_SincronizarCatalogo` (adapter, lote 3). A spec-010 continua mostrando "depende da spec-011" até lá.
- Catálogo central, `DB_FILE_TABELAS_PRECOS` e a fixture `gen_mock_tabelas_precos.py` (lote 2). `Ado_AbrirConexaoExcelEscrita` e `Ado_Executar` já existem no `mod_AdoExcel` (vieram com a spec-013) e serão conferidos contra a spec no lote 2.
- `PriceTable_MontarListaOrdenada`, `PriceTable_BuscarUltimaDoDemonstrativo` e `OrdenarListaPorDataDesc`: a spec as coloca no Step 5.

**Decisões e diferenças em relação à spec:**

- `#registros` e `#checksum_preco_final_caixa` são **sempre recalculados** pelo serializador a partir das linhas: o valor que vier no dicionário de metadados é ignorado nesses dois campos. O adapter calcula os dois também, com a mesma função, para o catálogo.
- O layout 1 **não grava** `#municipio_ibge` (o exemplo do Output Contract não o traz). O layout 2 grava sempre, vazio quando não há município. O leitor devolve a chave vazia quando ela não existe.
- `PriceTable_LerCsv`, além do que a spec lista: contagem de linhas diferente de `#registros` dispara **1114** (arquivo cortado ou editado); `#registros` ou `#checksum_preco_final_caixa` ausentes disparam **1111**; valor numérico inválido (inclusive com vírgula decimal) dispara **1112**, para nunca virar `0` em silêncio. Sem registros, `outRegistros` volta `Empty` e a função devolve 0.
- Quebra de linha dentro de um campo entre aspas (descrição com Alt+Enter) é preservada na ida e volta. Um arquivo com LF no lugar de CRLF também é lido.
- `PriceTable_ListarArquivosValidos` devolve `Array(caminho, nome, numero, momento)` por arquivo. A revisão será lida pelo adapter (lote 3), só dos arquivos que não estiverem no catálogo.
- Data e hora do nome saem de aritmética de datas, arredondadas ao segundo mais próximo, e não de `Format$`: não dependem da região do Windows. No lote 3, o adapter captura `Now` uma vez e usa a mesma conversão no nome e em `#salvo_em`.
- `SanitizarParte` troca também os caracteres de controle por `-`, além dos citados na spec.

**Auditoria (skill `code-spec-validator`), situação em 2026-12-09, antes do teste no Windows:**

| Estágio | Resultado |
|---|---|
| 1. Contratos e assinaturas | As 10 rotinas públicas dos Steps 1 e 2 (Module 1) seguem as assinaturas da spec (seção 4). Layouts 1 e 2, posições do Integration Contract 03 e erros 1104 e 1111 a 1114 conferem com as seções 2 e 4. Desvios listados acima. |
| 2. Escopo e referências soltas | Sem `TODO` nem stub. Rotinas do Step 5 ficam de fora de propósito. O módulo não usa `Range`, `Worksheet`, `Application`, `ThisWorkbook` nem `MsgBox`. |
| 3. Resiliência e estado do Excel | Matriz vazia, zero registros, arquivo vazio, pasta ausente e campos vazios têm tratamento e teste. O módulo não mexe em `ScreenUpdating`, `EnableEvents` nem `Calculation` (o `tst_RunAll` confere). |
| 4. Testes automáticos | Registrados no `tst_RunAll`. **Rodados no Windows em 2026-12-10 pelo `run_vba_tests.ps1`: 224/224**, sem `[SKIP]`, com as specs 008, 009 e 010 sem regressão (ver a primeira execução e as correções abaixo). |

Ao terminar, mande o resumo do `RunAllTests` (ou só do `RunPriceTableCsvContractTests`), as linhas `[FAIL]` e `[PERF]`, e o ponto em que a compilação parou, se parar.

**Primeira execução no Windows (2026-12-10, pelo `run_vba_tests.ps1`) e correções:**

- O módulo de teste se chamava `tst_PriceTable_PersistenceContractTests` (39 caracteres). O VBA aceita no máximo 31, e o Excel o importou como `Módulo1`. Ele passou a se chamar **`tst_PriceTable_CsvContractTests`**; a spec cita o nome antigo. O script agora recusa nomes com mais de 31 caracteres e remove o `Módulo1` que sobrou da importação.
- **10l** falhou: `ADODB.Stream.WriteText` não aceita texto vazio, e `PriceTable_GravarTextoUtf8` disparava 1104. Com texto vazio, a rotina passa a gravar só o BOM, em modo binário (o 10m confere os 3 bytes).
- **16f** falhou na terceira execução: o teste convertia o metadado `"60.75"` com `CDbl`, que no Windows em português lê o ponto como milhar (6075). Passou a usar `Val`, como o 11p. Era erro do teste, não do módulo; as outras 223 asserções passaram, e os tempos ficaram em 0,203 s (leitura de 2.000 linhas), 0,016 s (`LerMetadados`) e 0,125 s (gravar 2.000 linhas, limite de 1,0 s).
- A falha do 10l interrompeu o `RunAllTests` inteiro, porque um erro levantado numa macro chamada por `Application.Run` não volta para quem chamou. Os módulos de teste passaram a sinalizar falha com `TstFalhar` (ver o checklist).

---

## spec-011, lote 2 (Steps 3 e 4): roteiro de 2026-12-10

ADO de escrita, configuração e repositório do catálogo central (`Cerulean_DB_TabelasPrecos.xlsx`, aba `Precificacoes_Salvas`). Escrito no macOS e conferido só por script (balanço de blocos, variáveis não declaradas e nomes públicos repetidos). **Ainda não foi compilado nem rodado.** Os testes não tocam em base de produção: criam as próprias bases numa pasta temporária, por `Catalogo_CriarBase`, e apagam tudo no fim.

**Instalar e rodar** (pelo script):

```
powershell -ExecutionPolicy Bypass -File tools\run_vba_tests.ps1
```

O script importa os dois módulos novos (`mod_PriceTable_CatalogRepo` e `tst_PriceTable_CatalogTests`, listados em `tools/vba_modulos.txt`) e reinstala o `mod_Config`, o `mod_PriceTable_CsvService` e o `tst_RunAll`. Com Python instalado no Windows (`py` ou `python`), ele também gera as bases sintéticas de `tests/fixtures`, inclusive a nova `mock_Cerulean_DB_TabelasPrecos.xlsx`, e passa essa pasta ao `RunAllTests`. Sem Python, só o teste 08 (fixture) e a integração da spec-009 aparecem como `[SKIP]`.

**O que conferir na saída:**

- A linha `[INFO]` mostra se o provedor `Microsoft.ACE.OLEDB.12.0` existe. Sem ele, os testes 03 a 09 aparecem como `[SKIP]` e o lote não pode ser dado por testado.
- As linhas `[PERF]`: incluir 200 registros, registrar uma precificação numa base de 200 linhas (limite de 1,5 s) e consultar os 200 registros de uma pasta (limite de 1,0 s).
- Resultado esperado: cerca de 130 asserções, todas `[PASS]`, e nenhuma regressão nas specs 008, 009 e 010 nem no lote 1.

**Cobertura (teste automático):**

| Item | Teste | Observação |
|---|---|---|
| Step 3: `DB_FILE_TABELAS_PRECOS` | 01a | |
| Step 3: `Ado_Executar` e `SELECT` com apóstrofo | 04 | valor com `'`, `;`, aspas e acento, por parâmetro |
| Step 4: criar a base com as 21 colunas | 03 | caminho novo, segunda chamada sem efeito, arquivo com outra aba, pasta inexistente |
| Step 4: duplicidade antes de cada inclusão | 05b a 05d, 08h | mesma chave duas vezes: uma linha só (RF-06) |
| Step 4: registrar pendentes duas vezes | 06a a 06c | 3 na primeira, 0 na segunda; `lixo.csv` e `#versao;9` ignorados |
| Step 4: conexão sempre fechada | 03f, 04e, 05as, 06d, 07c | o arquivo pode ser renomeado logo depois, inclusive após erro |
| Critérios 4 e 5 (catálogo) | 05q, 05r, 06k | `qtd_produtos` e checksum vêm do `.csv` |
| Critério 6 (sigilo) | 01h | nenhuma coluna de custo, frete, acordo, comissão, outros ou margem |
| Critérios 6B, 6C e 6D (catálogo) | 05w, 05ab, 05ae, 05af | frete, cotação `5.15`, regime e `versao_layout` |
| Input Contract 03 | 05ah a 05ar, 07 | por pasta, com ou sem separador no fim, sem diferenciar maiúsculas |
| Critério 10 (parte do catálogo) | 09 | a listagem completa (com varredura da pasta) é do lote 3 |
| Base ausente nunca é criada | 06o, 06p | `ERR_ADO_ARQUIVO_AUSENTE` |

**Decisões e diferenças em relação à spec:**

- **Nome do módulo:** a spec o chama de `mod_PriceTable_CatalogRepository` (32 caracteres), e o VBA aceita no máximo 31. O módulo se chama **`mod_PriceTable_CatalogRepo`**, em `src/vba/reports/data/`. As rotinas mantêm os nomes e as assinaturas da spec.
- **Step 3 já existia:** `Ado_AbrirConexaoExcelEscrita` e `Ado_Executar` vieram com a spec-013, com as assinaturas exatas da spec-011 e a montagem de parâmetros compartilhada com `Ado_ConsultarRegistros` (`AnexarParametros`). Não foram alteradas.
- **Rotinas públicas a mais:** `Catalogo_Colunas` (as 21 colunas, usadas por `Catalogo_CriarBase` e pelos testes), e no `mod_PriceTable_CsvService` `PriceTable_TextoInvariante` e `PriceTable_LerMomentoInvariante`. A primeira é o que o catálogo usa para gravar números e datas como texto; o adapter (lote 3) a usa em `#salvo_em`, para coincidir com a data e hora do nome do arquivo.
- `pasta_csv` é gravada e consultada **sem separador no fim**, para `X\.csv` e `X\.csv\` darem o mesmo resultado.
- `Catalogo_Inserir` exige caminho, nome e número (senão, erro **5**) e não inclui nada se `caminho_csv` já existir. `Catalogo_RegistrarPendentes` usa a mesma regra.
- Registro com `salvo_em` ilegível usa a data e hora do nome do arquivo. Sem nenhuma das duas, fica fora da consulta, porque não há como ordená-lo.
- `Catalogo_RegistrarPendentes` dispara `ERR_ADO_ARQUIVO_AUSENTE` sempre que a base não existir, mesmo sem nenhum `.csv` na pasta. O adapter (lote 3) chama em silêncio, como manda o RF-08.
- `Catalogo_CriarBase` não apaga nada: com a aba já presente, não faz nada; com o arquivo presente sem a aba, acrescenta a aba.
- As colunas são `TEXT` do ACE (até 255 caracteres). Caminhos do Windows cabem nesse limite (até 260 com a unidade), mas um caminho excepcionalmente longo pode ser recusado.
- `tst_RunAll` ganhou `TstCaminhoFixture`, usada pelos testes das specs 009, 011 e 013 para achar as bases sintéticas também na pasta do repositório.

**Auditoria (skill `code-spec-validator`), situação em 2026-12-10, antes do teste no Windows:**

| Estágio | Resultado |
|---|---|
| 1. Contratos e assinaturas | As 5 rotinas do Module 2 e as 2 do Module 3 seguem as assinaturas da seção 4; Input Contract 03 e Output Contract 02 (21 colunas, todas texto, `caminho_csv` como chave) conferem. Desvios listados acima. |
| 2. Escopo e referências soltas | Sem `TODO` nem stub. O repositório não usa objetos do Excel nem `MsgBox`, e recebe o caminho da base por parâmetro. `Setup_CriarBaseTabelasPrecos` e as 3 tentativas do RF-07 ficam no adapter (lote 3). |
| 3. Resiliência | Conexão fechada em todos os caminhos de saída (inclusive erro), base ausente nunca criada pelas rotinas de registro, arquivo com metadados inválidos ignorado. |
| 4. Testes automáticos | Escritos e registrados no `tst_RunAll`; **ainda não rodados no Windows**. |

---

## Checklist para quem implementa uma spec nova

- [ ] Módulo `tst_<Assunto>_ContractTests.bas` com um `Public Sub Run...` sem argumentos obrigatórios, que sinaliza falha com `TstFalhar numero, fonte, descricao` (do `tst_RunAll`) quando alguma asserção falha ou quando o tratador de erro da entrada pega um erro inesperado. Não use `Err.Raise` direto nesses pontos: dentro do `RunAllTests`, o erro não atravessa o `Application.Run` e interrompe a execução inteira. Rodado sozinho, `TstFalhar` levanta o erro normalmente.
- [ ] Nome de módulo, classe ou UserForm com **no máximo 31 caracteres** (limite do VBA).
- [ ] Testes de integração usando uma base sintética gerada por `tests/fixtures/gen_*.py`.
- [ ] **Uma linha nova em `RegistroDeTestes`** (`src/vba/shared/tests/tst_RunAll.bas`), no formato `"HOST|Macro|spec-NNN|Descrição"`, e uma linha na tabela do passo 5 deste guia.
- [ ] Linha `Instalação:` no cabeçalho de todo `.vb`.
- [ ] Todo módulo, classe ou UserForm novo ganha uma linha em `tools/vba_modulos.txt` (`HOST|caminho`), para o script importá-lo na primeira vez.
- [ ] Os módulos de teste imprimem com `TstLog` (do `tst_RunAll`), não com `Debug.Print`, para a saída chegar ao log do script.
