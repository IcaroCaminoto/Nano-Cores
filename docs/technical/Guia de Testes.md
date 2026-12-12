# Guia de Testes por Spec

Roteiro para testar o `Nano_Cores_CoreEngine.xlsm` e o `Demonstrativo de Precificacao.xlsm` sempre que uma spec nova for implementada.

**Princípio:** a fonte da verdade é `src/`. Os `.xlsm` são só hospedeiros e ficam fora do git (`.gitignore`). Por isso todo teste começa instalando o código de `src/` numa **cópia de teste** do arquivo certo, nunca no arquivo de produção.

---

## 1. Em qual arquivo a spec roda

Cada spec declara o hospedeiro no campo `host_file` do cabeçalho (`.agent/specs/spec-NNN.md`).

| Arquivo | Specs |
|---|---|
| `Nano_Cores_CoreEngine.xlsm` | 001, 002, 003, 006, 007, 012, 013 e a geração em lote da 008 |
| `Demonstrativo de Precificacao.xlsm` | 004, 005, 008 (geração unitária), 009, 010, 011, 014 e a paridade do motor de 2026 (spec-015, Step 1) |
| `Demonstrativo de Precificacao 2027.xlsm` (o nome do arquivo de teste **precisa ter "2027"**) | 015 (motor de 2027), mais tudo o que é comum aos dois demonstrativos (008, 009, 010, 011) |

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
| Demonstrativo | `RunPriceTableUiContractTests` (guarda e devolve a identificação e a caixa que já existirem; inclui a abertura do demonstrativo, testes 21 e 22, e a Nova revisão de ponta a ponta, teste 25, que exigem o arquivo salvo em pasta local; o teste 25 cria e apaga a pasta `tmp_test_novarevisao` ao lado do arquivo) | 010 |
| Ambos | `RunEngineNomenclaturaContractTests` (regras puras de nome de pastas e arquivos, em memória) | 012 |
| Demonstrativo | `RunPdfCoreContractTests` | 008 |
| Demonstrativo | `RunPriceTableCsvContractTests` (formato do `.csv`: nomes, serialização, gravação e leitura; usa uma pasta temporária em `%TEMP%`, apagada no fim; os testes de disco exigem o Excel do Windows) | 011 |
| Demonstrativo | `RunPriceTableCatalogContractTests` (catálogo central via ADO: cria as próprias bases em `%TEMP%` e testa também a `mock_Cerulean_DB_TabelasPrecos.xlsx`, se encontrada; aceita o caminho dela como argumento; exige o provedor ACE) | 011 |
| Demonstrativo | `RunPriceTableAdapterContractTests` (adapter e contratos públicos da spec-011: salvar, listar, recuperar, sincronizar e as macros `Setup_*`; usa uma pasta em `%TEMP%` e abas `tmp_test_s011_n` deste arquivo, ambas apagadas no fim; exige ADODB.Stream e o provedor ACE) | 011 |
| Demonstrativo | `RunPricing2026ParityTests` (paridade do motor de 2026, Critério 14: congela `tests/fixtures/paridade_2026.csv` na primeira vez e depois compara com ele; usa as bases de `gen_mock_impostos_2026.py`, uma aba `tmp_par2026_1` e uma cópia temporária da base em `<pasta do arquivo>\src\sheets\Cerulean_DB\database\`, tudo apagado no fim; exige o provedor ACE) | 015 |
| Demonstrativo 2027 | `RunPricing2027ContractTests` (camada pura do motor de 2027, Critérios 1 a 12: casos de ouro, ida e volta, bases dos encargos, vigência, pinça por município e leitura estrita; só o teste 09 e o 10 leem a base sintética `mock_Cerulean_DB_Impostos_2027*.xlsx`, com o provedor ACE) | 015 |
| Demonstrativo 2027 | `RunPricing2027IntegrationTests` (adapter do motor de 2027 numa `CfPcfic` sintética em `tmp_par2027_1`, Critérios 13 e 15 a 18; a `CfPcfic` verdadeira fica renomeada durante o teste; o Setup guarda e devolve os nomes `cfg_*`) | 015 |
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
  - Salvar cria a caixa em A1:A8 e grava o `.csv` pela spec-011 ("Precificação salva: ...").
  - Em seguida abre o seletor com as precificações salvas. Gerar mostra "Esta etapa depende da spec-008, que ainda não está instalada." enquanto a spec-008 não existir.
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
- **Critério 11:** identifique e salve o `.csv`, feche **sem salvar** o `.xlsm` e reabra. A caixa e os nomes voltam do `.csv` mais recente deste demonstrativo e a barra de status mostra "Identificação recuperada da última precificação salva: ..." por cerca de 5 segundos. Sem nenhum `.csv` deste demonstrativo, a abertura não pode dar erro nem aviso.
- Ao fechar o arquivo logo depois de abrir, ele não pode reabrir sozinho (o `Workbook_BeforeClose` cancela o temporizador da barra de status).

Ao abrir um demonstrativo identificado, o Excel passa a perguntar se quer salvar na hora de fechar: a abertura regrava origem e caixa (spec, seção 3.6).

**O que ainda não funciona (esperado):**

- Bloqueio de "Salvar como" e botão Nova revisão (Step 8, depende do Module 1 da spec-012): Critério 20.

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

ADO de escrita, configuração e repositório do catálogo central (`Cerulean_DB_TabelasPrecos.xlsx`, aba `Precificacoes_Salvas`). Escrito no macOS e conferido por script (balanço de blocos, variáveis não declaradas e nomes públicos repetidos); **rodado no Windows em 2026-12-10: 128/128**, na primeira execução. Os testes não tocam em base de produção: criam as próprias bases numa pasta temporária, por `Catalogo_CriarBase`, e apagam tudo no fim.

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

**Auditoria (skill `code-spec-validator`), situação em 2026-12-10:**

| Estágio | Resultado |
|---|---|
| 1. Contratos e assinaturas | As 5 rotinas do Module 2 e as 2 do Module 3 seguem as assinaturas da seção 4; Input Contract 03 e Output Contract 02 (21 colunas, todas texto, `caminho_csv` como chave) conferem. Desvios listados acima. |
| 2. Escopo e referências soltas | Sem `TODO` nem stub. O repositório não usa objetos do Excel nem `MsgBox`, e recebe o caminho da base por parâmetro. `Setup_CriarBaseTabelasPrecos` e as 3 tentativas do RF-07 ficam no adapter (lote 3). |
| 3. Resiliência | Conexão fechada em todos os caminhos de saída (inclusive erro), base ausente nunca criada pelas rotinas de registro, arquivo com metadados inválidos ignorado. |
| 4. Testes automáticos | Rodados no Windows em 2026-12-10: **128/128**, provedor ACE disponível, fixture encontrada. PERF: 200 inclusões em 0,512 s; registrar uma precificação em 0,031 s; consultar 201 registros em 0,109 s. Sem regressão: spec-009 99/99 e integração 26/26 (antes em SKIP, agora com as fixtures geradas pelo script), spec-010 171/171 e 164/164, spec-011 lote 1 224/224, spec-008 83/83. |

---

## spec-011, lote 3 (Steps 5 e 6): roteiro de 2026-12-10

Adapter e contratos públicos: `PriceTable_SalvarInstantaneo`, `PriceTable_ListarPrecificacoes`, `PriceTable_RecuperarIdentificacao`, `PriceTable_SincronizarCatalogo` e as macros `Setup_SincronizarCatalogoPrecificacoes` e `Setup_CriarBaseTabelasPrecos` (módulo `mod_PriceTable_PersistAdapter`), mais as rotinas puras que faltavam no `mod_PriceTable_CsvService`. Escrito no macOS e conferido só por script (balanço de blocos, variáveis não declaradas, nomes públicos repetidos, continuações de linha e tamanho dos nomes de módulo). **Ainda não foi compilado nem rodado.** Os testes não tocam em pasta nem em base de produção (detalhes abaixo).

**Instalar e rodar** (pelo script):

```
powershell -ExecutionPolicy Bypass -File tools\run_vba_tests.ps1
```

O script importa os dois módulos novos (`mod_PriceTable_PersistAdapter` e `tst_PriceTable_AdapterTests`, já em `tools/vba_modulos.txt`) e reinstala o `mod_PriceTable_CsvService` e o `tst_RunAll`. Os testes **modificam temporariamente a cópia de teste**: criam abas `tmp_test_s011_1`, `tmp_test_s011_2`... com uma `CfPcfic` sintética em cada uma (a `CfPcfic` verdadeira não é tocada) e as apagam no fim, junto com a pasta `%TEMP%\nc_spec011e_<data e hora>`. Se uma execução for interrompida, a próxima apaga as abas que sobraram. Com a estrutura do arquivo protegida, só os testes que precisam dessas abas aparecem como `[SKIP]`.

**Como os testes isolam o adapter:** o adapter tem três rotinas públicas de teste (`PriceTable_PersistenciaAmbienteTeste`, `PriceTable_PersistenciaMensagem` e `PriceTable_PersistenciaTentativas`), no mesmo padrão do `mod_PriceTable_UiAdapter`. Com o gancho ligado, o adapter lê a pasta, o nome do demonstrativo, a base do catálogo, o regime, a vigência, o município e a tabela do teste em vez de `ThisWorkbook` e da base de produção, e as mensagens não abrem `MsgBox` (ficam guardadas). Sem o gancho, o adapter lê tudo do Excel como na spec. Os contratos são chamados diretamente, como a spec-010 faz (ver "Primeira execução" abaixo).

**O que conferir na saída:**

- A linha `[INFO]` do início mostra se `ADODB.Stream` e o provedor ACE existem e se dá para criar abas. Sem ADODB.Stream ou sem ACE, partes dos testes viram `[SKIP]` e o lote não pode ser dado por testado.
- As linhas `[PERF]`: salvar 2.000 linhas (limite de 2,5 s, ou seja, 1,0 s do `.csv` mais 1,5 s do catálogo), salvar com o catálogo indisponível (cerca de 2 s, que são as duas esperas do RF-07), recuperar a identificação com 200 arquivos (limite de 0,5 s), a primeira listagem de 200 arquivos (registra os 200 pendentes) e a listagem de 200 pelo catálogo (limite de 1,0 s) e só pela varredura da pasta (sem limite, só informativo).
- As linhas `[WARN]` do teste 10: ele tenta salvar a `CfPcfic` **real** deste arquivo (numa pasta temporária) e confere a quantidade e o checksum contra a leitura direta da tabela. Se a tabela estiver vazia ou tiver colunas com outros nomes, o teste mostra o erro (por exemplo `1102` com o nome da coluna) e **não reprova**: avise-me, porque pode indicar uma diferença entre a spec e o arquivo real.
- Resultado esperado: cerca de 270 asserções, todas `[PASS]`, e nenhuma regressão nas specs 008, 009 e 010 nem nos lotes 1 e 2.

**Cobertura (teste automático):**

| Item | Teste | Observação |
|---|---|---|
| Rotinas puras (`MontarListaOrdenada`, `BuscarUltimaDoDemonstrativo`, ordenação) | 01 | sem Excel; arquivo com nome válido e conteúdo ruim é pulado; mesmo segundo ordena pelo sufixo `-n` |
| Critério 1 (pasta `.csv` do demonstrativo) | 03a, 03b | pasta ausente: o primeiro salvamento a cria |
| Critério 2 (nome único, `/ : _`) | 03bu a 03ca | quatro salvamentos, quatro arquivos; nome `TABELA D/A: B_C` vira `TABELA D-A- B-C` |
| Critérios 3, 5 e 9 (fidelidade, contagem, ida e volta) | 03k a 03ax | `PriceTable_LerCsv` sobre o que o adapter gravou; `Round(112,754; 2)`, vazio e texto nunca viram `0`, zero à esquerda do código de barras |
| Critério 6 (sigilo) | 03ay a 03bb | valores-sentinela de custo, frete, acordo, comissão, outros e margem na `CfPcfic` não aparecem no `.csv` |
| Critério 6B (frete) | 02j a 02o, 03q, 03cc | `""` e `XYZ` dão 1105; `"CIF "` vira `CIF` |
| Critério 6C (cotação) | 02p a 02s, 03cd, 04 | 1106 sem cotação; `5.15` no `.csv`, no catálogo e na 5ª posição da recuperação |
| Critérios 6D e 6E (regime, vigência, município, layout 2) | 05 | só pelo gancho (ver "Pendente" abaixo); vigência como `Date`, serial, texto e inválida; `LEGADO_PIS_COFINS` fica no layout 1 |
| Critério 7 (catálogo indisponível) | 06 | `.csv` gravado, caminho devolvido, 3 tentativas, texto do RF-07, base nunca criada; ao voltar, a listagem registra sem duplicar |
| Critério 8 (listagem) | 07 | três válidos (REV1, REV1, REV2), `lixo.csv`, registro de arquivo apagado; com e sem catálogo |
| Critério 10 (desempenho) | 11 | 2.000 linhas, 200 na listagem; a rede não entra (tudo local) |
| Critério 11 (estado do Excel) | 02c, 02e, 02o, 02t, 02x, 02ab, 03e, 06g, 07g | `ScreenUpdating`, `EnableEvents`, `Calculation` e `Cursor` iguais antes e depois, inclusive depois de erro |
| Critério 12 (recuperação) | 01u a 01ai, 08 | Exemplo01 e Exemplo02 na mesma pasta; sem `.csv`, base indisponível ou pasta inválida: `Empty`, sem erro; 200 arquivos |
| Erros 1101, 1102, 1103, 1105 e 1106 | 02 | 1103 vale também para a listagem; 1101 e 1102 antes de criar a pasta `.csv` |
| RF-08 e macros `Setup_*` | 06, 09 | sincronizar duas vezes inclui na primeira e nada na segunda; criar a base e recusar quando já existe |

**Teste manual (só o Excel do Windows mostra):**

1. **[Feito em 2026-12-10] Aviso do RF-07 de verdade.** Com a base central renomeada, salve uma precificação pelo botão: a mensagem "A precificação foi salva, mas não foi registrada no catálogo central..." aparece uma vez (depois de cerca de 2 s) e a spec-010 mostra "Precificação salva: ...". Os testes automáticos só conferem o texto.
2. **[Feito em 2026-12-10] Ciclo completo pela interface** (botão Salvar Precificação, Gerar Tabela de Preços, seletor, fechar sem salvar e reabrir): o `.csv` aparece em `<pasta da tabela>\.csv`, o seletor lista as precificações com a revisão certa e a abertura recupera nome, número, frete e cotação (spec-010, Critério 11). Erros de validação (por exemplo, arquivo nunca salvo) aparecem numa mensagem "Não foi possível salvar a precificação.", nunca na caixa de erro do VBA.
3. **[Feito em 2026-12-10] Critério 9 com a região em inglês (EUA).** Resultado: `RunAllTests` com 9 OK, 0 falhas (lote 3 281/281), com os tempos `[PERF]` já com ponto decimal, sinal de que o formato regional valeu. Mude o formato regional do Windows para Inglês (Estados Unidos), rode o `RunAllTests` de novo e confira que os testes continuam todos `[PASS]` (o `.csv` não pode depender de `,` ou `.` regional). Volte para Português (Brasil) depois.
4. **[Feito em 2026-12-10] Criar a base de verdade** (uma única vez; a base oficial foi criada no servidor e a linha do teste foi apagada, então ela está vazia, só com as 21 colunas): `Setup_CriarBaseTabelasPrecos` mostra o caminho completo e pede confirmação antes de criar `Cerulean_DB_TabelasPrecos.xlsx` em `G:\Ícaro\Cerulean_DB\sheets\database\`. Só rode quando for implantar. Em seguida, `Setup_SincronizarCatalogoPrecificacoes` informa quantos `.csv` foram registrados.
5. **Rede.** O Critério 10 (1,5 s para registrar no catálogo e 1,0 s para listar 200) foi medido só com arquivos locais. Meça uma vez com a base no servidor.

**Decisões e diferenças em relação à spec:**

- **Nome do módulo:** a spec chama o adapter de `mod_PriceTable_PersistenceAdapter` (33 caracteres), e o VBA aceita no máximo 31 (acima disso, o Excel importa como `Módulo1`, como já aconteceu). O módulo se chama **`mod_PriceTable_PersistAdapter`** (29 caracteres), em `src/vba/reports/services/`. Todas as rotinas mantêm os nomes e as assinaturas da spec.
- **Módulos de teste:** o nome antigo `tst_PriceTable_PersistenceContractTests` foi corrigido na spec (Module 6 e Step 6). Os testes ficam em três módulos: `tst_PriceTable_CsvContractTests` (lote 1), `tst_PriceTable_CatalogTests` (lote 2) e **`tst_PriceTable_AdapterTests`** (lote 3, ponto de entrada `RunPriceTableAdapterContractTests`, registrado no `tst_RunAll`).
- **Rotinas puras no Module 1** (como a spec manda): `PriceTable_MontarListaOrdenada`, `PriceTable_BuscarUltimaDoDemonstrativo` e a privada `OrdenarListaPorDataDesc`, sem dependência da spec-010. Privadas de apoio: `ItensOrdenadosPorDataDesc`, `ItemDeListaValido`, `MetadadosOuNada` e `SufixoDoNome`. Quando dois arquivos têm a mesma data e hora, vale o sufixo `-n` do nome (`-2` é mais novo que sem sufixo); empate total mantém a ordem de entrada.
- **Rotinas públicas a mais** (todas de teste, no padrão do `mod_PriceTable_UiAdapter`): `PriceTable_PersistenciaAmbienteTeste`, `PriceTable_PersistenciaMensagem` e `PriceTable_PersistenciaTentativas`. Fora dos testes ninguém as chama.
- **`PriceTable_SincronizarCatalogo` nunca dispara erro:** devolve `0` em qualquer falha (base ausente, bloqueada, demonstrativo fora de pasta local). A macro `Setup_SincronizarCatalogoPrecificacoes` usa a mesma lógica interna e mostra o motivo da falha.
- **Base ausente custa cerca de 2 s por salvamento.** O RF-07 manda tentar 3 vezes com 1 s entre as tentativas, e isso vale também quando o arquivo não existe (a rede pode ter caído). A sincronização do início do salvamento e da listagem falha na hora, sem esperar.
- **O salvamento nunca cria a base.** `Ado_AbrirConexaoExcelEscrita` só confere a pasta, não o arquivo; por isso o adapter confere o arquivo antes de abrir a conexão de escrita e trata a ausência como falha da tentativa.
- **O aviso do RF-07 aparece depois de restaurar o estado do Excel**, com a tela normal.
- **Código de Barras é coluna opcional** na `CfPcfic` (como já diz o `mod_PricingSchema`): se faltar, o campo sai vazio. Todas as outras colunas do layout são obrigatórias (erro 1102 com o nome da coluna).
- **A existência dos arquivos na listagem** é conferida por `GetAttr`, não por `Dir`, para não interferir na varredura `Dir` de `PriceTable_ListarArquivosValidos`. O resultado é o mesmo do RF-10.
- **Metadados novos:** `#data_vigencia` e `#municipio_ibge` saem vazios no demonstrativo de 2026 (RF-04A e Critério 6D), mesmo que o exemplo do Output Contract 01 mostre uma data no layout 1. A vigência aceita `Date`, serial do Excel, texto `yyyy-mm-dd` e, em último caso, texto que o Windows reconheça como data; qualquer outra coisa vira vazio, sem erro.
- **`Setup_CriarBaseTabelasPrecos` pede confirmação** mostrando o caminho, porque cria um arquivo no servidor. Se o arquivo já existe, não altera nada (nem acrescenta a aba).
- **Chamadas ao arquivo certo:** `Pricing_RegimeAtual` e as funções `Col_*` de 2027 são chamadas por `Application.Run` qualificado pelo nome deste arquivo, em tratamento de erro isolado.

**Pendente (para a spec-015 e o seu OK):**

- **Layout de 2027 (RF-04B) ainda não funciona num arquivo real.** O adapter lê as colunas de 2027 por `Col_CBS`, `Col_IBS`, `Col_PrecoSemIBSCBSCaixa` e `Col_PrecoSemIBSCBSUnitario`, como a spec-011 v1.5.0 manda. Essas funções não existem no projeto, e a spec-015 v1.1.0 fala em uma coluna única `Col_CBSIBS()` e em Preço NF (ajustes A-011B e A-011C, ainda pendentes de aprovação, que mudariam o layout 2: o `ipi` volta, `cbs` e `ibs` viram `cbs_ibs`, `preco_sem_cbs_ibs_*` viram `preco_nf_*`). Hoje, salvar num arquivo de 2027 termina em erro 1102 ("a função Col_CBS do demonstrativo de 2027 não existe neste arquivo"). Os testes do layout 2 passam os nomes das colunas pelo gancho; quando a spec-015 e os ajustes forem decididos, a escolha das colunas está concentrada em `NomeDaColunaTela` e `Colunas2027`.
- **Regime em arquivo de 2026:** `Pricing_RegimeAtual` não existe, então `#regime`, `#data_vigencia` e `#municipio_ibge` saem vazios e `#versao` é `1`, como manda o Critério 6D.

**Auditoria (skill `code-spec-validator`), situação em 2026-12-10, antes do teste no Windows:**

| Estágio | Resultado |
|---|---|
| 1. Contratos e assinaturas | As 4 funções e as 2 macros do Module 5 seguem as assinaturas da seção 4 e dos Integration Contracts 01, 02 e 04 (tipos de retorno e posições de `Array` e matriz). `PriceTable_MontarListaOrdenada` e `PriceTable_BuscarUltimaDoDemonstrativo` seguem o Module 1. Output Contract 02: o adapter preenche `#registros` e `#checksum_preco_final_caixa` com a mesma função do serializador antes de `Catalogo_Inserir`. Desvios listados acima (nome do módulo, três rotinas de teste, Código de Barras opcional). |
| 2. Escopo e referências soltas | Sem `TODO` nem stub. O adapter não formata CSV, não escreve SQL e não abre formulário; o serviço puro continua sem `Range`, `Worksheet`, `Application`, `ThisWorkbook` e `MsgBox` (conferido por busca). Única interface: o aviso do RF-07 e as macros `Setup_*`. |
| 3. Resiliência | Estado do Excel restaurado em todas as saídas de `SalvarInstantaneo` e `ListarPrecificacoes` (normal e erro); conexão ADO fechada em cada tentativa; `RecuperarIdentificacao` e `SincronizarCatalogo` nunca disparam erro; pasta `.csv` não é criada se a validação ou a leitura da tabela falharem; listagem e recuperação com pasta ausente, vazia ou inválida devolvem `Empty`. |
| 4. Testes automáticos | Registrados no `tst_RunAll` (linha da spec-011, lote 3). 1ª e 2ª execuções interrompidas; 3ª execução: 279/280 (08n, desempenho). **4ª execução (2026-12-10, commit b6e1d79): 281/281**, RunAllTests com 9 OK, 0 falhas, sem regressão. |

**Primeira execução e correções (2026-12-10):**

- **1ª execução: erro de compilação** em `CaminhoTemp` (linha 1691 no editor). A função tinha sido renomeada de `Caminho` para `CaminhoTemp`, mas a linha do retorno continuou atribuindo a `Caminho`, que o `Option Explicit` acusa como variável não definida. A checagem por script não pegou porque tratava todo `Dim` do arquivo como declaração de módulo, inclusive os de dentro das rotinas; corrigida.
- **2ª execução: teste 01 inteiro aprovado (35/35); parou no 02a** com a caixa de erro do VBA ("Salve o demonstrativo em uma pasta local ou de rede..."). O erro 1103 saiu do jeito certo, mas os testes chamavam os contratos por `Application.Run`, e um erro levantado dentro de uma macro chamada assim não volta para quem chamou (o mesmo fato já registrado no lote 1 e no checklist). A interface da spec-010 tinha o mesmo problema em produção: qualquer erro de validação abriria a caixa do VBA para o usuário.
- **Correção (spec-010 v1.6.0, spec-011 v1.5.1):** o `mod_PriceTable_UiAdapter` chama `PriceTable_SalvarInstantaneo`, `PriceTable_ListarPrecificacoes` e `PriceTable_RecuperarIdentificacao` diretamente e mostra "Não foi possível salvar a precificação." ou "Não foi possível listar as precificações salvas." com o erro. Saíram o aviso "depende da spec-011" e o controle de aviso único por ação, que só existiam enquanto a spec-011 faltava; o Critério 7 fica só para a spec-008, que continua por `Application.Run`. Os testes do lote 3 também chamam direto, e o teste 17 da spec-010 passou a usar "spec-008".
- **3ª execução: 279/280.** O `RunAllTests` terminou, sem regressão: spec-009 99/99 e 26/26, spec-010 171/171 e 164/164, spec-011 lotes 1 e 2 224/224 e 128/128, spec-008 83/83. Os testes de erro 02a a 02ac passaram (a chamada direta funcionou). PERF: salvar 2.000 linhas em 0,438 s; listar 200 pelo catálogo em 0,293 s e pela varredura em 0,277 s; salvar com o catálogo fora do ar em 1,25 s. A única falha foi o **08n**: recuperar com 200 arquivos (100 mais novos de outro demonstrativo, 101 leituras de metadados) levou 0,906 s, acima dos 0,5 s do Critério 12. Hipótese: é a primeira leitura de arquivos recém-gravados (o Windows, e em geral o antivírus, examinam cada arquivo na primeira abertura). A varredura do 11f lê 200 metadados já lidos antes em 0,277 s (cerca de 1,4 ms por arquivo), enquanto a primeira listagem desses mesmos arquivos levou 2,688 s. Na abertura real, os `.csv` foram gravados bem antes.
- **Ajuste do teste 08n (para a 4ª execução):** a recuperação é medida duas vezes. A 1ª chamada (arquivos recém-gravados) só aparece como `[PERF]`; o limite de 0,5 s vale para a 2ª (08n), e o 08o confere que ela devolve o mesmo. Se a 2ª também passar de 0,5 s, a hipótese cai e o problema é da rotina.
- **4ª execução: 281/281.** Recuperação com 200 arquivos: 1ª chamada 0,391 s, 2ª chamada 0,184 s (08n aprovado). A 1ª chamada variou de 0,906 s para 0,391 s entre execuções, o que reforça que o custo extra é da primeira leitura de arquivos novos, e não da rotina. Outros PERF: salvar 2.000 linhas em 0,164 s; listar 200 pelo catálogo em 0,273 s e pela varredura em 0,230 s; salvar com o catálogo fora do ar em 1,70 s.
- **Desvio conhecido, ainda não corrigido (decisão do usuário: só medir de novo):** o RF-12 diz que só o bloco de metadados de cada arquivo é lido, mas `PriceTable_LerMetadados` (lote 1) lê o arquivo inteiro e só interpreta o começo. Com os arquivos de 2 linhas do teste isso não pesa; com tabelas reais lidas pela rede, pesaria na recuperação, na varredura da listagem e na sincronização.
- **Testes manuais (2026-12-10):** feitos o 1 (aviso do RF-07 pelo botão), o 2 (ciclo completo pela interface), o 3 (Critério 9 com o Windows em inglês, EUA: 9 OK, 0 falhas) e o 4 (base oficial criada no servidor, hoje vazia). Pendente: o 5 (Critério 10 com a base no servidor). Na spec-011, ficaram marcados os Critérios 1 a 9 (menos 6D e 6E), 11 e 12 e os Steps 1, 2, 3, 4 e 6; abertos os Critérios 6D, 6E e 10 e o Step 5 (layout de 2027).
- **Aviso do teste 10:** a `CfPcfic` real do arquivo de teste deu 1101 ("Não há produtos precificados para salvar"). É o esperado se ela estiver sem produtos; com produtos, seria um problema na leitura da tabela.

---

## spec-015, Step 1 (paridade do motor de 2026): roteiro de 2026-12-10

O Step 1 congela o que o motor de 2026 calcula hoje, antes de qualquer mudança nos módulos compartilhados (Critério 14). Nada do motor de 2026 foi alterado. Arquivos novos: `tests/fixtures/gen_mock_impostos_2026.py` (bases sintéticas) e `src/vba/pricing/services/tst_Pricing2026_ParityTests.bas` (teste). O teste ficou num módulo próprio, e não no `tst_Pricing2027_ContractTests.bas` como a spec dizia: ele tem de rodar no demonstrativo de 2026, que não recebe os módulos de 2027. Escrito no macOS e conferido só por script (blocos, variáveis, continuações de linha e strings em ASCII) e por uma simulação em Python do motor de 2026, que reproduz as 44 conferências de ambiente. **Ainda não foi compilado nem rodado.**

**Instalar e rodar** (pelo script, duas vezes):

```
powershell -ExecutionPolicy Bypass -File tools\run_vba_tests.ps1
```

1. **1ª execução: congela.** O script gera as duas bases sintéticas (`mock_Cerulean_DB_Impostos_2026.xlsx`, com as colunas `calc_*`, e `..._sem_calc.xlsx`, sem elas), importa o `tst_Pricing2026_ParityTests` (e os módulos do motor de 2026, se faltarem) e roda tudo. Sem `tests\fixtures\paridade_2026.csv`, o teste o grava, **só se todas as conferências passarem**, e relê o arquivo gravado. O script faz o commit do `.csv` junto com o log (mensagem `... + congelamento tests/fixtures/paridade_2026.csv`).
2. **2ª execução: compara.** Com o `.csv` versionado, o teste roda o motor de novo e compara as 2.800 linhas × 11 valores com o congelado. É a prova de que o congelamento é reprodutível. Daqui em diante, toda execução do `RunAllTests` no demonstrativo confere a paridade (Steps 2 a 7 da spec-015).

**O que o teste faz no arquivo de teste (e desfaz no fim):**

- **Base de impostos:** copia a base sintética para `<pasta do arquivo>\src\sheets\Cerulean_DB\database\Cerulean_DB_Impostos.xlsx`, o primeiro lugar onde o `Config_ResolveDatabaseFile` procura, com um arquivo `paridade_2026.marca` ao lado. No fim, apaga a cópia, a marca e as pastas que criou. Se já existir uma base ali que não seja do teste, o teste não roda (`[SKIP]`) e não a sobrescreve. Se uma execução for interrompida, a próxima reconhece a marca e apaga os restos.
- **Tabelas:** renomeia a `CfPcfic`, a `CfOperações` e a `CfExcecoesImpostos` verdadeiras para `tstpar_<nome>` e cria as sintéticas numa aba `tmp_par2026_1`. No fim, apaga a aba e devolve os nomes (o teste confere). A `CfPcfic` sintética tem só as 19 colunas que o motor usa, então o resultado não depende do layout da tabela do arquivo.
- **UF:** escreve a sigla em `AreaCartoes!E9` e devolve o conteúdo original no fim.

**Entradas congeladas:** 50 SKUs × 8 operações (as 6 da `CfOperações` do modelo, uma não cadastrada e a vazia) = 400 linhas por execução do motor.

| Cenário | Base | UF | Modos | Linhas |
|---|---|---|---|---|
| A | com `calc_*` | MG | os 5 (margem, PFC, PFU, PBC, PBU) | 2.000 |
| C | com `calc_*` | `sp` (minúsculas) | margem | 400 |
| B | sem `calc_*`, exceções na `CfExcecoesImpostos` local | MG | margem | 400 |

O cenário B tem de dar exatamente o mesmo que o A: as duas fontes de exceção (base e tabela local) têm de levar ao mesmo resultado. Os casos de borda (IPI e ST juntos, alíquotas como texto, `calc_*` com `Não`/`não`/`NÃO`/`Nao`, SKU fora da base, custo zero, negativo ou texto, âncora vazia ou inválida, Qtd 0, operação em minúsculas) estão descritos no cabeçalho do `gen_mock_impostos_2026.py` e do `.bas`.

**O que conferir na saída:**

- `[INFO] Base sintética posta em ...` e `[INFO] Tabelas sintéticas na aba tmp_par2026_1; renomeadas durante o teste: 3` (ou menos, se o arquivo não tiver alguma delas).
- Para cada cenário: `47 SKUs lidos da base sintética` e `colunas calc_* na base = sim/não`.
- As 44 conferências de ambiente (por exemplo `26001 ICMS = 0,12/1,0325`): provam que o motor leu a base e as tabelas sintéticas, e não as do arquivo.
- 1ª execução: `[INFO] Congelamento gravado: ...` e a releitura com 0 diferenças. 2ª execução: `Critério 14: 2800 linhas x 11 valores iguais ao congelado (diferença < 1E-12): 0 diferença(s)`.
- `Tabela CfPcfic do arquivo de volta ao nome original` (e o mesmo para as outras duas).
- Resultado esperado: 60 asserções (57 se o arquivo não tiver alguma das três tabelas), todas `[PASS]`, e nenhuma regressão nas specs 008 a 011.

**Se houver diferença:** o teste mostra até 20 linhas `[DIFF]` (linha do `.csv`, cenário, modo, código, operação, coluna, valor congelado e valor obtido). "Entradas diferentes" indicam que o teste ou o gerador da base mudou depois do congelamento (não é regressão do motor). Para congelar de novo, de propósito, apague o `.csv` do git e rode duas vezes.

**Decisões e diferenças em relação à spec:**

- **Comparação:** a spec pede diferença menor que 10⁻¹². O `.csv` guarda os números com 15 algarismos significativos (`Str$`), então a tolerância é 10⁻¹² absoluta para valores até 1 e relativa (10⁻¹² × valor) acima de 1. Preços de milhares de reais não cabem em 15 algarismos com 12 casas decimais.
- **Base sintética, e não a de produção:** a base real vai mudar (cadastro de 2027, P2) e a paridade não pode depender dela. A sintética cobre as mesmas combinações (ICMS 4/7/12/18%, IPI de 0 a 9,75%, ST junto com IPI, PIS/COFINS em pontos percentuais e em fração).
- **`gen_mock_impostos_2026.py` não pode mudar:** o congelamento depende dele. As exceções da tabela local estão repetidas no `.bas` (`FlagsDoSku`); o cenário B confere que as duas listas são iguais.

---

## spec-015, Steps 2 a 7 (motor de 2027): roteiro de 2026-12-11

Implementação completa da spec-015 v1.2.0, escrita no macOS e conferida só por scripts (balanço de blocos, identificadores não declarados, nomes públicos repetidos entre módulos, strings em ASCII, codificação Windows-1252 com CRLF) e por uma simulação em Python das fórmulas, que reproduz os valores dos Critérios 1 a 8 da spec. **Nada foi compilado nem rodado no Excel.** Código novo em `src/vba/pricing2027/`:

| Arquivo | Papel (módulo da spec) |
|---|---|
| `domain/mod_PricingSchema2027.bas` | Module 1: regime, modos, colunas, tetos, nomes, IBGE, erros 1401–1407 |
| `domain/cls_Regime2027DTO.cls`, `cls_Aliquotas2027DTO.cls` | Module 2: DTOs |
| `domain/cls_Produto2027.cls` | Module 5: alíquotas efetivas e frações do PFC (seção 3.3) |
| `data/mod_Imposto2027Repository.bas` | Module 3: pinça de quatro níveis, leitura estrita, colunas faltantes |
| `services/mod_Pricing2027_Calculo.bas` | Module 6: encargos, PFC por âncora, margem (peça da DLL) |
| `services/mod_Pricing2027_Engine.bas` | Module 7: motor, porta pública, cache, herança |
| `services/mod_PricingSetup2027.bas` | Module 8: `Setup_Preparar2027` |
| `services/sheet_TabelaCustos2027.vb`, `sheet_AreaCartoes2027.vb` | Module 9: módulos de planilha (colar à mão) |
| `services/tst_Pricing2027_ContractTests.bas`, `tst_Pricing2027_IntegTests.bas` | Module 10: testes |
| `src/vba/shared/common/mod_DataUtils.bas` | Module 4: `Util_AliquotaFracaoEstrita` e `Util_TentarData` (só funções novas) |
| `tests/fixtures/gen_mock_impostos_2027.py` | bases sintéticas (principal, `_sobreposta` e `_sem_calc_cbs`) |

### Preparar o arquivo de teste de 2027 (uma vez)

1. Copie `assets/templates/@Demonstrativo de precificação 2027.xlsm` para uma pasta fora do repositório e dê um nome **com "2027"**, por exemplo `C:\Testes\Demonstrativo de Precificacao 2027.xlsm`. O `run_vba_tests.ps1` e o `tst_RunAll` descobrem o host (`DEMONSTRATIVO27`) por esse nome. Crie a pasta `data\` ao lado dela se quiser testar com bases de produção (os testes automáticos não precisam).
2. Rode o script (o caminho fica guardado em `tools\run_vba_tests.local.json`, uma entrada por host):

   ```
   powershell -ExecutionPolicy Bypass -File tools\run_vba_tests.ps1 -Arquivo "C:\Testes\Demonstrativo de Precificacao 2027.xlsm"
   ```

   No arquivo de 2027 o script **remove** `mod_Multidirectional_Engine` e `tst_Pricing2026_ParityTests` (a porta pública do motor de 2027 tem os mesmos nomes), importa os módulos de `src/vba/pricing2027` (linhas `DEMONSTRATIVO27` do `tools/vba_modulos.txt`) e também os comuns (`DEMONSTRATIVO`), inclusive `mod_PricingCatalogo`, `mod_CatalogoService`, `mod_ProdutoRepository` e `cls_ProdutoDTO`, que o motor chama. O log vai para `tests/results/ultimo-demonstrativo27.log`.
3. Os dois `sheet_*2027.vb` **não** são instalados pelo script (ele só avisa quando mudam). Para o uso real, cole `sheet_TabelaCustos2027.vb` no módulo da aba `TabelaCustos` e `sheet_AreaCartoes2027.vb` no da aba `AreaCartoes`. Os testes automáticos não dependem deles.
4. Se o Editor VBA acusar "Nome ambíguo" na compilação, sobrou um módulo do motor de 2026 no arquivo (o script avisa o que removeu).

**Ordem recomendada:** 1) o arquivo de 2026, duas vezes (Step 1: congela e compara a paridade); 2) o arquivo de 2027. O arquivo de 2026 também passou a rodar o `tst_RunAll` com a coluna de host `DEMONSTRATIVO26` (só a paridade) e ignora as linhas `DEMONSTRATIVO27`.

### O que o `RunAllTests` roda no arquivo de 2027

Os testes comuns aos dois demonstrativos (specs 009, 010, 011 e 008) e os dois novos da spec-015:

- `RunPricing2027ContractTests`: sem planilha; as alíquotas vêm de DTOs e de coleções em memória (o que o ADO devolveria). Cobre `Util_AliquotaFracaoEstrita` e `Util_TentarData` (Safezone do Step 2), o schema de 2027, os **casos de ouro 1, 2, 2b, 3, 3B, 3C e 3D e a referência SEFA-PR** (Critérios 1 a 4), a ida e volta nos cinco modos (5), as bases dos encargos e a conferência da NF (6 e 7), fator, redução, `calc_cbs` e `calc_ipi` (8), a vigência (9), a pinça por município e a leitura estrita (10 e 11) e a independência de PIS/COFINS (12). O teste 09 repete os Critérios 9 a 11 sobre as bases sintéticas (precisa do provedor ACE; sem ele ou sem as bases, aparece `[SKIP]`).
- `RunPricing2027IntegrationTests`: no Excel, sobre uma `CfPcfic` sintética numa aba `tmp_par2027_1` (a verdadeira fica renomeada `tstpar27_CfPcfic` durante o teste e volta ao nome no fim). Cobre o motor linha a linha e o RF-11 (01), a ida e volta nos quatro modos de preço (02), **a herança** (Critério 13), o cache e a troca de vigência em menos de 5 s (15), o desempenho de 2.000 linhas (16, só informativo), a restauração do estado e da tabela em cada erro 1401, 1402, 1404, 1405, 1406 e base ausente (17), **o `Setup2027_Preparar` idempotente e a recusa do `cfg_RegimeModelo = LEGADO`** (18) e a porta pública (08). O teste do Setup guarda e devolve os nomes `cfg_*` e as células `U5`, `V5`, `U7` e `V7` de `AreaCartoes`.

**O que conferir na saída:**

- As linhas `[SKIP]` do teste 09 e do `[INFO]` do início da integração: sem a base sintética ou sem ACE, quase tudo da integração some. O lote só vale como testado sem `[SKIP]`.
- `[PERF] 2.000 linhas: ... s (1ª vez ...) e ... s (cache quente)`. O Critério 16 compara o 2º valor com o motor de 2026 para o mesmo número de linhas. O `RunPricing2026ParityTests` registra o tempo do motor de 2026 (400 linhas por execução do motor); compare por linha. Esse critério não é automático porque os dois motores não existem no mesmo arquivo.
- Linhas `Tabela CfPcfic do arquivo de volta ao nome original`.
- O caso 3D do usuário usa o G exato `1000 / (1 − 0,12) = 1.136,3636`: com o PFC arredondado em duas casas (1.375,57), o motor dá 1.136,3651, que fica 0,0051 acima dos "1.136,36" da spec (limite 0,005). O teste compara com o valor exato.

### Teste manual (só o Excel mostra)

1. **Setup no arquivo de verdade.** Na cópia do modelo de 2027 (ainda com a coluna `CBS` no lugar de `Pis/Cofins`), rode `Setup_Preparar2027`: o resumo deve dizer que `CBS` virou `CBS/IBS`, que `P. Base - Ex IPI/ST` e `P.Base Un - Ex IPI/ST` viraram `Preço NF Caixa` e `Preço NF Unitário`, onde ficaram `cfg_DataVigencia` e `cfg_MunicipioIBGE` (células `V5` e `V7` de `AreaCartoes`, com rótulos em `U5` e `U7`) e se a base de impostos tem as abas e colunas de 2027. Rode de novo e confira que nada muda. **Se esses endereços atrapalharem o layout da aba, mova o nome** (Fórmulas > Gerenciador de Nomes): o gatilho da aba e o motor seguem o nome.
2. **Base de verdade.** Preencha `data\Cerulean_DB_Impostos_2027.xlsx` (Leia-me da própria base), ponha-a no lugar da oficial **depois** de levar os "Não" da `CfExcecoesImpostos` para os `calc_*` (senão o arquivo de 2026 passa a ignorá-los) e confira: vigência 01/01/2027 e 01/04/2027, a UF PR, um SKU com IPI e ST.
3. **Gatilhos da aba** (colar `sheet_AreaCartoes2027.vb` e `sheet_TabelaCustos2027.vb`): mudar a UF, a vigência e o município recalcula a tabela; editar a margem, o Preço Final e o Preço NF muda a âncora (negrito); digitar um código novo busca custo e cadastro. Data de vigência vazia ou de 2026 mostra a mensagem do erro 1404 ou 1401 e não mexe na tabela.
4. **Herança** (depende da spec-012): só os testes automáticos cobrem o `Pricing_ImportarLinhasHerdadas`, com o custo e a quantidade vindos de um gancho de teste.

### Decisões e diferenças em relação à spec

- **Dois módulos de teste:** a spec previa um só (`tst_Pricing2027_ContractTests`). Ficaram dois (`tst_Pricing2027_ContractTests` e `tst_Pricing2027_IntegTests`; o nome do segundo tem de caber em 31 caracteres) para separar o que roda sem planilha do que precisa do Excel.
- **Gancho de teste no motor:** `Pricing2027_AmbienteTeste` (base, UF, vigência, município, operações e custos) deixa o teste de integração fora da base de produção, de `AreaCartoes`, de `CfOperações` e do pacote de custos. Sem o gancho, nada disso é lido.
- **Nome da aba de IBS por UF:** `Aliquotas_IBS_UF` (maiúsculo, como na spec). O Excel e o ADO ignoram a caixa do nome da aba.
- **RF-11:** a mensagem única lista os códigos que não estão na base e também as operações **não cadastradas**. Operação **vazia** limpa as derivadas sem aviso (o usuário ainda está digitando, e a mensagem apareceria a cada código novo).
- **Resposta do `Pricing_ImportarLinhasHerdadas`:** montada à mão no formato do RF-02 da spec-013 (`Status`, `Success`, `ErrorCode`, `ErrorMessage`, `Etapa`, `CorrelationId`, `DuracaoMs`, `PayloadResponse.linhas`), para o módulo não depender do `JsonConverter` (que exige a referência "Microsoft Scripting Runtime"). O `CorrelationId` é um GUID gerado aqui, porque a assinatura da spec não traz o da requisição. Aceita o cabeçalho como vetor ou como matriz de uma linha. Se o cadastro ou o custo não puderem ser preenchidos depois da substituição, devolve `ERRO 1407` com o motivo (a tabela já foi substituída).
- **Posição de `cfg_DataVigencia` e `cfg_MunicipioIBGE`:** a spec diz "ao lado da UF". Sem ver o layout da aba, o Setup cria os nomes em `V5` e `V7`, com rótulos em `U5` e `U7`, só se esses nomes ainda não existirem.
- **Setup e a coluna `CBS`:** o `Setup_Preparar2027` converte `Pis/Cofins` **e** `CBS` em `CBS/IBS`, porque os dois modelos em `assets/templates` trazem `CBS` nessa posição. O `.xlsm` do modelo de 2027 não foi alterado: a conversão acontece quando o `Setup_Preparar2027` roda.
- **Total Encargos (%):** a coluna de fórmula `Total Encargos (%)` do modelo continua somando `Frete:Outros` e `ICMS:ICMS ST` (regra de 2026). Em 2027, comissão e acordo incidem sobre o Preço de NF e não estão na soma, então a coluna deixa de ser o `E` do motor. A spec não a menciona; decidir se ela some ou muda.
- **Código da spec-011 para o layout 2 (feito em 2026-12-11, depois do erro 1102 ao salvar no 2027):** `mod_PriceTable_CsvService` (colunas `ipi`, `cbs_ibs`, `preco_nf_caixa`, `preco_nf_unitario`; posição 14 reservada) e `mod_PriceTable_PersistAdapter` (chama `Col_CBSIBS`, `Col_PrecoNFCaixa` e `Col_PrecoNFUnitario`; o gancho `colunas2027` agora tem 3 nomes) seguem o layout 2 da spec-011 v1.6.0. Os testes dos lotes 1 e 3 foram ajustados (exemplo do layout 2: `ipi` 0, `cbs_ibs` 0,087921). O teste 05ac do lote 3 passou a esperar 1102 só no arquivo de 2026; no de 2027 as funções existem e o salvamento tem de dar certo. **Ainda não rodado:** rode os dois arquivos de novo.
- **Critério 16:** medido e registrado, mas não comparado automaticamente com o motor de 2026 (os dois motores não podem estar no mesmo arquivo).
- **Critério 12 (busca no código-fonte):** feita à mão: nenhum arquivo de `src/vba/pricing2027/` usa as constantes de PIS e COFINS.

---

## spec-010, Steps 7 e 8, e spec-012, Step 1: roteiro de 2026-12-12

**Step 7** já estava implementado e testado no lote A e no lote B (cotação do dólar, condição de pagamento, data de publicação e `PriceTable_DefinirIdentificacao`, Critérios 17 a 19). Nesta entrega só mudou o `frmSelecionarPrecificacao`: a data de publicação passa a ser lida pelo `Util_TentarData` (spec-015, `mod_DataUtils`), como pede o RF-11, no lugar do leitor local `TentarDataDMA`.

**Step 8** (bloqueio de "Salvar como" e botão Nova revisão, RF-19) depende do Module 1 da spec-012, que foi implementado junto (**spec-012, Step 1**): `src/vba/engine/services/mod_Engine_NomenclaturaService.bas`, fonte única das regras de nome, importado no Engine **e** nos dois demonstrativos (`AMBOS` no `tools/vba_modulos.txt`).

| Arquivo | O que mudou |
|---|---|
| `src/vba/engine/services/mod_Engine_NomenclaturaService.bas` | novo (spec-012, Module 1 inteiro) |
| `src/vba/engine/services/tst_Engine_NomenclaturaTests.bas` | novo: `RunEngineNomenclaturaContractTests` (Critérios 12 e 5 da spec-012) |
| `src/vba/reports/services/mod_PriceTable_UiAdapter.bas` | `PriceTable_AntesDeSalvar`, `PriceTable_NovaRevisao` e `PriceTable_PlanejarNovaRevisao` |
| `src/vba/pricing/services/mod_PricingSetup.bas` | `Setup_CriarBotaoNovaRevisao`; a criação do botão virou um auxiliar comum aos dois botões |
| `src/vba/pricing/services/workbook_BeforeSave.vb` | novo: snippet do `Workbook_BeforeSave` (colar à mão no `ThisWorkbook`) |
| `src/vba/reports/ui/frm_SelecionarPrecificacao.vb` | data de publicação pelo `Util_TentarData` |
| `src/vba/reports/services/tst_PriceTable_UiContractTests.bas` | testes 23 a 25 (Critério 20) |
| `src/vba/shared/tests/tst_RunAll.bas` | linha nova `RunEngineNomenclaturaContractTests` (host `AMBOS`) |

Escrito no macOS e conferido só por script (blocos balanceados, strings em ASCII, Windows-1252 com CRLF). **Nada foi compilado nem rodado no Excel.**

**Instalar e rodar** (nos dois demonstrativos, 2026 e 2027; o script importa os dois módulos novos sozinho):

1. Rode o `run_vba_tests.ps1` normalmente.
2. Cole o `Workbook_BeforeSave` de `src/vba/pricing/services/workbook_BeforeSave.vb` no `ThisWorkbook`. O script não instala `workbook_*.vb`. Se já existir um `Workbook_BeforeSave`, ponha a linha `Call PriceTable_AntesDeSalvar(SaveAsUI, Cancel)` no início dele.
3. Na Janela Imediata, rode uma vez `Setup_CriarBotaoNovaRevisao`. O botão aparece à direita de Salvar Precificação, com o estilo de Opções. Rodar de novo só avisa.

**O que o `RunAllTests` cobre agora:**

- `RunEngineNomenclaturaContractTests` (em memória): decomposição de `1010 - PR - NORTE - PIONEIRO - REV4.xlsm`, `rev12` minúsculo, `1002 - PR - X.xlsm` fora do padrão, próxima revisão (`REV1`, `REV3`, `REV10` → 11), próximo número livre (faixa vazia, cheia e fora de ordem), sanitização (`A/B: C?` → `A-B- C-`), nomes de orçamento e o texto de `cfg_RegistroEngine`.
- `RunPriceTableUiContractTests`, testes novos:
  - **23:** `PriceTable_AntesDeSalvar` cancela com `SaveAsUI = True` e mostra o aviso do RF-19; com `SaveAsUI = False` (Ctrl+S) não cancela.
  - **24:** nome da próxima revisão sem disco (REV2 numa pasta com REV1, REV2 e REV10 → REV11; arquivo fora do padrão).
  - **25 (ponta a ponta):** cria `tmp_test_novarevisao` **ao lado do arquivo de teste**, com uma cópia dele salva como `1002 - PR - TESTE NR - REV2.xlsm` e arquivos vazios `REV1` e `REV10`. Abre a cópia sem eventos, com as macros ligadas (`AutomationSecurity` baixo durante o teste), e roda `PriceTable_NovaRevisao` **dentro da cópia**. Confere que nasce a `REV11`, identificada (RF-17), e que uma cópia fora do padrão só avisa. Fecha tudo sem salvar e apaga a pasta, inclusive em erro. O arquivo de teste não é salvo nem renomeado. Faz `[SKIP]` se o arquivo nunca foi salvo.

**Testes manuais (Critério 20):**

- Arquivo > Salvar como (ou F12): aparece o aviso "Para criar outra tabela, use o Nano Cores Engine..." e nada é salvo. Ctrl+S continua salvando.
- Numa pasta com `1002 - PR - DEMAIS REGIÕES - REV1.xlsm`, `REV2` e `REV10`, abra a `REV2` e clique em **Nova revisão**. A `REV2` é salva, e o arquivo aberto passa a ser `... - REV11.xlsm`, já com a caixa mostrando `REV11` e sem formulário. Feche e reabra a `REV11`: nenhum aviso.
- Num arquivo com nome fora do padrão (por exemplo `Demonstrativo de precificação.xlsm`), Nova revisão só avisa "Este arquivo não segue o padrão de nome das revisões..." e não cria nada.

**Decisões e diferenças em relação à spec:**

- **spec-012 implementada só no Step 1**, a pedido do Ícaro (2026-12-12), porque o Step 8 da spec-010 depende dela. O fallback "Esta etapa depende da spec-012..." do Integration Contract 06 não foi implementado: o módulo vai junto no demonstrativo, e as chamadas são diretas.
- **`PriceTable_PlanejarNovaRevisao`** (Public, acréscimo ao Module 2): é a parte da Nova revisão que não depende de disco, separada para o teste 24. O próprio arquivo atual entra na conta da próxima revisão, mesmo que a listagem da pasta não o traga.
- **Depois do `SaveAs`**, a Nova revisão aplica o RF-17 no arquivo novo (origem e caixa com a nova revisão, pelo `PriceTable_AoAbrirDemonstrativo`) e salva de novo. Assim a revisão nova já fica gravada identificada, e o Excel não pergunta se quer salvar ao fechar. Ao terminar, mostra "Revisão criada: <nome>".
- **O arquivo atual é conferido antes de salvar:** fora do padrão, a Nova revisão avisa sem salvar nada.
- **Nomes do Module 1 da spec-012:** `Engine_NomeArquivoDemonstrativo`, `Engine_NomePastaTabela` e `Engine_NomeArquivoOrcamento` devolvem `""` quando falta alguma parte (número, UF, nome, cliente ou revisão < 1), em vez de levantar erro. `Engine_ProximaRevisao` e `Engine_ProximoNumeroLivre` comparam números como inteiros (`01002` = `1002`; chave de texto ou numérica no `Dictionary`). `Engine_DecomporNomeOrcamento` aceita o nome com ou sem extensão.
- **`Util_TentarData` no seletor:** o campo só aceita dígitos e barras, e um texto só de dígitos seria lido pelo `Util_TentarData` como número de série do Excel. Por isso a data digitada precisa ter a barra.

Ao terminar, mande o resumo do `RunAllTests` dos dois arquivos, ou as linhas `[FAIL]` e o ponto em que a compilação parou, se parar.

---

## Checklist para quem implementa uma spec nova

- [ ] Módulo `tst_<Assunto>_ContractTests.bas` com um `Public Sub Run...` sem argumentos obrigatórios, que sinaliza falha com `TstFalhar numero, fonte, descricao` (do `tst_RunAll`) quando alguma asserção falha ou quando o tratador de erro da entrada pega um erro inesperado. Não use `Err.Raise` direto nesses pontos: dentro do `RunAllTests`, o erro não atravessa o `Application.Run` e interrompe a execução inteira. Rodado sozinho, `TstFalhar` levanta o erro normalmente.
- [ ] Nome de módulo, classe ou UserForm com **no máximo 31 caracteres** (limite do VBA).
- [ ] Testes de integração usando uma base sintética gerada por `tests/fixtures/gen_*.py`.
- [ ] **Uma linha nova em `RegistroDeTestes`** (`src/vba/shared/tests/tst_RunAll.bas`), no formato `"HOST|Macro|spec-NNN|Descrição"`, e uma linha na tabela do passo 5 deste guia.
- [ ] Linha `Instalação:` no cabeçalho de todo `.vb`.
- [ ] Todo módulo, classe ou UserForm novo ganha uma linha em `tools/vba_modulos.txt` (`HOST|caminho`), para o script importá-lo na primeira vez.
- [ ] Os módulos de teste imprimem com `TstLog` (do `tst_RunAll`), não com `Debug.Print`, para a saída chegar ao log do script.
