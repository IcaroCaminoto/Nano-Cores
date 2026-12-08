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

## 4. Instalar o código (Editor VBA, Alt+F11)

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
| Demonstrativo | `RunPriceTableUiContractTests` (guarda e devolve a identificação e a caixa que já existirem) | 010 |
| Demonstrativo | `RunPdfCoreContractTests` | 008 |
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
- A recuperação na abertura e a cópia para outra pasta (Step 6) e o botão Nova revisão (Step 8) ainda não foram implementados.

**Diferenças em relação à spec:**

- A condição de pagamento vazia volta a `30 dias` ao clicar em Gerar, e não ao sair do campo. Os controles criados em tempo de execução não têm o evento Exit.
- A data de publicação é lida por um leitor local de `dd/mm/aaaa`, porque o `Util_TentarData` (spec-015) ainda não existe.
- Se a coluna A estiver oculta, a caixa é sincronizada com a coluna reexibida por um instante, para ficar ancorada na largura certa.

Ao terminar, mande o resumo do `RunAllTests`, ou as linhas `[FAIL]` e o ponto em que a compilação parou, se parar.

---

## Checklist para quem implementa uma spec nova

- [ ] Módulo `tst_<Assunto>_ContractTests.bas` com um `Public Sub Run...` sem argumentos obrigatórios, que levanta erro quando alguma asserção falha (padrão da skill `code-spec-validator`).
- [ ] Testes de integração usando uma base sintética gerada por `tests/fixtures/gen_*.py`.
- [ ] **Uma linha nova em `RegistroDeTestes`** (`src/vba/shared/tests/tst_RunAll.bas`), no formato `"HOST|Macro|spec-NNN|Descrição"`, e uma linha na tabela do passo 5 deste guia.
- [ ] Linha `Instalação:` no cabeçalho de todo `.vb`.
