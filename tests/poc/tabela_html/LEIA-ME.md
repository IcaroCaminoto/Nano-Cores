# Provas de conceito: saída em PDF da tabela de preços (spec-008)

As duas provas comparam caminhos para gerar o PDF da tabela de preços. Nenhuma faz parte do produto: são descartáveis depois da decisão.

**Metas de tempo, que decidem a arquitetura:**
- 1 PDF em até 1,5 s;
- 100 PDFs, em lote pelo Engine, em até 60 s.

| Prova | Módulo | Resultado |
| :--- | :--- | :--- |
| 1. HTML + CSS convertido pelo Edge em modo headless | `mod_Poc_TabelaHtml.bas` | Funcionou no Windows, mas o PDF levou mais de 20 s. Descartada pela meta de tempo. |
| 2. PDF gerado direto pelo VBA, sem navegador nem impressora | `mod_Poc_TabelaPdf.bas` | **A testar no Windows.** Na réplica em Python feita no Mac, levou 5 ms por PDF. |

## Prova 2: PDF direto pelo VBA

O módulo escreve o arquivo PDF byte a byte:
- usa as fontes padrão do PDF (Helvetica e Helvetica-Bold, equivalentes à Arial);
- traz embutidas as larguras de cada letra, o que permite quebrar o texto e paginar de forma exata;
- não abre processo externo nem usa impressora;
- a geração é código puro (só texto e bytes), pronta para virar DLL.

### Como testar no Windows

1. Abra qualquer `.xlsm`, ou o mesmo usado na prova 1.
2. No editor VBA (Alt+F11), use Arquivo → Importar arquivo… e escolha `mod_Poc_TabelaPdf.bas`. Ele não depende do CSS nem do outro módulo.
3. Rode `Poc_PdfDireto_Unitario`. O PDF é gravado em `%TEMP%\NanoCoresPocPdf\` e abre sozinho. A mensagem mostra o tempo separado em dados, PDF em memória e gravação.
4. Rode `Poc_PdfDireto_Lote100`. São gravados 100 PDFs em `%TEMP%\NanoCoresPocPdf\Lote\`, e a mensagem mostra o tempo total e a média por PDF.

### O que conferir

- [ ] Tempo de 1 PDF (total) abaixo de 1,5 s.
- [ ] Lote de 100 PDFs abaixo de 60 s.
- [ ] O PDF abre sem aviso no leitor de PDF da empresa (Edge, Acrobat etc.).
- [ ] São 6 páginas, como na prova 1. Nenhum bloco é cortado entre páginas; o grupo `PAPÉIS DE ALUMÍNIO` repete o rótulo, com "(continuação)", e as colunas a cada página; nenhum pedaço tem menos de 3 linhas.
- [ ] Os acentos, o travessão (—) nas alíquotas zeradas e o "Página X de Y" aparecem corretos.
- [ ] O visual está aceitável em comparação com o PDF da prova 1. As fontes padrão do PDF não incluem a Segoe UI.

### Se der errado, anote

O número e o texto do erro exibido e a linha em que o editor VBA parou, se ele parar.

## Prova 1: HTML + CSS → PDF pelo Edge (encerrada)

`mod_Poc_TabelaHtml.bas` monta o HTML com o visual de `tabela_precos.css` e chama o Edge em modo headless. No Windows, o HTML saiu em menos de 1 s, mas o PDF levou mais de 20 s, porque cada PDF abre um Edge novo. `gen_amostra_html.py` gera a mesma amostra no Mac para ajustar o CSS:

```bash
python3 gen_amostra_html.py /tmp/amostra.html
```
