"""Gera as bases SINTETICAS de impostos de 2026 usadas na paridade do motor de 2026 (spec-015, Criterio 14):
  tests/fixtures/mock_Cerulean_DB_Impostos_2026.xlsx           (Impostos_Federais com as colunas calc_*)
  tests/fixtures/mock_Cerulean_DB_Impostos_2026_sem_calc.xlsx  (mesmos dados, sem as colunas calc_*)
Uso: python3 tests/fixtures/gen_mock_impostos_2026.py   (os .xlsx sao ignorados pelo git; este script os recria)

NAO ALTERE OS DADOS: tests/fixtures/paridade_2026.csv foi congelado com estas bases. Mudar uma aliquota aqui
faz o teste de paridade (tst_Pricing2026_ParityTests) acusar diferenca. Para uma base nova, crie outro arquivo.
As excecoes (calc_*) tambem estao escritas em FlagsDoSku, no tst_Pricing2026_ParityTests.bas: as duas listas
tem de ser iguais (o cenario B confere).

Nada aqui vem de dados reais. 50 SKUs (26001 a 26049 e 26950) com casos de borda:
  - IPI 0 / 3,25% / 5% / 6,5% / 9,75%; ST > 0 junto com IPI > 0 (divisor legado do clsProduto);
  - ICMS em fracao (0,12) e em pontos percentuais (7, 18); ICMS zero;
  - PIS/COFINS em pontos percentuais, em fracao, em branco (padrao 9,25%), zero e so o PIS;
  - numeros como texto ("0,05", "0.065", "1,65") nas 8 primeiras linhas: com IMEX=1 a coluna vira texto;
  - codigo como texto ("26003") na aba de produto;
  - calc_* "Nao" (com til), "nao", "NAO" (maiusculas, com til), "Nao" sem til (vale como Sim), em branco;
  - SKU so na aba de produto (26048), so na aba de UF (26049) e em nenhuma (26950, so na CfPcfic do teste);
  - linhas de outra UF (RJ) antes das de MG, UF com espacos (" MG ") e SKU repetido na UF (vale a 1a linha).
"""
import sys, zipfile, os
from xml.sax.saxutils import escape

pasta = sys.argv[1] if len(sys.argv) > 1 else os.path.dirname(os.path.abspath(__file__))
os.makedirs(pasta, exist_ok=True)

NAO = 'Não'            # Nao (com til)
NAO_MIN = 'não'        # nao (minusculas)
NAO_MAI = 'NÃO'        # NAO (maiusculas, com til)

SKUS = list(range(1, 50))   # k = 1..49 -> codigo 26000 + k; o 26950 (k = 50) nao entra em nenhuma aba


def codigo(k):
    return 26950 if k == 50 else 26000 + k


def ipi(k):
    return [0, 0.0325, 0.05, 0.065, 0.0975][k % 5]


def ipi_celula(k):
    if k == 2:
        return '0,05'       # texto com virgula
    if k == 3:
        return '0.065'      # texto com ponto
    return ipi(k)


def pis_cofins(k):
    if k == 7:
        return ('1,65', '7,6')          # texto com virgula
    if k == 17:
        return (0, 0)
    if k == 19:
        return (1.65, None)             # so o PIS
    if k % 10 == 0:
        return (None, None)             # padrao legado (9,25%)
    if k % 6 == 0:
        return (0.0165, 0.076)          # fracao
    return (1.65, 7.6)                  # pontos percentuais


def flags(k):
    """calc_icms, calc_pis_cofins, calc_ipi, calc_st (iguais a FlagsDoSku do .bas)."""
    f = ['Sim', 'Sim', 'Sim', 'Sim']
    if k in (4, 13, 24, 39):
        f[2] = NAO
    elif k in (8, 16, 36):
        f[3] = NAO
    elif k in (12, 30):
        f[0] = NAO_MIN
    elif k in (14, 33):
        f[1] = NAO_MAI
    elif k == 9:
        f[2] = 'Nao'                    # sem til: nao desliga
    elif k in (20, 44):
        f = [None, None, None, None]    # celulas em branco
    elif k == 27:
        f = [NAO, NAO, NAO, NAO]
    return f


ICMS_MG = {11: 0.04, 22: 7, 31: 0.07, 35: 18, 41: 0}
ST_MG = {2: 0.1, 4: 0.35, 8: 0.2, 9: 0.15, 16: 0.42, 18: 0.1, 21: 0.25, 24: 0.3, 27: 0.12,
         33: 0.05, 36: 0.6, 40: 0.18, 45: 0.08}
ICMS_SP = {5: 0.12, 15: 4, 26: 0.07}
ST_SP = {3: 0.22, 9: 0.1, 25: 0.4, 37: 0.15}

COLS_CALC = ['calc_icms', 'calc_pis_cofins', 'calc_ipi', 'calc_st']


def federais(com_calc):
    cab = ['sku_codigo_produto', 'aliquota_pis', 'aliquota_cofins', 'aliquota_ipi'] + (COLS_CALC if com_calc else [])
    linhas = [cab]
    for k in SKUS:
        if k == 49:
            continue                    # so na aba de UF
        cod = '26003' if k == 3 else codigo(k)
        pis, cofins = pis_cofins(k)
        linha = [cod, pis, cofins, ipi_celula(k)]
        if com_calc:
            linha += flags(k)
        linhas.append(linha)
    return linhas


def matriz():
    linhas = [['uf_destino', 'sku_codigo_produto', 'aliquota_icms', 'aliquota_st', 'Grupo', '% Imposto', 'Descrição']]
    for k in range(1, 6):               # outra UF antes: se o filtro falhar, o ICMS de 50% aparece
        linhas.append(['RJ', codigo(k), 0.5, 0.5, None, None, f'SINTETICO {codigo(k)}'])
    for k in SKUS:
        if k == 48:
            continue                    # so na aba de produto
        uf = ' MG ' if k == 10 else 'MG'
        linhas.append([uf, codigo(k), ICMS_MG.get(k, 0.12), ST_MG.get(k, 0), None, None, f'SINTETICO {codigo(k)}'])
    linhas.append(['MG', codigo(6), 0.99, 0.99, None, None, 'REPETIDO (vale a 1a linha)'])
    for k in SKUS:
        if k == 48:
            continue
        linhas.append(['SP', codigo(k), ICMS_SP.get(k, 0.18), ST_SP.get(k, 0), None, None, f'SINTETICO {codigo(k)}'])
    return linhas


def col(n):
    s = ''
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def gravar(destino, sheets):
    sst, sidx = [], {}

    def s(v):
        if v not in sidx:
            sidx[v] = len(sst)
            sst.append(v)
        return sidx[v]

    def cell(ref, v):
        if v is None:
            return ''
        if isinstance(v, bool):
            return f'<c r="{ref}" t="b"><v>{int(v)}</v></c>'
        if isinstance(v, (int, float)):
            return f'<c r="{ref}"><v>{repr(float(v)) if not float(v).is_integer() else int(v)}</v></c>'
        return f'<c r="{ref}" t="s"><v>{s(str(v))}</v></c>'

    sheet_xml = []
    for name, rows in sheets:
        xr = []
        for ri, vals in enumerate(rows, start=1):
            xr.append(f'<row r="{ri}">' + ''.join(cell(f'{col(ci)}{ri}', v) for ci, v in enumerate(vals, start=1)) + '</row>')
        ncols = max(len(r) for r in rows)
        sheet_xml.append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                         '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                         f'<dimension ref="A1:{col(ncols)}{len(rows)}"/><sheetData>' + ''.join(xr) + '</sheetData></worksheet>')

    n = len(sheets)
    ct = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
          '<Default Extension="xml" ContentType="application/xml"/>'
          '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
          + ''.join(f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' for i in range(1, n + 1)) +
          '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
          '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>')
    wb = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
          'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'
          + ''.join(f'<sheet name="{escape(nm)}" sheetId="{i}" r:id="rId{i}"/>' for i, (nm, _) in enumerate(sheets, start=1)) + '</sheets></workbook>')
    rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            + ''.join(f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i}.xml"/>' for i in range(1, n + 1))
            + f'<Relationship Id="rId{n+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
            + f'<Relationship Id="rId{n+2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>')
    styles = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
              '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill>'
              '<fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
              '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
              '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs></styleSheet>')
    sst_xml = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
               f'count="{len(sst)}" uniqueCount="{len(sst)}">' + ''.join(f'<si><t xml:space="preserve">{escape(t)}</t></si>' for t in sst) + '</sst>')
    root_rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                 '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')

    with zipfile.ZipFile(destino, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('[Content_Types].xml', ct)
        z.writestr('_rels/.rels', root_rels)
        z.writestr('xl/workbook.xml', wb)
        z.writestr('xl/_rels/workbook.xml.rels', rels)
        z.writestr('xl/styles.xml', styles)
        z.writestr('xl/sharedStrings.xml', sst_xml)
        for i, x in enumerate(sheet_xml, start=1):
            z.writestr(f'xl/worksheets/sheet{i}.xml', x)
    print('ok', destino, [nm for nm, _ in sheets])


gravar(os.path.join(pasta, 'mock_Cerulean_DB_Impostos_2026.xlsx'),
       [('Impostos_Federais', federais(True)), ('Matriz_ICMS_ST', matriz())])
gravar(os.path.join(pasta, 'mock_Cerulean_DB_Impostos_2026_sem_calc.xlsx'),
       [('Impostos_Federais', federais(False)), ('Matriz_ICMS_ST', matriz())])
