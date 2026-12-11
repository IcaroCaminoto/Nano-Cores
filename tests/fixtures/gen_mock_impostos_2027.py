"""Gera as bases SINTETICAS de impostos de 2027 (spec-015, Input Contracts 01 a 04):
  tests/fixtures/mock_Cerulean_DB_Impostos_2027.xlsx                (principal)
  tests/fixtures/mock_Cerulean_DB_Impostos_2027_sobreposta.xlsx     (Criterio 9: duas vigencias cobrem 01/07/2027)
  tests/fixtures/mock_Cerulean_DB_Impostos_2027_sem_calc_cbs.xlsx   (Criterio 11: base sem a coluna calc_cbs)
Uso: python3 tests/fixtures/gen_mock_impostos_2027.py   (os .xlsx sao ignorados pelo git; este script os recria)

Nada aqui vem de dados reais. Datas gravadas como numero serial do Excel (a variante "sobreposta"
mistura texto aaaa-mm-dd na coluna, o que obriga o provedor a devolver tudo como texto).

Regimes_Vigencia: 1) 01/01/2027 a 31/03/2027, CBS 0,11; 2) a partir de 01/04/2027, CBS 0,113 (revisao trimestral
ficticia); 3) regime "OUTRO" com CBS 0,99 (tem de ser ignorada). IBS de referencia 0,0005 + 0,0005.
Aliquotas_IBS_UF: PR 0,0006 a partir de 01/01/2029. Aliquotas_IBS_Municipal a partir de 01/01/2029: Curitiba
(4106902) 0,0007, Londrina (4113700) 0,0009 e, em SP, Sao Paulo (3550308) 0,0010.

SKUs (UF PR salvo indicacao; ICMS 12%): 27001 base; 27002 reducao 0,6; 27003 reducao 1; 27004 calc_cbs Nao;
27005 IPI 5%; 27006 IPI 5% com calc_ipi Nao; 27007 ST 10%; 27008 ST 10% mas aliquota_st_rtc 7%; 27009 IPI 5% e
ST 10%; 27010 ICMS 19,5% (ICMS como texto "0,195"); 27011 sem aliquota_st (vazio = 0); 27090 so em
Impostos_Federais; 27091 so em Matriz_ICMS_ST. SP: 27001 com ICMS 18%.
Casos invalidos (cada um numa UF propria, para o Criterio 11 poder isolar a UF): RS 27901 reducao "abc";
SC 27902 reducao "1,5"; BA 27903 aliquota_icms vazia; GO 27904 aliquota_icms 0,5 (acima do teto);
MT 27905 IPI negativo.
As colunas de PIS e COFINS ficam preenchidas em todos os SKUs: o motor de 2027 nao pode usa-las.
"""
import sys, zipfile, os
from datetime import date
from xml.sax.saxutils import escape

pasta = sys.argv[1] if len(sys.argv) > 1 else os.path.dirname(os.path.abspath(__file__))
os.makedirs(pasta, exist_ok=True)

NAO = 'N\u00e3o'


def serial(ano, mes, dia):
    return (date(ano, mes, dia) - date(1899, 12, 30)).days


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


COLS_FED = ['sku_codigo_produto', 'aliquota_pis', 'aliquota_cofins', 'aliquota_ipi', 'reducao_ibs_cbs', 'cclass_trib',
            'calc_icms', 'calc_pis_cofins', 'calc_ipi', 'calc_st', 'calc_cbs', 'calc_ibs']
COLS_MAT = ['uf_destino', 'sku_codigo_produto', 'aliquota_icms', 'aliquota_st', 'aliquota_st_rtc', 'Grupo', '% Imposto', 'Descri\u00e7\u00e3o']


def fed(sku, ipi=0, red=0, cclass=None, **calc):
    c = {'icms': 'Sim', 'pc': 'Sim', 'ipi': 'Sim', 'st': 'Sim', 'cbs': 'Sim', 'ibs': 'Sim'}
    c.update(calc)
    return [sku, 1.65, 7.6, ipi, red, cclass, c['icms'], c['pc'], c['ipi'], c['st'], c['cbs'], c['ibs']]


def mat(uf, sku, icms=0.12, st=None, st_rtc=None):
    return [uf, sku, icms, st, st_rtc, None, None, 'SINTETICO %s' % sku]


def federais():
    # Os valores de texto ficam entre as 8 primeiras linhas: o provedor decide o tipo da coluna pelas primeiras
    # linhas e, se a minoria de texto vier depois, devolve Null (e o erro passaria despercebido).
    linhas = [COLS_FED,
              fed(27901, red='abc'), fed(27902, red='1,5'),
              fed(27001), fed(27002, red=0.6, cclass='200032'), fed(27003, red=1, cclass='200034'),
              fed(27004, cbs=NAO), fed(27005, ipi=0.05), fed(27006, ipi=0.05), fed(27007), fed(27008), fed(27009, ipi=0.05),
              fed(27010), fed(27011), fed(27090), fed(27903), fed(27904), fed(27905, ipi=-0.05)]
    for l in linhas:
        if l[0] == 27006:
            l[8] = NAO                      # calc_ipi = Nao
    return linhas


def matriz():
    return [COLS_MAT,
            mat('PR', 27010, icms='0,195'),
            mat('PR', 27001), mat('PR', 27002), mat('PR', 27003), mat('PR', 27004), mat('PR', 27005), mat('PR', 27006),
            mat('PR', 27007, st=0.10), mat('PR', 27008, st=0.10, st_rtc=0.07), mat('PR', 27009, st=0.10),
            mat('PR', 27011), mat('PR', 27091),
            mat('SP', 27001, icms=0.18),
            mat('RS', 27901), mat('SC', 27902), mat('BA', 27903, icms=None), mat('GO', 27904, icms=0.5), mat('MT', 27905)]


def regimes(sobreposta=False):
    linhas = [['regime', 'inicio_vigencia', 'fim_vigencia', 'aliquota_cbs', 'aliquota_ibs_uf', 'aliquota_ibs_mun'],
              ['RTC_2027', serial(2027, 1, 1), serial(2027, 3, 31), 0.11, 0.0005, 0.0005],
              ['RTC_2027', serial(2027, 4, 1), None, 0.113, 0.0005, 0.0005],
              ['OUTRO', serial(2027, 1, 1), None, 0.99, 0.99, 0.99]]
    if sobreposta:
        linhas.append(['RTC_2027', '2027-06-01', '2027-12-31', 0.12, 0.0005, 0.0005])   # cobre 01/07/2027 junto com a linha 2
    return linhas


def ibs_uf():
    return [['uf', 'inicio_vigencia', 'fim_vigencia', 'aliquota_ibs_uf'],
            ['PR', serial(2029, 1, 1), None, 0.0006]]


def ibs_mun():
    return [['cod_ibge', 'uf', 'municipio', 'inicio_vigencia', 'fim_vigencia', 'aliquota_ibs_mun'],
            ['4106902', 'PR', 'Curitiba', serial(2029, 1, 1), None, 0.0007],
            ['4113700', 'PR', 'Londrina', serial(2029, 1, 1), None, 0.0009],
            ['3550308', 'SP', 'Sao Paulo', serial(2029, 1, 1), None, 0.0010]]


def sem_calc_cbs(linhas):
    i = linhas[0].index('calc_cbs')
    return [[v for k, v in enumerate(l) if k != i] for l in linhas]


def abas(sobreposta=False, sem_cbs=False):
    f = federais()
    if sem_cbs:
        f = sem_calc_cbs(f)
    return [('Regimes_Vigencia', regimes(sobreposta)), ('Aliquotas_IBS_UF', ibs_uf()), ('Aliquotas_IBS_Municipal', ibs_mun()),
            ('Matriz_ICMS_ST', matriz()), ('Impostos_Federais', f)]


gravar(os.path.join(pasta, 'mock_Cerulean_DB_Impostos_2027.xlsx'), abas())
gravar(os.path.join(pasta, 'mock_Cerulean_DB_Impostos_2027_sobreposta.xlsx'), abas(sobreposta=True))
gravar(os.path.join(pasta, 'mock_Cerulean_DB_Impostos_2027_sem_calc_cbs.xlsx'), abas(sem_cbs=True))
