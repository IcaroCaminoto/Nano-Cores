"""Gera tests/fixtures/mock_Cerulean_DB_TabelasPrecos.xlsx: catalogo SINTETICO de precificacoes salvas (spec-011).
Uso: python3 tests/fixtures/gen_mock_tabelas_precos.py [destino.xlsx]   (o .xlsx e ignorado pelo git; este script o recria)
Nada aqui vem de dados reais. Esquema = Output Contract 02 da spec-011: aba Precificacoes_Salvas, 21 colunas, TODAS
gravadas como texto (inclusive qtd_produtos, checksum e cotacao), como faz Catalogo_Inserir via ADO.
Registros: dois da mesma pasta .csv (REV1 com apostrofo no nome; REV2 de exportacao com cotacao e regime 2027).
O teste tst_PriceTable_CatalogTests usa PASTA_FIXTURE, CAMINHO_1 e LINHAS_FIXTURE = 2."""
import sys, zipfile, os
from xml.sax.saxutils import escape

out = sys.argv[1] if len(sys.argv) > 1 else os.path.join(os.path.dirname(os.path.abspath(__file__)), "mock_Cerulean_DB_TabelasPrecos.xlsx")
os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)

def col(n):
    s = ''
    while n: n, r = divmod(n - 1, 26); s = chr(65 + r) + s
    return s

HDR = ['id_precificacao', 'nome_tabela', 'numero_tabela', 'salvo_em', 'usuario',
       'demonstrativo', 'pasta_demonstrativo', 'pasta_csv', 'arquivo_csv', 'caminho_csv',
       'uf_destino', 'pacote_custos', 'qtd_produtos', 'checksum_preco_final_caixa', 'versao_layout',
       'uf_tabela', 'estado_tabela', 'revisao', 'tipo_frete', 'regime', 'cotacao_dolar']

PASTA_DEMO = 'C:\\SINTETICO\\1002 - TABELA TESTE'
PASTA_CSV = PASTA_DEMO + '\\.csv'

def linha(arquivo, nome, numero, salvo_em, demonstrativo, revisao, frete, qtd, checksum, versao='1',
          uf='PR', estado='Paran\u00e1', regime='', cotacao='', uf_destino='S\u00e3o Paulo'):
    return [arquivo[:-4], nome, numero, salvo_em, 'usuario.teste', demonstrativo, PASTA_DEMO, PASTA_CSV,
            arquivo, PASTA_CSV + '\\' + arquivo, uf_destino, 'Custo_MM_90D_20261120_0930', qtd, checksum,
            versao, uf, estado, revisao, frete, regime, cotacao]

rows = [HDR,
        linha("TABELA D'AGUA_1002_2026-11-25_143207.csv", "TABELA D'AGUA", '1002', '2026-11-25 14:32:07',
              "1002 - PR - TABELA D'AGUA - REV1.xlsm", 'REV1', 'CIF', '2', '225.5'),
        linha('EXPORTACAO TESTE_28001_2026-11-26_090000.csv', 'EXPORTACAO TESTE', '28001', '2026-11-26 09:00:00',
              '28001 - EX - EXPORTACAO TESTE - REV2.xlsm', 'REV2', 'FOB', '1', '1443.1', versao='2',
              uf='EX', estado='Exporta\u00e7\u00f5es', regime='RTC_2027', cotacao='5.15', uf_destino='')]

sst, sidx = [], {}
def s(v):
    if v not in sidx: sidx[v] = len(sst); sst.append(v)
    return sidx[v]
def cell(ref, v):
    if v is None or v == '': return ''
    return f'<c r="{ref}" t="s"><v>{s(str(v))}</v></c>'     # tudo texto, como o ADO grava

xr = []
for ri, vals in enumerate(rows, start=1):
    xr.append(f'<row r="{ri}">' + ''.join(cell(f'{col(ci)}{ri}', v) for ci, v in enumerate(vals, start=1)) + '</row>')
sheet_xml = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
             '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
             f'<dimension ref="A1:{col(len(HDR))}{len(rows)}"/><sheetData>' + ''.join(xr) + '</sheetData></worksheet>')

ct = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      '<Default Extension="xml" ContentType="application/xml"/>'
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
      '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
      '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>')
wb = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'
      '<sheet name="Precificacoes_Salvas" sheetId="1" r:id="rId1"/></sheets></workbook>')
rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>')
styles = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
          '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill>'
          '<fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
          '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
          '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs></styleSheet>')
sst_xml = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
           f'count="{len(sst)}" uniqueCount="{len(sst)}">' + ''.join(f'<si><t xml:space="preserve">{escape(t)}</t></si>' for t in sst) + '</sst>')
root_rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
             '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')

with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as z:
    z.writestr('[Content_Types].xml', ct)
    z.writestr('_rels/.rels', root_rels)
    z.writestr('xl/workbook.xml', wb)
    z.writestr('xl/_rels/workbook.xml.rels', rels)
    z.writestr('xl/styles.xml', styles)
    z.writestr('xl/sharedStrings.xml', sst_xml)
    z.writestr('xl/worksheets/sheet1.xml', sheet_xml)
print('ok', out, f'{len(rows) - 1} registros')
