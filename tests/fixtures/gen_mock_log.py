"""Gera tests/fixtures/mock_Cerulean_DB_Log.xlsx: base de log SINTETICA para testar a spec-013 (Step 5).
Uso: python3 tests/fixtures/gen_mock_log.py [destino.xlsx]   (o .xlsx e ignorado pelo git; este script o recria)
Nada aqui vem de dados reais. Esquema = Output Contract 02 da spec-013: aba Execucoes, 16 colunas, TODAS
gravadas como texto (inclusive error_code e duracao_ms), como faz Log_Registrar via ADO.
Casos: OK por macro, CANCELADO, ERRO 1301 do proprio Engine, ERRO tratado pela macro (faixa 1250-1299),
fallback VBA de DLL e chamada por DLL com versao_dll. O correlation_id da 1a linha e usado pelo teste de
reenvio sem duplicidade (tst_Engine_InfraContractTests: ID_FIXTURE_EXISTENTE e LINHAS_FIXTURE = 6)."""
import sys, zipfile, os
from xml.sax.saxutils import escape

out = sys.argv[1] if len(sys.argv) > 1 else os.path.join(os.path.dirname(os.path.abspath(__file__)), "mock_Cerulean_DB_Log.xlsx")
os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)

def col(n):
    s = ''
    while n: n, r = divmod(n - 1, 26); s = chr(65 + r) + s
    return s

HDR = ['correlation_id', 'momento', 'usuario', 'maquina', 'engine_versao', 'acao', 'contrato', 'versao_contrato',
       'alvo', 'modo', 'versao_dll', 'status', 'error_code', 'error_message', 'etapa', 'duracao_ms']

def linha(cid, momento, acao, contrato, alvo, modo, status, code='0', msg='', etapa='', dur='120', versao_dll=''):
    return [cid, momento, 'SINTETICO\\usuario.teste', 'PC-SINTETICO-01', '1.0.0', acao, contrato, '1.0',
            alvo, modo, versao_dll, status, code, msg, etapa, dur]

rows = [HDR,
        linha('00000000-0000-4000-8000-000000000001', '2026-11-26 14:32:07', 'BTN_NOVO_DEMONSTRATIVO',
              'precos.criar_demonstrativo', "'Nano_Cores_CoreEngine.xlsm'!Engine_NovoDemonstrativo", 'MACRO', 'OK',
              dur='1420'),
        linha('00000000-0000-4000-8000-000000000002', '2026-11-26 14:40:00', 'BTN_NOVO_ORCAMENTO',
              'precos.criar_orcamento', "'Nano_Cores_CoreEngine.xlsm'!Engine_NovoOrcamento", 'MACRO', 'CANCELADO',
              dur='3100'),
        linha('00000000-0000-4000-8000-000000000003', '2026-11-26 15:01:13', 'BTN_HERDAR',
              'precos.herdar_demonstrativo', "'Nano_Cores_CoreEngine.xlsm'!Engine_HerdarDemonstrativo", 'MACRO', 'ERRO',
              code='1301', msg='Resposta inválida: falta o campo Status.', etapa='resposta', dur='85'),
        linha('00000000-0000-4000-8000-000000000004', '2026-11-27 09:15:42', 'BTN_NOVO_DEMONSTRATIVO',
              'precos.criar_demonstrativo', "'Nano_Cores_CoreEngine.xlsm'!Engine_NovoDemonstrativo", 'MACRO', 'ERRO',
              code='1255', msg='Falha ao copiar o modelo para CURITIBA E REGIÃO – Ç', etapa='copiar', dur='640'),
        linha('00000000-0000-4000-8000-000000000005', '2026-11-27 10:02:00', 'BTN_FECHAMENTO_CUSTOS',
              'custos.fechamento', 'dll:CWS_CostEngine', 'VBA', 'OK', dur='2200'),
        linha('00000000-0000-4000-8000-000000000006', '2026-11-27 10:05:31', 'BTN_FECHAMENTO_CUSTOS',
              'custos.fechamento', 'dll:CWS_CostEngine', 'DLL', 'OK', dur='310', versao_dll='1.0.0')]

sheets = [('Execucoes', rows)]

sst, sidx = [], {}
def s(v):
    if v not in sidx: sidx[v] = len(sst); sst.append(v)
    return sidx[v]
def cell(ref, v):
    if v is None or v == '': return ''
    return f'<c r="{ref}" t="s"><v>{s(str(v))}</v></c>'   # tudo texto, como no contrato

sheet_xml = []
for name, rs in sheets:
    xr = []
    for ri, vals in enumerate(rs, start=1):
        xr.append(f'<row r="{ri}">' + ''.join(cell(f'{col(ci)}{ri}', v) for ci, v in enumerate(vals, start=1)) + '</row>')
    ncols = max(len(r) for r in rs)
    sheet_xml.append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f'<dimension ref="A1:{col(ncols)}{len(rs)}"/><sheetData>' + ''.join(xr) + '</sheetData></worksheet>')

ct = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      '<Default Extension="xml" ContentType="application/xml"/>'
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
      + ''.join(f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' for i in range(1, len(sheets) + 1)) +
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
      '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>')
wb = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'
      + ''.join(f'<sheet name="{escape(n)}" sheetId="{i}" r:id="rId{i}"/>' for i, (n, _) in enumerate(sheets, start=1)) + '</sheets></workbook>')
rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + ''.join(f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i}.xml"/>' for i in range(1, len(sheets) + 1))
        + f'<Relationship Id="rId{len(sheets)+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        + f'<Relationship Id="rId{len(sheets)+2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>')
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
    for i, x in enumerate(sheet_xml, start=1):
        z.writestr(f'xl/worksheets/sheet{i}.xml', x)
print('ok', out, [(n, len(r) - 1) for n, r in sheets])
