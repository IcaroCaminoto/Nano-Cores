#!/usr/bin/env python3
"""Gera a amostra HTML da tabela de preços (prova de conceito da spec-008).

Espelha os dados sintéticos e a estrutura HTML de mod_Poc_TabelaHtml.bas, para
pré-visualizar o CSS (tabela_precos.css) num navegador Chromium sem o Excel.

Uso:
    python3 gen_amostra_html.py <arquivo_saida.html> [--sem-longo]

Depois, para gerar o PDF com um navegador Chromium (Edge, Chrome, Brave):
    <navegador> --headless --disable-gpu --no-pdf-header-footer \
                --print-to-pdf=<saida.pdf> <arquivo_saida.html>
"""
import html
import sys
from pathlib import Path

AQUI = Path(__file__).resolve().parent
LIMITE_LONGO = 40  # acima disto o bloco ganha class="longo" (começa em página nova)


def grupos_sinteticos():
    """Mesma ordem e mesmos valores de Poc_DadosSinteticos (VBA)."""
    # (nome, ipi, st, ncm, [(tamanho, qtd, preco_base)], [variantes], modelo da descrição)
    defs = [
        ("DESINFETANTES", 0.05, 0.0, "38089419",
         [("500ML", 12, 25.00), ("2L", 6, 75.00), ("5L", 4, 90.00)],
         ["ROXO", "AZUL", "VERDE", "LAVANDA"], "DESINFETANTE GIOCA {t} {v}"),
        ("AMACIANTES", 0.0, 0.12, "38099190",
         [("500ML", 12, 28.40), ("2L", 6, 82.10), ("5L", 2, 96.50)],
         ["AZUL", "ROSA", "BRANCO"], "AMACIANTE GIOCA {t} {v}"),
        ("ÁGUA SANITÁRIA", 0.0, 0.0, "28289011",
         [("1L", 12, 22.80), ("2L", 6, 24.90), ("5L", 4, 41.30)],
         ["TRADICIONAL"], "ÁGUA SANITÁRIA GIOCA {t} {v}"),
        ("DETERGENTES", 0.0, 0.0, "34022000",
         [("500ML", 24, 38.90)],
         ["NEUTRO", "LIMÃO", "COCO", "MAÇÃ", "ERVA-DOCE"], "DETERGENTE LÍQUIDO GIOCA {t} {v}"),
        ("CERAS", 0.05, 0.0, "34053000",
         [("750ML", 12, 61.20), ("5L", 4, 118.00), ("20L", 1, 152.70)],
         ["VERMELHA", "AMARELA", "INCOLOR", "VERDE"], "CERA LÍQUIDA GIOCA {t} {v}"),
        ("LIMPADORES MULTIUSO", 0.0, 0.0, "34022000",
         [("500ML", 24, 45.60), ("1L", 12, 48.10)],
         ["ORIGINAL", "LAVANDA", "LIMÃO"], "LIMPADOR MULTIUSO GIOCA {t} {v}"),
        ("SACOS DE LIXO", 0.0, 0.0, "39232190",
         [("15L", 100, 18.50), ("30L", 100, 24.70), ("50L", 100, 31.90), ("100L", 100, 44.20), ("200L", 50, 52.80)],
         ["PRETO", "AZUL"], "SACO PARA LIXO GEOPAC {t} {v}"),
    ]
    grupos = []
    codigo = 40001
    for nome, ipi, st, ncm, tamanhos, variantes, modelo in defs:
        itens = []
        for t, qtd, base in tamanhos:
            for v in variantes:
                itens.append(_item(codigo, modelo.format(t=t, v=v), qtd, base, ipi, st, ncm))
                codigo += 1
        grupos.append((nome, itens))

    # Grupo longo: 30 medidas x 4 linhas comerciais = 120 itens
    itens = []
    linhas = ["GIOCA", "GEOPAC", "REVENDA", "INSTITUCIONAL"]
    for i in range(1, 31):
        largura = "30CM" if i <= 15 else "45CM"
        comprimento = f"{(i - 1) % 15 + 1}M" if (i - 1) % 15 + 1 != 8 else "7,5M"
        base = round(12.0 + i * 1.35, 2)
        for ln in linhas:
            itens.append(_item(codigo, f"PAPEL ALUMÍNIO {ln} {largura}X{comprimento}", 12, base, 0.05, 0.0, "76071990"))
            codigo += 1
    grupos.append(("PAPÉIS DE ALUMÍNIO", itens))

    # Descrições longas para testar quebra de texto
    itens = []
    for tam, base in [("50ML", 31.2), ("80ML", 33.9), ("150ML", 41.7), ("180ML", 44.0),
                      ("200ML", 46.3), ("300ML", 58.8), ("400ML", 71.5), ("500ML", 83.1)]:
        for cor in ["BRANCO", "TRANSPARENTE"]:
            itens.append(_item(codigo, f"COPO DESCARTÁVEL PP GEOPAC {tam} {cor} CAIXA COM 25 MANGAS DE 100 UNIDADES",
                               2500, base, 0.0, 0.0, "39241000"))
            codigo += 1
    grupos.append(("COPOS DESCARTÁVEIS", itens))

    itens = [
        _item(codigo, "PANO MULTIUSO GEOPAC ROLO 300 PANOS", 1, 64.90, 0.0, 0.0, "56031290"),
        _item(codigo + 1, "ESPONJA DUPLA FACE GIOCA PACOTE 4 UNIDADES", 40, 52.30, 0.0, 0.0, "39249000"),
        _item(codigo + 2, "LUVA LÁTEX GEOPAC TAMANHO M", 12, 39.60, 0.0, 0.0, "40151900"),
    ]
    grupos.append(("OUTROS", itens))
    return grupos


def _item(codigo, descricao, qtd, base, ipi, st, ncm):
    final = round(base * (1 + ipi + st), 2)
    unit = round(final / qtd, 2)
    return (str(codigo), descricao, qtd, base, ipi, st, final, unit, ncm)


def numero_br(v, casas=2):
    s = f"{abs(v):,.{casas}f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return ("-" if v < 0 else "") + s


def moeda(v):
    return "R$ " + numero_br(v)


def pct(v):
    return "—" if v == 0 else numero_br(v * 100) + "%"


def montar_html(css, marcar_longo=True):
    e = html.escape
    p = []
    p.append('<!DOCTYPE html><html lang="pt-BR"><head><meta charset="utf-8">')
    p.append("<title>PR - DEMAIS REGIÕES - CIF - 1002_28112026</title>")
    p.append("<style>\n" + css + "\n")
    p.append('@page { @bottom-left { content: "Preços com ICMS incluso · IPI e ICMS-ST por fora"; '
             'font-family: "Segoe UI", "Helvetica Neue", Arial, sans-serif; font-size: 7.5pt; color: #5b6b7c; } }\n')
    p.append("</style></head><body>")
    p.append('<header class="cabecalho">')
    p.append('<div class="titulo">Tabelas de Preços Gioca, Geopac e Revenda</div>')
    p.append('<div class="tabela-nome">DEMAIS REGIÕES</div>')
    p.append('<dl class="dados">')
    for dt, dd in [("Tabela", "nº 1002 · PR"), ("Publicação", "28/11/2026"),
                   ("Frete", "CIF"), ("Condição de pagamento", "30 dias")]:
        p.append(f"<div><dt>{e(dt)}</dt><dd>{e(dd)}</dd></div>")
    p.append("</dl></header><main>")
    for nome, itens in grupos_sinteticos():
        classe = "grupo longo" if marcar_longo and len(itens) > LIMITE_LONGO else "grupo"
        p.append(f'<section class="{classe}"><table>')
        p.append('<colgroup><col class="c-cod"><col class="c-desc"><col class="c-qtd"><col class="c-base">'
                 '<col class="c-ipi"><col class="c-st"><col class="c-final"><col class="c-unit"><col class="c-ncm"></colgroup>')
        p.append(f'<thead><tr><th class="rotulo-grupo" colspan="9">{e(nome)}</th></tr>')
        p.append('<tr class="colunas"><th class="txt">Código</th><th class="txt">Descrição</th><th class="ctr">Qtd. Padrão</th>'
                 '<th>Preço Base</th><th>% IPI</th><th>% ICMS ST</th><th>Preço Final</th>'
                 '<th>Preço Final Unitário</th><th class="ctr">NCM</th></tr></thead>')
        n = len(itens)
        longo = classe.endswith("longo")
        p.append('<tbody class="inicio">' if longo else "<tbody>")
        for i, (cod, desc, qtd, base, ipi, st, final, unit, ncm) in enumerate(itens, start=1):
            if longo and i == 4:
                p.append("</tbody><tbody>")
            if longo and i == n - 2:
                p.append('</tbody><tbody class="fim">')
            par = ' class="par"' if i % 2 == 0 else ""
            p.append(f'<tr{par}><td class="txt">{e(cod)}</td><td class="txt">{e(desc)}</td><td class="ctr">{qtd}</td>'
                     f'<td>{moeda(base)}</td><td{" class=vazio" if ipi == 0 else ""}>{pct(ipi)}</td>'
                     f'<td{" class=vazio" if st == 0 else ""}>{pct(st)}</td><td>{moeda(final)}</td>'
                     f'<td>{moeda(unit)}</td><td class="ctr">{e(ncm)}</td></tr>')
        p.append("</tbody></table></section>")
    p.append("</main></body></html>")
    return "\n".join(p)


if __name__ == "__main__":
    if len(sys.argv) < 2:
        sys.exit(__doc__)
    css = (AQUI / "tabela_precos.css").read_text(encoding="utf-8")
    Path(sys.argv[1]).write_text(montar_html(css, "--sem-longo" not in sys.argv), encoding="utf-8")
