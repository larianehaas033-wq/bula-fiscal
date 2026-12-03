"""Planilha da Bula Fiscal (Resumo, Correções, Conferir, Bula completa, NCM x fornecedor, Mudanças)."""
from __future__ import annotations

import pandas as pd
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

AR = "Arial"
NAVY, GOLD, GOLDS, ZEB, LINE = "1A1F36", "B8913A", "F5ECD6", "F7F8FB", "D9DCE6"
MOEDA = '"R$" #,##0.00;[Red]-"R$" #,##0.00;"-"'
COR = {"pago a mais": ("E3F1E9", "1F6B43"), "pago a mais (DAS)": ("E3F1E9", "1F6B43"), "pago a menos": ("FBE3E1", "A3332B"),
       "pago a menos (DAS)": ("FBE3E1", "A3332B"), "pago a menos (estimado)": ("FBE3E1", "A3332B"),
       "apuração a maior": ("FDF1DC", "8A5A12"), "apuração a menor": ("FDF1DC", "8A5A12"), "só o código": ("ECEEF3", "4B5270")}
SIT = {"OK": ("E3F1E9", "1F6B43"), "Corrigir": ("FBE3E1", "A3332B"), "Conferir": ("FDF1DC", "8A5A12")}
REGIMES = {"simples": "Simples Nacional", "presumido": "Lucro Presumido (PIS 0,65% e Cofins 3%)", "real": "Lucro Real (PIS 1,65% e Cofins 7,6%)"}


def fill(c):
    return PatternFill("solid", fgColor=c)


BD = Border(*(Side(style="thin", color=LINE),) * 4)


def _topo(ws, n, tit, sub):
    for r, (txt, f) in enumerate([(tit, Font(name=AR, size=15, bold=True, color="FFFFFF")),
                                  (sub, Font(name=AR, size=10, italic=True, color=GOLD))], 1):
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=n)
        ws.cell(r, 1, txt).font = f
        for cc in range(1, n + 1):
            ws.cell(r, cc).fill = fill(NAVY)
        ws.cell(r, 1).alignment = Alignment(vertical="center", indent=1)
    ws.row_dimensions[1].height = 30
    ws.row_dimensions[2].height = 20


def _cab(ws, r, heads, widths):
    for i, (h, w) in enumerate(zip(heads, widths), 1):
        c = ws.cell(r, i, h)
        c.font = Font(name=AR, bold=True, color="FFFFFF", size=10)
        c.fill = fill(NAVY)
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        c.border = Border(bottom=Side(style="medium", color=GOLD))
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[r].height = 32


def _linha(ws, r, vals, zebra, moeda=(), wrap=True):
    for i, x in enumerate(vals, 1):
        c = ws.cell(r, i, x)
        c.font = Font(name=AR, size=10)
        c.border = BD
        c.alignment = Alignment(wrap_text=wrap, vertical="top")
        if zebra:
            c.fill = fill(ZEB)
        if i in moeda:
            c.number_format = MOEDA


def gerar_excel(res: dict, saida, mudancas: pd.DataFrame | None = None) -> None:
    L, C, B, N, rs = res["L"], res["C"], res["B"], res["N"], res["resumo"]
    simples = rs["regime"] == "simples"
    periodo = ", ".join(pd.to_datetime(m + "-01").strftime("%m/%Y") for m in rs["meses"])
    sub = f"{rs['farmacia']} · {periodo} · {rs['produtos']} produtos vendidos · {REGIMES[rs['regime']]} · HGL Gestão Empresarial"
    wb = openpyxl.Workbook()

    # Correções
    ws = wb.active
    ws.title = "Correções"
    H = ["Prioridade", "Código", "Código de barras", "Produto", "NCM", "O que corrigir", "Como está", "Como deve ficar", "Por quê",
         "Base legal", "Vendas no período", "Nº de vendas", "Impacto no período", "Efeito"]
    W = [10, 11, 15, 34, 11, 20, 20, 24, 50, 32, 14, 9, 14, 18]
    _topo(ws, len(H), "Bula Fiscal · Correções do cadastro", sub)
    _cab(ws, 4, H, W)
    if len(L):
        L = L.sort_values(["prio", "imp", "val"], ascending=[True, False, False])
    pr = {1: "Alta", 2: "Média", 3: "Baixa"}
    for i, x in enumerate(L.itertuples(), 5):
        _linha(ws, i, [pr[x.prio], x.cod, x.ean, x.desc, x.ncm, x.campo, x.atual, x.certo, x.porque, x.lei, x.val, x.nv, x.imp or None,
                       x.efeito], i % 2 == 0, moeda=(11, 13))
        ws.cell(i, 8).font = Font(name=AR, size=10, bold=True, color=NAVY)
        ws.cell(i, 8).fill = fill(GOLDS)
        if x.efeito in COR:
            bg, fg = COR[x.efeito]
            ws.cell(i, 14).fill = fill(bg)
            ws.cell(i, 14).font = Font(name=AR, size=10, bold=True, color=fg)
        ws.cell(i, 1).font = Font(name=AR, size=10, bold=True, color={1: "A3332B", 2: "8A5A12", 3: "4B5270"}[x.prio])
    ws.freeze_panes = "E5"
    if len(L):
        ws.auto_filter.ref = f"A4:{get_column_letter(len(H))}{4 + len(L)}"

    # Conferir
    wc = wb.create_sheet("Conferir")
    H2 = ["Código", "Código de barras", "Produto", "NCM", "Assunto", "Como está", "Sugestão", "Por que conferir", "Vendas no período", "Nº de vendas"]
    W2 = [11, 15, 34, 11, 18, 34, 20, 60, 14, 9]
    _topo(wc, len(H2), "Bula Fiscal · Pontos para conferir", sub)
    _cab(wc, 4, H2, W2)
    if len(C):
        C = C.sort_values("val", ascending=False)
    for i, x in enumerate(C.itertuples(), 5):
        _linha(wc, i, [x.cod, x.ean, x.desc, x.ncm, x.campo, x.atual, x.sug, x.motivo, x.val, x.nv], i % 2 == 0, moeda=(9,))
    wc.freeze_panes = "D5"
    if len(C):
        wc.auto_filter.ref = f"A4:{get_column_letter(len(H2))}{4 + len(C)}"

    # Bula completa
    wbk = wb.create_sheet("Bula completa")
    H3 = ["Código", "Código de barras", "Produto", "NCM", "CEST", "Fonte da regra", "ICMS CST/CSOSN", "ICMS alíquota",
          "PIS/Cofins CST", "Natureza da receita", "IBS/CBS CST", "cClassTrib", "Redução IBS/CBS", "Situação", "Vendas no período", "Nº de vendas"]
    W3 = [11, 15, 34, 11, 10, 22, 10, 10, 10, 11, 10, 11, 11, 11, 14, 9]
    _topo(wbk, len(H3), "Bula Fiscal · Gabarito por produto", sub + " · como cada produto deve estar cadastrado")
    _cab(wbk, 4, H3, W3)
    B = B.sort_values("val", ascending=False)
    for i, x in enumerate(B.itertuples(), 5):
        aliq = "" if simples else (x.icms_aliq / 100 if x.icms_aliq not in ("", None) else "")
        _linha(wbk, i, [x.cod, x.ean, x.desc, x.ncm, x.cest, x.fonte, x.icms_cst, aliq, x.pc, x.nat, x.cst_ibs, x.cc,
                        (x.red / 100 if x.red not in ("", None) else ""), x.situacao, x.val, x.nv], i % 2 == 0, moeda=(15,), wrap=False)
        wbk.cell(i, 8).number_format = "0%"
        wbk.cell(i, 13).number_format = "0%"
        bg, fg = SIT[x.situacao]
        wbk.cell(i, 14).fill = fill(bg)
        wbk.cell(i, 14).font = Font(name=AR, size=10, bold=True, color=fg)
    wbk.freeze_panes = "D5"
    wbk.auto_filter.ref = f"A4:{get_column_letter(len(H3))}{4 + len(B)}"

    # NCM x fornecedor
    wn = wb.create_sheet("NCM x fornecedor")
    H4 = ["Código", "Código de barras", "Produto", "NCM na venda (farmácia)", "NCM na compra (fornecedor)", "PIS/Cofins CST na venda",
          "PIS/Cofins CST do fornecedor", "Vendas no período", "Efeito"]
    W4 = [11, 15, 34, 14, 16, 12, 14, 14, 60]
    _topo(wn, len(H4), "Bula Fiscal · NCM da farmácia x NCM do fornecedor", sub + " · produtos casados pelo código de barras")
    _cab(wn, 4, H4, W4)
    for i, x in enumerate(N.itertuples(), 5):
        _linha(wn, i, [x.cod, x.ean, x.desc, x.ncm_venda, x.ncm_compra, x.pc_venda, x.pc_forn, x.val, x.efeito], i % 2 == 0, moeda=(8,))
    wn.freeze_panes = "D5"

    # Mudanças em relação ao mês anterior
    if mudancas is not None and len(mudancas):
        wm = wb.create_sheet("Mudanças")
        H5 = ["Código", "Produto", "O que mudou", "Antes", "Agora"]
        _topo(wm, len(H5), "Bula Fiscal · Mudanças em relação à análise anterior", sub)
        _cab(wm, 4, H5, [11, 40, 30, 30, 30])
        for i, x in enumerate(mudancas.itertuples(), 5):
            _linha(wm, i, [x.cod, x.desc, x.tipo, x.antes, x.agora], i % 2 == 0)
        wm.freeze_panes = "C5"

    # Resumo
    r = wb.create_sheet("Resumo", 0)
    _topo(r, 4, "Bula Fiscal · Resumo", sub)
    for col, w in zip("ABCD", (48, 20, 4, 70)):
        r.column_dimensions[col].width = w
    nB, nL = len(B), max(len(L), 1)
    LC, BC = "'Correções'", "'Bula completa'"
    rows = [
        ("Produtos vendidos no período", f"=COUNTA({BC}!A5:A{4 + nB})", "0", "Cada código de produto que saiu em pelo menos uma nota."),
        ("Vendas analisadas", rs["vendas"], MOEDA, f"{rs['notas']} notas de venda, {rs['itens']} itens."),
        ("Produtos com algo a corrigir", f'=COUNTIF({BC}!N5:N{4 + nB},"Corrigir")', "0", "Aba Correções: o que está errado e como deve ficar."),
        ("Produtos para conferir", f'=COUNTIF({BC}!N5:N{4 + nB},"Conferir")', "0", "Dependem da descrição do produto ou de documento. Aba Conferir."),
        ("Produtos OK", f'=COUNTIF({BC}!N5:N{4 + nB},"OK")', "0", ""),
        ("Correções de prioridade alta", f'=COUNTIF({LC}!A5:A{4 + nL},"Alta")', "0", "Mudam o valor do imposto: corrigir primeiro."),
    ]
    if simples:
        rows += [
            ("Receita monofásica (sai da base de PIS/Cofins do DAS)", rs["receita_monofasica"], MOEDA,
             "Vendas de produtos que devem sair com CST 04 e ser segregados no PGDAS-D."),
            ("Produtos sem cClassTrib nas notas", rs["sem_cclasstrib"], "0",
             "O Simples passa a informar IBS/CBS nas notas em 2027. O código certo de cada produto está na aba Bula completa."),
        ]
    else:
        rows += [
            ("Imposto pago a mais no período", f'=SUMIFS({LC}!M5:M{4 + nL},{LC}!N5:N{4 + nL},"pago a mais*")', MOEDA,
             "PIS e Cofins de monofásico ou alíquota zero saindo com CST 01 e ICMS acima da alíquota correta. Pode ser recuperado."),
            ("Imposto pago a menos no período (risco)", f'=SUMIFS({LC}!M5:M{4 + nL},{LC}!N5:N{4 + nL},"pago a menos*")', MOEDA,
             "ICMS e PIS/Cofins abaixo do devido. Risco de autuação."),
        ]
    rows += [("Produtos com NCM diferente do fornecedor", rs["ncm_divergente"], "0",
              f"{rs['ncm_divergente_pis']} podem mudar o PIS/Cofins se o NCM do fornecedor estiver certo (conferir). Aba NCM x fornecedor (só aparece com as notas de compra na pasta).")]
    for i, (k, f, nf, obs) in enumerate(rows, 4):
        a = r.cell(i, 1, k)
        a.font = Font(name=AR, bold=True, size=11, color="5D6480")
        a.fill = fill(ZEB)
        a.border = BD
        b = r.cell(i, 2, f)
        b.font = Font(name=AR, bold=True, size=12, color=NAVY)
        b.number_format = nf
        b.border = BD
        b.alignment = Alignment(horizontal="right")
        o = r.cell(i, 4, obs)
        o.font = Font(name=AR, size=10, color="5D6480")
        o.alignment = Alignment(wrap_text=True, vertical="top")
        r.row_dimensions[i].height = 30
    tab = res["base"]["tab"]
    n = 4 + len(rows) + 1
    notas = [
        ("Como usar", "Comece pela aba Correções, prioridade Alta. A coluna \"Como deve ficar\" é o que o cadastro do produto precisa ter no "
                      "sistema da farmácia. A aba Bula completa é o gabarito de todos os produtos vendidos."),
        ("Responsabilidade", "Recomendação técnica com a base legal indicada em cada linha. A alteração no sistema é feita e conferida pela "
                             "farmácia ou pelo fornecedor do sistema."),
        ("Fontes", f"Notas fiscais e SPED da farmácia; tabela CMED/Anvisa; tabelas oficiais da Calculadora de Tributos da Receita Federal, base "
                   f"{tab['versao']} de {tab['dataVersao'][8:10]}/{tab['dataVersao'][5:7]}/{tab['dataVersao'][:4]}; legislação federal e de SC."),
        ("Regime considerado", REGIMES[rs["regime"]] + ("" if not simples else ": só o monofásico sai da base de PIS/Cofins do DAS; alíquota zero não se aplica.")),
    ]
    for j, (k, t) in enumerate(notas, n):
        r.cell(j, 1, k).font = Font(name=AR, bold=True, size=10, color=NAVY)
        r.cell(j, 1).alignment = Alignment(vertical="top")
        r.merge_cells(start_row=j, start_column=2, end_row=j, end_column=4)
        c = r.cell(j, 2, t)
        c.font = Font(name=AR, size=10, color="5D6480")
        c.alignment = Alignment(wrap_text=True, vertical="top")
        r.row_dimensions[j].height = 42
    for ws_ in wb.worksheets:
        ws_.sheet_view.showGridLines = False
        ws_.page_setup.orientation = "landscape"
        ws_.page_setup.fitToWidth = 1
        ws_.page_setup.fitToHeight = 0
        ws_.sheet_properties.pageSetUpPr.fitToPage = True
    wb.save(saida)
