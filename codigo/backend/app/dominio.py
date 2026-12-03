"""Arquivo de importação de produtos para o Domínio Escrita Fiscal (leiaute "Domínio Sistemas com Separador").

Registros 0000 (CNPJ), 0100 (cadastro do produto, 91 campos) e 0115 (nova vigência de impostos, 92 campos).
Leiaute validado na importação real da Farmácia Salto Grande em 03/12/2026:
  - Utilitários > Importação > Importação Padrão; o campo é de PASTA (o arquivo fica sozinho nela);
  - Cadastros: "Sobrescrever registros existentes";
  - o 0100 regrava o cadastro inteiro: nunca mandar em branco um campo que a farmácia usa (código de barras, CEST);
  - sempre uma vigência nova no mês, com a regra de cada produto (nunca uma regra única para todos).
Por enquanto só para Lucro Presumido e Lucro Real (no Simples o Domínio usa CSOSN e outro bloco de PIS/Cofins).
"""
from __future__ import annotations

import pandas as pd

T0100 = ("|0100|COD|DESC||NCM||EAN||1|UN|N|O||||N|||||ICMS|ALIQ||M||N|||||||||N||||N||||N|||||||N||||||||||||||||||0||E1|E2|E3||||N|||N|N|||||||||||COD|")
T0115 = ("|0115|VIG|DESCVIG|C|N|N|70|01|01|||N|N|N|N|||||N|||PIS|NAT|||N||N|N|||N|||N|N|||||N|||ICMS|ICMS|1|ALIQ|N||||M||N|N"
         "|||||N||N|||||||||||N|||N|||N||N|N|N|CC|CC|N|N|||||")


def _campos(t: str) -> list[str]:
    return t.split("|")


def _limpa(s) -> str:
    return str(s or "").replace("|", " ").strip()


def gerar(B: pd.DataFrame, cnpj: str, competencia: str, contas=("54", "55", "55"), com_cest=True) -> tuple[str, list[str]]:
    """Devolve (conteúdo do arquivo em texto, avisos). competencia = 'AAAA-MM'."""
    ano, mes = competencia.split("-")
    vig = f"01/{mes}/{ano}"
    desc_vig = f"HGL BULA FISCAL {mes}/{ano}"
    linhas = [f"|0000|{cnpj}|"]
    avisos = []
    for x in B.itertuples():
        if not x.ncm or len(str(x.ncm)) != 8:
            avisos.append(f"{x.cod} {x.desc}: sem NCM válido, ficou fora do arquivo.")
            continue
        if x.pc in ("04", "06") and not x.nat:
            avisos.append(f"{x.cod} {x.desc}: CST {x.pc} sem natureza da receita, ficou fora do arquivo.")
            continue
        cst_icms = "0" + str(x.icms_cst).zfill(2)[-2:]
        aliq = "0,00" if cst_icms in ("040", "041", "060") else f"{float(x.icms_aliq or 0):.2f}".replace(".", ",")
        a = _campos(T0100)
        a[2], a[3], a[5] = _limpa(x.cod), _limpa(x.desc)[:120], x.ncm
        a[7] = x.ean if str(x.ean).isdigit() else ""
        a[10] = _limpa(x.un)[:6] or "UN"
        a[21], a[22] = cst_icms, aliq
        a[70], a[71], a[72] = contas
        a[89] = (x.cest if com_cest and str(x.cest).isdigit() else "")
        a[91] = _limpa(x.cod)
        v = _campos(T0115)
        v[2], v[3] = vig, desc_vig
        v[23], v[24] = x.pc, (x.nat or "")
        v[45] = v[46] = cst_icms
        v[48] = aliq
        v[85] = v[86] = x.cc or "000001"
        linhas += ["|".join(a), "|".join(v)]
    return "\r\n".join(linhas) + "\r\n", avisos
