"""Motor da Bula Fiscal: compara cada produto vendido com o gabarito tributário.

Regimes:
  simples   Simples Nacional: PIS/Cofins só se separa no PGDAS quando é monofásico (CST 04); alíquota zero não
            vale para o Simples. ICMS pelo CSOSN (500 quando a mercadoria veio com ICMS-ST).
  presumido Lucro Presumido (PIS 0,65% e Cofins 3%) e
  real      Lucro Real (PIS 1,65% e Cofins 7,6%): CST e natureza da receita de PIS/Cofins, ICMS de SC.

Fontes: CMED/Anvisa (lista PIS/Cofins, ICMS 0%, Confaz 87, substância), tabelas da Calculadora de Tributos da
Receita Federal (NCM vigente, Anexos IV, VIII e XII, NCMs com redução de IBS/CBS; o Anexo XIV, revogado pela LC 227/2026, só serve de alerta) e legislação federal e de SC.
"""
from __future__ import annotations

import json
import re
import sqlite3
import unicodedata
from functools import lru_cache

import pandas as pd

from . import config

VENDA = re.compile(r"^[56](10[1-9]|11\d|40[1-5])$")
MONO_BASE = "Lei 10.147/2000, art. 1º, I (redação da Lei 12.839/2013)"
BASE_ICMS = "RICMS/SC-01, art. 26; Lei 10.297/96, art. 19"
POSSIVEL = {"200003", "200034", "200033", "200011", "200004", "200008", "200031", "200007"}
# Anexo XII (alíquota zero, art. 144, I) também lista estes NCMs, que estão no Anexo IV (60%): o produto decide
A4_A12 = {"90182010", "90189010", "90189099"}
ORTESE = re.compile(r"^9021(101|102|3)")          # 9021.10.10, 9021.10.20 e 9021.3: Anexo XII, itens 3 e 5
# 9619.00.00 pela descrição (o Trier abrevia: "ABS" = absorvente, "FR" = fralda)
MENSTRUAL = re.compile(r"ABSORV|^ABS\b|TAMPA?O|TAMPOES|COLETOR MENSTR|COPO MENSTR|CALCINHA ABSORV|\bINTIMUS\b|\bO\.?B\b")
NAO_MENSTRUAL = re.compile(r"SEIO|MAMA|GERIAT|INCONT|URINAR|MATURIT|ADULT|\bAD\b|TENA|PLENITUD|BIGFRAL|POS.?PARTO|LEVE ?INCONT")
FRALDA = re.compile(r"FRALDA|^FR\b|ROUPA INTIMA DESC|ROUPA INT DESC")
# Alíquotas de IBS e CBS (fonte: LC 214/2025, arts. 343 a 347; Resolução do Senado Federal nº 61/2026, DOU de 11/12/2026)
ALIQ_ANO = {2026: dict(cbs=0.9, ibs=0.1, base="LC 214/2025, arts. 343 e 346 (ano de teste)"),
            2027: dict(cbs=10.4, ibs=0.1, base="Resolução SF nº 61/2026 (referência da CBS 10,5%) menos 0,1 ponto; IBS 0,05% UF + 0,05% município "
                                               "(LC 214/2025, arts. 344 e 347)")}
A4_MISTO = re.compile(r"^(3004|3821|3824|3917|3926|4014|4015|8419|8421|8479|9402)")
ST_GRUPOS = {"ICMS10", "ICMS60", "ICMS70", "ICMSSN201", "ICMSSN202", "ICMSSN203", "ICMSSN500"}


def norm(s) -> str:
    s = unicodedata.normalize("NFKD", str(s or "")).encode("ascii", "ignore").decode().upper()
    return re.sub(r"\s+", " ", s).strip()


@lru_cache(maxsize=1)
def dados_base():
    db = sqlite3.connect(config.DADOS_DIR / "rtc.db")
    xiv = {norm(r[0]) for r in db.execute("select ANXO_TEXTO_ITEM from ANEXO where ANXO_NUMERO='XIV'")}
    ap = db.execute("""select n.NCMA_NCM_CD,c.CLTR_CD,c.CLTR_DESCRICAO from NCM_APLICAVEL n join CLASSIFICACAO_TRIBUTARIA c
                       on c.CLTR_ID=n.NCMA_CLTR_ID where c.CLTR_TIPO_ALIQUOTA='Padrão' and (n.NCMA_FIM_VIGENCIA is null or n.NCMA_FIM_VIGENCIA>'2026-12-01')""").fetchall()
    db.close()
    tab = json.loads((config.DADOS_DIR / "tabelas-rtc.json").read_text(encoding="utf-8"))
    cm = json.loads((config.DADOS_DIR / "cmed.json").read_text(encoding="utf-8"))["itens"]
    cmed = {e: dict(produto=v[0], subst=v[1], lista=v[2], confaz87=v[3], icms0=v[4]) for e, v in cm.items()}
    return dict(xiv=xiv, ap=ap, tab=tab, ncm_ok=set(re.findall(r"\d{8}", tab["ncm"])), anexo4=set(tab["anexo4"]),
                anexo8=set(tab["anexo8"]), cmed=cmed)


# --------------------------------------------------------------------------- regras de PIS/Cofins
SABAO = re.compile(r"SABONETE|SABAO|\bSAB\b|\bSAB\.")


def eh_sabao(desc: str) -> bool:
    """3401.11.90 Ex 01 (sabão de toucador em barra). Lenço umedecido fica no 3401.11.90 sem o Ex 01."""
    d = norm(desc)
    return bool(SABAO.search(d)) and not re.search(r"LIQ|LENCO|TOALH|INTIM|ESPUMA|GEL", d)


def monofasico(ncm: str, desc: str = "") -> tuple[bool, str]:
    """(é monofásico, natureza da receita). Lei 10.147/2000, art. 1º, I, a e b."""
    n = ncm
    if n.startswith("3001") or (n.startswith("3003") and n != "30039056") or (n.startswith("3004") and n != "30049046"):
        return True, "201"
    if n[:7] in ("3002101", "3002102", "3002103", "3002201", "3002202", "3006301", "3006302") or \
            n in ("30029020", "30029092", "30029099", "30051010", "30066000"):
        return True, "201"
    if n[:4] in ("3303", "3304", "3305", "3307") or n in ("34012010", "96032100"):
        return True, "202"
    if n == "34011190" and not eh_sabao(desc):
        return True, "202"
    return False, ""


# alíquota zero no regime normal: (prefixo do NCM, natureza da receita, fundamento)
ZERO_PC = [
    ("3306", "129", "Lei 10.925/2004, art. 1º (higiene bucal, posição 33.06; redação da Lei 12.839/2013)"),
    ("48181000", "130", "Lei 10.925/2004, art. 1º (papel higiênico 4818.10.00)"),
    ("90211", "302", "Lei 10.865/2004, art. 28 (artigos ortopédicos 9021.10)"),
    ("90213", "999", "Lei 10.865/2004, art. 28 (próteses 9021.3); natureza genérica 999 da tabela 4.3.13"),
    ("22011", "914", "Águas minerais naturais 2201.10.00 Ex 01 e Ex 02"),
    ("1901101", "110", "Lei 10.925/2004, art. 1º, XI (fórmulas infantis)"),
    ("1901109", "110", "Lei 10.925/2004, art. 1º, XI (fórmulas infantis)"),
    ("2202", "918", "Lei 13.097/2015, art. 28 (bebidas frias vendidas no varejo)"),
]


def regra_pis(ncm: str, desc: str, cm: dict | None, regime: str) -> dict:
    """CST certo de PIS/Cofins na venda, natureza da receita e fundamento."""
    if cm and cm["lista"] in ("Positiva", "Negativa"):
        r = dict(cst="04", nat="201", lei=f"{MONO_BASE}; lista {cm['lista']} da CMED",
                 txt=f"Medicamento da lista {cm['lista']} (monofásico): PIS e Cofins já pagos pelo fabricante.")
    elif cm and cm["lista"] == "Neutra":
        r = dict(cst="01", nat="", lei="Lista Neutra da CMED", txt="Medicamento da lista Neutra: PIS e Cofins normais na venda.")
    else:
        m, nat = monofasico(ncm, desc)
        if m:
            r = dict(cst="04", nat=nat, lei=MONO_BASE, txt="NCM da lista monofásica: PIS e Cofins já pagos pelo fabricante.")
        elif ncm == "34011190":
            r = dict(cst="06", nat="128", lei="Lei 10.925/2004, art. 1º (sabões de toucador 3401.11.90 Ex 01)",
                     txt="Sabão de toucador em barra (3401.11.90 Ex 01) não é monofásico: tem alíquota zero.")
        elif ncm.startswith("2207"):
            r = dict(cst="04", nat="199", lei="Lei 9.718/1998, art. 5º, § 1º, II", txt="Álcool vendido no varejo: alíquota zero.")
        else:
            z = next(((nat, lei) for p, nat, lei in ZERO_PC if ncm.startswith(p)), None)
            r = (dict(cst="06", nat=z[0], lei=z[1], txt="Produto com alíquota zero de PIS e Cofins.") if z else
                 dict(cst="01", nat="", lei="Leis 9.718/1998, 10.637/2002 e 10.833/2003", txt="Produto sem benefício de PIS e Cofins."))
    if regime == "simples":
        if r["cst"] == "04":
            return dict(r, nat="", txt="Monofásico: a receita sai da base de PIS e Cofins do DAS (segregação no PGDAS-D).",
                        lei=r["lei"] + "; LC 123/2006, art. 18, § 4º-A, I")
        motivo = ("No Simples Nacional a alíquota zero de PIS e Cofins não se aplica; a receita entra na base do DAS."
                  if r["cst"] == "06" else "Receita tributada normalmente no DAS.")
        return dict(cst="49", nat="", lei="LC 123/2006, art. 18; Solução de Consulta Cosit 58/2016" if r["cst"] == "06" else "LC 123/2006, art. 18",
                    txt=motivo)
    return r


# --------------------------------------------------------------------------- análise
def _moda(s):
    s = s[(s != "") & s.notna()]
    return s.mode().iat[0] if len(s) else ""


def analisar(d: pd.DataFrame, cnpj: str, regime: str, farm: str) -> dict:
    base = dados_base()
    REAL = regime == "real"
    SIMPLES = regime == "simples"
    ALQ_PC = 0.0925 if REAL else 0.0365

    v = d[(~d.cancelada.astype(bool)) & (d.emit == cnpj) & d.CFOP.astype(str).str.match(VENDA)].copy()
    if v.empty:
        raise ValueError("Nenhuma venda da farmácia encontrada nos arquivos (confira o CNPJ e a pasta).")
    v["vLiq"] = v.vProd - v.vDesc
    v["vIBSCBS"] = v.vCBS + v.vIBSUF + v.vIBSMun
    meses = sorted(v.dhEmi.str[:7].unique())
    compras = d[(~d.cancelada.astype(bool)) & (d.dest == cnpj) & (d.emit != cnpj)].copy()
    compras["ean"] = compras.cEAN.astype(str)
    compras_st = set(compras[(compras.icmsGrp.isin(ST_GRUPOS)) | (compras.vICMSST > 0)].ean) - {""}

    linhas, conferir, bula = [], [], []
    for cod, g in v.groupby("cProd"):
        desc = g.xProd.mode().iat[0]
        ean = _moda(g.cEAN)
        ncm = _moda(g.NCM)
        cest = _moda(g.CEST)
        un = _moda(g.uCom) or "UN"
        val = float(g.vLiq.sum())
        nv = len(g)
        c = base["cmed"].get(ean)
        fonte = "CMED/Anvisa (pelo código de barras)" if c else "Regras por NCM"
        info = dict(cod=cod, ean=ean, desc=desc, ncm=ncm, val=round(val, 2), nv=nv)

        def corr(campo, atual, certo, porque, lei, imp=0.0, efeito="", prio=2):
            linhas.append({**info, "campo": campo, "atual": atual, "certo": certo, "porque": porque, "lei": lei,
                           "imp": round(imp, 2), "efeito": efeito, "prio": prio})

        def conf(campo, atual, sugestao, motivo):
            conferir.append({**info, "campo": campo, "atual": atual, "sug": sugestao, "motivo": motivo})

        # 0. NCM
        if not re.fullmatch(r"\d{8}", ncm):
            corr("NCM", ncm or "vazio", "NCM de 8 dígitos", "Sem NCM válido não dá para aplicar nenhuma regra de imposto.",
                 "Ajuste SINIEF 07/2005", prio=1)
        elif ncm not in base["ncm_ok"]:
            f = base["tab"]["ncmExtintos"].get(ncm)
            corr("NCM", ncm, "NCM vigente do produto", ("NCM extinto em " + f if f else "NCM não existe na tabela NCM vigente") +
                 ". A nota pode ser rejeitada e o sistema não acha as reduções de IBS e CBS.",
                 "Tabela NCM vigente (TEC/NCM); Calculadora de Tributos da RFB", prio=1)

        # 1. PIS/Cofins
        cstp = _moda(g.CST_PIS)
        vpc = float((g.vPIS + g.vCOF).sum())
        if c and not ncm.startswith("300"):
            conf("NCM / PIS e Cofins", f"NCM {ncm}, CST {cstp}", "NCM de medicamento (3003/3004)",
                 f"O código de barras está na CMED como medicamento ({c['produto']}, lista {c['lista']}), mas o NCM do cadastro "
                 "não é de medicamento. Conferir o NCM: ele decide o monofásico e as reduções.")
            c = None
        rp = regra_pis(ncm, desc, c, regime)
        if c and c["lista"] == "Neutra" and monofasico(ncm, desc)[0]:
            # lista Neutra da CMED com NCM de monofásico: a lei vale pelo NCM, mas a CMED diz outra coisa; não corrige sozinho
            conf("PIS/Cofins", f"CST {cstp}", "CST 04 (se o NCM estiver certo)",
                 f"O NCM {ncm} é da lista monofásica (Lei 10.147/2000), mas a CMED classifica o produto na lista Neutra (tributado). "
                 "Conferir o NCM do fabricante: se for o mesmo, vale o monofásico.")
            rp = regra_pis(ncm, desc, None, regime)
        if ncm == "34011190" and "KIT" in norm(desc) and cstp in ("04", "49", "01", "06"):
            conf("PIS/Cofins", f"CST {cstp}", "04 (lenço/kit) ou alíquota zero (sabão em barra)",
                 "Kit classificado em 3401.11.90: se o item principal for sabonete em barra, é o Ex 01 (alíquota zero, fora do monofásico); "
                 "se não, é monofásico. Conferir pelo conteúdo do kit.")
            rp = dict(rp, cst=cstp)
        pc_ok = rp["cst"]
        if SIMPLES:
            if cstp != pc_ok:
                if pc_ok == "04":
                    corr("PIS/Cofins (CST)", f"CST {cstp}", "CST 04", rp["txt"] + " Sem o CST 04, a receita fica na base do DAS e a "
                         "farmácia paga PIS e Cofins de novo.", rp["lei"], 0, "pago a mais (DAS)", 1)
                elif cstp == "04" and ncm.startswith("3002"):
                    conf("PIS/Cofins", "CST 04", f"CST {pc_ok} ou 04",
                         "A Lei 10.147/2000 lista códigos antigos da posição 30.02 (3002.10, 3002.20 e 3002.90), que mudaram na NCM 2017 e "
                         "2022. Este NCM não está na lista literal, mas pode ser o mesmo produto renumerado. Conferir a correlação antes de mudar.")
                elif cstp == "04":
                    corr("PIS/Cofins (CST)", "CST 04", f"CST {pc_ok}", "O produto não é monofásico: a receita não pode sair da base "
                         "de PIS e Cofins do DAS. " + rp["txt"], rp["lei"], 0, "pago a menos (DAS)", 1)
                elif cstp in ("06", "07", "08", "09"):
                    # alíquota zero/isenção no Simples: a Receita entende que não reduz o DAS (SC Cosit 58/2016), mas há
                    # casos com lei própria (bebidas frias no varejo, Lei 13.097/2015, art. 28) e a classificação depende
                    # do produto: não aponta como erro, manda conferir
                    conf("PIS/Cofins", f"CST {cstp}", f"CST {pc_ok}",
                         "No Simples, a Receita entende que a alíquota zero de PIS e Cofins não reduz o DAS (Solução de Consulta Cosit "
                         "58/2016); só o monofásico sai da base. Há exceções com lei própria (ex.: bebidas frias no varejo). "
                         "Conferir o enquadramento do produto antes de mudar o CST.")
                else:
                    corr("PIS/Cofins (CST)", f"CST {cstp}", f"CST {pc_ok}", rp["txt"], rp["lei"], 0, "só o código", 3)
        elif cstp != pc_ok:
            if pc_ok in ("04", "06") and cstp == "01":
                corr("PIS/Cofins (CST)", "CST 01", f"CST {pc_ok} (natureza {rp['nat']})", rp["txt"] + " Saindo com CST 01, a farmácia paga de novo.",
                     rp["lei"], vpc, "pago a mais", 1)
            elif pc_ok == "01" and cstp in ("04", "06"):
                if c and c["lista"] == "Neutra":
                    corr("PIS/Cofins (CST)", f"CST {cstp}", "CST 01", rp["txt"], rp["lei"], val * ALQ_PC, "pago a menos (estimado)", 1)
                else:
                    conf("PIS/Cofins", f"CST {cstp}", "CST 01", "O produto saiu sem PIS e Cofins, mas o NCM não está nas listas de monofásico "
                         "ou alíquota zero conferidas. Confirmar se há outro regime; sem ele, o imposto é devido.")
            else:
                corr("PIS/Cofins (CST)", f"CST {cstp}", f"CST {pc_ok}" + (f" (natureza {rp['nat']})" if rp["nat"] else ""),
                     rp["txt"] + " O valor não muda, mas o CST errado sai no SPED e na EFD-Contribuições.", rp["lei"], 0, "só o código", 3)

        # 2. ICMS
        csti = _moda(g.CST_ICMS)
        aliq = float(g.pICMS.mode().iat[0]) if len(g) else 0.0
        icms_ok = (csti, aliq)
        if SIMPLES:
            if ean and ean in compras_st and csti not in ("500", "60"):
                conf("ICMS (CSOSN)", f"CSOSN {csti}", "CSOSN 500",
                     "O produto foi comprado com ICMS retido por substituição tributária. Na venda, o CSOSN é 500 e a receita sai da "
                     "base do ICMS no DAS (LC 123/2006, art. 18, § 4º-A, I). Confirmar se a ST foi retida na compra deste item.")
                icms_ok = ("500", 0)
        elif re.match(r"^300[1-6]", ncm):
            if c and (c["icms0"] or c["confaz87"]) and csti in ("40", "30"):
                pass
            elif csti in ("40", "30") and _moda(g.get("cBenef", pd.Series(dtype=str))):
                conf("ICMS", f"CST {csti} (isento)", "CST 00 a 17%", "Medicamento saindo isento, mas a CMED não marca ICMS 0% nem Confaz 87.")
            elif csti == "60":
                icms_ok = ("00", 17)
                corr("ICMS", "CST 60 (ST)", "CST 00, 17%", "Medicamentos saíram da substituição tributária em SC em 1º/1/2021.",
                     "Decreto SC 982/2020; Convênio ICMS 119/2020; " + BASE_ICMS, val * 0.17, "pago a menos", 1)
            else:
                icms_ok = ("00", 17)
                if c and c["icms0"] and csti == "00":
                    conf("ICMS", "CST 00, 17%", "Isento (cBenef)", "A CMED marca este medicamento com ICMS 0%. Conferir se a isenção vale na venda ao consumidor em SC.")
                elif csti == "00" and abs(aliq - 17) > 0.01:
                    corr("ICMS", f"CST 00, {aliq:g}%", "CST 00, 17%", "Medicamento em SC paga 17% na venda interna.", BASE_ICMS,
                         val * (17 - aliq) / 100, "pago a menos" if aliq < 17 else "pago a mais", 1)
        elif re.match(r"^330[3457]", ncm) and not _nao_cosm(desc):
            certa = 17 if _solar(desc) else 25
            icms_ok = ("00", certa)
            if csti == "60":
                corr("ICMS", "CST 60 (ST)", f"CST 00, {certa}%", "Perfumaria e cosméticos saíram da substituição tributária em SC em 1º/1/2021.",
                     "Decreto SC 982/2020; Protocolos ICMS 31 e 32/2020; " + BASE_ICMS, val * certa / 100, "pago a menos", 1)
            elif csti == "00" and abs(aliq - certa) > 0.01:
                corr("ICMS", f"CST 00, {aliq:g}%", f"CST 00, {certa}%",
                     "Protetor solar paga 17% em SC, mesmo na posição 3304." if certa == 17 else "Perfumes e cosméticos (3303, 3304, 3305 e 3307) pagam 25% em SC.",
                     "RICMS/SC-01, art. 26, I, § 3º" if certa == 17 else "RICMS/SC-01, art. 26, II; Lei 10.297/96, art. 19, II, b",
                     val * abs(certa - aliq) / 100, "pago a menos" if aliq < certa else "pago a mais", 1)
        elif re.match(r"^(3306|3401|9603)", ncm) and csti == "60":
            icms_ok = ("00", 17)
            corr("ICMS", "CST 60 (ST)", "CST 00, 17%", "Higiene pessoal saiu da substituição tributária em SC em 1º/1/2021.",
                 "Decreto SC 982/2020; Protocolos ICMS 31 e 32/2020; " + BASE_ICMS, val * 0.17, "pago a menos", 1)

        # 3. IBS/CBS
        cc = _moda(g.cClassTrib)
        cst_b = _moda(g.CST_IBS)
        certo, red, motivo, lei = None, None, "", "LC 214/2025; tabela cClassTrib"
        if c:
            # LC 227/2026 revogou o Anexo XIV (lista de substâncias com alíquota zero). Desde 14/1/2026 a alíquota zero vale para o
            # medicamento destinado, pelo registro, às linhas do art. 146 (doenças raras, oncologia, diabetes, Farmácia Popular...)
            # que constar da lista do ato conjunto MF/CGIBS (art. 146, § 3º). Sem essa lista, o certo pela lei é a redução de 60%.
            subs = [norm(s) for s in re.split(r";|\+", c["subst"]) if s.strip()]
            certo, red, motivo, lei = ("200032", 60, "Medicamento registrado na Anvisa: redução de 60% de IBS e CBS.",
                                       "LC 214/2025, art. 133")
            if ncm.startswith("3002"):
                conf("IBS/CBS", f"cClassTrib {cc or 'vazio'}", "200053 (se for soro ou vacina) ou 200032",
                     "Soros e vacinas têm alíquota zero (art. 146, § 1º, III, redação da LC 227/2026), conforme a classificação sanitária. "
                     "Conferir no registro da Anvisa se o produto é soro ou vacina.")
            elif subs and any(s in base["xiv"] for s in subs):
                conf("IBS/CBS", f"cClassTrib {cc or 'vazio'}", "200032 hoje; 200009 se entrar na lista do art. 146",
                     "A substância estava no antigo Anexo XIV (alíquota zero), revogado pela LC 227/2026. Agora a alíquota zero depende da "
                     "lista de medicamentos do ato conjunto do Ministério da Fazenda e do Comitê Gestor (art. 146, § 3º). Enquanto o produto "
                     "não constar dessa lista, vale a redução de 60%.")
        elif ncm == "96190000" and FRALDA.search(norm(desc)):
            certo, red, motivo, lei = "200035", 60, "Fralda (Anexo VIII, item 7): redução de 60%.", "LC 214/2025, art. 136 e Anexo VIII"
        elif ncm == "96190000" and MENSTRUAL.search(norm(desc)) and not NAO_MENSTRUAL.search(norm(desc)):
            certo, red, motivo, lei = "200013", 100, "Absorvente, tampão ou coletor menstrual: alíquota zero de IBS e CBS.", "LC 214/2025, art. 147"
        elif ncm == "96190000":
            conf("IBS/CBS", f"cClassTrib {cc or 'vazio'}", "200035 (fralda) ou 200013 (absorvente)",
                 "NCM 9619.00.00: fralda e artigo higiênico semelhante têm redução de 60% (Anexo VIII, item 7); absorvente, tampão e "
                 "coletor menstrual têm alíquota zero (art. 147). Conferir o que é o produto pela descrição.")
        elif ncm == "34011190" and not eh_sabao(desc):
            conf("IBS/CBS", f"cClassTrib {cc or 'vazio'}", "000001 (se não for sabonete)",
                 "O Anexo VIII (redução de 60%) cita só \"sabões de toucador\" do 3401.11.90. Lenço umedecido e outros itens do mesmo "
                 "NCM não são sabão: em regra ficam sem redução. Conferir o que é o produto.")
        elif ncm in base["anexo8"]:
            certo, red, motivo, lei = "200035", 60, "Higiene pessoal e limpeza do Anexo VIII: redução de 60%.", "LC 214/2025, art. 136 e Anexo VIII"
        elif ORTESE.match(ncm) and ncm not in ("90213991", "90213999") and not re.search(r"IMPLANT|DENTA|ODONT", norm(desc)):
            certo, red, motivo, lei = ("200004", 100, "Artigo ortopédico ou prótese do Anexo XII: alíquota zero de IBS e CBS "
                                       "(prevalece sobre a redução de 60% do Anexo IV, que cita o mesmo NCM para implantes dentários).",
                                       "LC 214/2025, art. 144, I e Anexo XII, itens 3 e 5")
        elif ncm in A4_A12:
            conf("IBS/CBS", f"cClassTrib {cc or 'vazio'}", "200030 (60%) ou 200004 (zero)",
                 "O NCM está no Anexo IV (redução de 60%) e no Anexo XII (alíquota zero), com descrições diferentes. Conferir em qual "
                 "descrição o produto se enquadra.")
        elif ncm in base["anexo4"] and not A4_MISTO.match(ncm):
            certo, red, motivo, lei = "200030", 60, "Dispositivo médico do Anexo IV: redução de 60%.", "LC 214/2025, art. 131 e Anexo IV"
        elif re.match(r"^(3003|3004|300660)", ncm):
            # medicamento pelo NCM (30.03, 30.04 e contraceptivos 3006.60), código de barras fora da CMED: a Lariane decidiu
            # (14/12/2026) classificar pelo NCM, com a ressalva escrita na planilha
            certo, red, lei = "200032", 60, "LC 214/2025, art. 133"
            motivo = ("Medicamento pelo NCM (o código de barras não está na lista CMED atual): redução de 60% de IBS e CBS, desde que "
                      "registrado na Anvisa.")
        elif ncm.startswith("3002"):
            conf("IBS/CBS", f"cClassTrib {cc or 'vazio'}", "200053 (soro ou vacina) ou 200032",
                 "Posição 30.02 fora da CMED: soros e vacinas têm alíquota zero (art. 146, § 1º, III); outros medicamentos registrados, 60%.")
        elif re.match(r"^330[34567]", ncm) and not _nao_cosm(desc):
            certo, red, motivo, lei = "000001", 0, "Perfumaria e cosméticos não têm redução de IBS e CBS.", "LC 214/2025"
        else:
            poss = sorted({(c2, ds) for p, c2, ds in base["ap"] if ncm.startswith(p) and c2 in POSSIVEL})
            if poss and cc in ("000001", ""):
                conf("IBS/CBS", f"cClassTrib {cc or 'vazio'}", " ou ".join(p[0] for p in poss), "O NCM aparece em anexo com redução de IBS e CBS (" +
                     "; ".join(p[1][:70] for p in poss) + "). Vale só se a descrição do produto bater com a da lei.")
            if not cc:
                certo, red, motivo = "000001", 0, "Tributação integral de IBS e CBS (sem redução para este NCM)."
        if certo and cc != certo:
            if cc or not SIMPLES:
                bc = float(g.bcIBS.sum())
                dest = float(g.vIBSCBS.sum())
                ok = bc * 0.01 * (1 - red / 100)
                corr("IBS/CBS (CST e cClassTrib)", f"CST {cst_b or 'vazio'} / {cc or 'vazio'}", f"CST {certo[:3]} / {certo} (redução de {red}%)",
                     motivo + " Em 2027 vale CBS de 10,4% e IBS de 0,1% sobre a base, com a redução do código; a Receita calcula o "
                     "imposto do mês com este código (apuração assistida).", lei, dest - ok,
                     "apuração a maior" if dest > ok else "apuração a menor", 1 if red else 2)

        # 4. mesma mercadoria com tributação diferente
        combos = g.groupby(["CST_ICMS", "pICMS", "CST_PIS", "cClassTrib"]).size()
        if len(combos) > 1:
            conf("Tributação diferente", "; ".join(f"ICMS {a}/{b:g}%, PIS {p}, {k or '-'} ({n}x)" for (a, b, p, k), n in combos.items()),
                 "Uma tributação só", "O mesmo produto saiu com tributações diferentes no mês. Sinal de cadastro duplicado ou alterado.")

        cc_final = certo or cc
        bula.append(dict(cod=cod, ean=ean, desc=desc, ncm=ncm, cest=cest, un=un, fonte=fonte, icms_cst=icms_ok[0], icms_aliq=icms_ok[1],
                         pc=pc_ok, nat=rp["nat"], cst_ibs=(cc_final or "")[:3], cc=cc_final or "",
                         red=(red if red is not None else (0 if cc_final == "000001" else "")), val=round(val, 2), nv=nv,
                         ncm_atual=ncm, pc_atual=cstp, icms_atual=csti, cc_atual=cc, aliq_atual=aliq, cst_ibs_atual=cst_b,
                         cfop=_moda(g.CFOP), pc_lei=rp["lei"], cc_lei=(lei if certo else ""), cc_motivo=motivo))

    L, C, B = pd.DataFrame(linhas), pd.DataFrame(conferir), pd.DataFrame(bula)
    ids_corr = set(L.cod) if len(L) else set()
    ids_conf = set(C.cod) if len(C) else set()
    B["situacao"] = B.cod.map(lambda x: "Corrigir" if x in ids_corr else ("Conferir" if x in ids_conf else "OK"))
    N = ncm_fornecedor(v, compras, regime)
    resumo = dict(
        farmacia=farm, cnpj=cnpj, regime=regime, meses=meses, competencia=meses[-1] if meses else "",
        so_cadastro=bool((v.fonte == "cadastro").all()) if "fonte" in v else False,
        notas=int(v[v.fonte != "cadastro"].chave.nunique()) if "fonte" in v else int(v.chave.nunique()), itens=int(len(v)), produtos=int(len(B)), vendas=round(float(v.vLiq.sum()), 2),
        corrigir=int((B.situacao == "Corrigir").sum()), conferir=int((B.situacao == "Conferir").sum()), ok=int((B.situacao == "OK").sum()),
        alta=int((L.prio == 1).sum()) if len(L) else 0,
        pago_mais=round(float(L[L.efeito.str.startswith("pago a mais")].imp.sum()), 2) if len(L) else 0.0,
        pago_menos=round(float(L[L.efeito.str.startswith("pago a menos")].imp.sum()), 2) if len(L) else 0.0,
        receita_monofasica=round(float(v[v.cProd.isin(set(B[B.pc == "04"].cod))].vLiq.sum()), 2),
        compras_notas=int(compras.chave.nunique()), compras_itens=int(len(compras)),
        ncm_divergente=int(len(N)), ncm_divergente_pis=int((N.efeito != "Mesmo tratamento de PIS/Cofins").sum()) if len(N) else 0,
        sem_cclasstrib=int((B.cc_atual == "").sum()),
    )
    return dict(L=L, C=C, B=B, N=N, resumo=resumo, base=base)


def ncm_fornecedor(v: pd.DataFrame, compras: pd.DataFrame, regime: str) -> pd.DataFrame:
    """Produto vendido com NCM diferente do que o fornecedor usa na nota de compra (mesmo código de barras)."""
    cols = ["cod", "ean", "desc", "ncm_venda", "ncm_compra", "pc_venda", "pc_forn", "val", "efeito"]
    if compras.empty:
        return pd.DataFrame(columns=cols)
    vv = v[v.cEAN.astype(str).str.fullmatch(r"\d{8,14}")].groupby("cEAN").agg(cod=("cProd", "first"), desc=("xProd", "first"),
                                                                              ncm_venda=("NCM", _moda), pc_venda=("CST_PIS", _moda), val=("vLiq", "sum"))
    cc = compras[compras.ean.str.fullmatch(r"\d{8,14}")].groupby("ean").agg(
        ncm_compra=("NCM", lambda x: "/".join(sorted(set(x)))), pc_forn=("CST_PIS", lambda x: "/".join(sorted(set(x) - {""}))))
    j = vv.join(cc, how="inner")
    j = j[j.ncm_venda != j.ncm_compra].copy()
    if j.empty:
        return pd.DataFrame(columns=cols)

    cmed = dados_base()["cmed"]

    def efeito(r):
        mv = monofasico(r.ncm_venda, r.desc)[0]
        mc = monofasico(r.ncm_compra.split("/")[0], r.desc)[0]
        med = r.name in cmed
        base = ("Produto na CMED (medicamento registrado): o NCM de medicamento é o esperado. " if med else
                "Produto fora da CMED: não é medicamento com preço registrado; o NCM do fornecedor também pode estar errado. ")
        if mv and not mc:
            return base + "Conferir: se o NCM do fornecedor estiver certo, o produto não é monofásico e a receita entra na base de PIS/Cofins."
        if mc and not mv:
            return base + "Conferir: se o NCM do fornecedor estiver certo, o produto é monofásico e a farmácia está pagando PIS/Cofins sem precisar."
        return "Mesmo tratamento de PIS/Cofins"

    j["efeito"] = j.apply(efeito, axis=1)
    j["ean"] = j.index
    j["val"] = j.val.round(2)
    j["_o"] = j.efeito == "Mesmo tratamento de PIS/Cofins"
    return j.sort_values(["_o", "val"], ascending=[True, False])[cols].reset_index(drop=True)


def _nao_cosm(s):
    return bool(re.search(r"LENTE|LENS|RENU|BIO ?SOAK|SORO FISIO|SOLUCAO FISIO|SOL\.? FISIO|LAGRIMA", norm(s)))


def _solar(s):
    return bool(re.search(r"SOLAR|FPS|FPR ?\d|BLOQUEADOR|\bF ?\d{2}\b|PROTETOR(?! LABIAL)|\bPROT\b|ANTHELIOS|FUSION WATER|FUSI WATER|MULTIPROT", norm(s)))
