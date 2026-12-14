"""Leitura da pasta de uma farmácia: XML (soltos ou em .zip), planilhas DF-e da SEFAZ e SPED Fiscal.

Tudo vira uma tabela única de itens de nota, com a mesma coluna para cada fonte. Quando a mesma nota
aparece em mais de uma fonte, vale o XML, depois a planilha da SEFAZ e por último o SPED (o SPED é
gerado pelo sistema da farmácia e pode divergir do documento autorizado).
"""
from __future__ import annotations

import io
import re
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter
from pathlib import Path

import pandas as pd

NS = "{http://www.portalfiscal.inf.br/nfe}"
COLS = ["chave", "cancelada", "mod", "nNF", "dhEmi", "tpNF", "emit", "dest", "crt", "cProd", "cEAN", "xProd", "NCM",
        "CEST", "CFOP", "uCom", "qCom", "vProd", "vDesc", "icmsGrp", "CST_ICMS", "pICMS", "vICMS", "vBC", "vICMSST",
        "CST_PIS", "pPIS", "vPIS", "CST_COF", "vCOF", "CST_IBS", "cClassTrib", "bcIBS", "vCBS", "vIBSUF", "vIBSMun", "fonte",
        "nome_emit"]
PRIORIDADE = {"xml": 0, "dfe": 1, "sped": 2, "cadastro": 3}
CADASTRO = "CADASTRO"   # "emitente" das linhas que vêm do cadastro de produtos (sem nota fiscal)


# ----------------------------------------------------------------------------- XML
def _t(e, p):
    if e is None:
        return ""
    x = e.find(".//" + NS + p)
    return x.text.strip() if x is not None and x.text else ""


def _f(e, p):
    v = _t(e, p)
    try:
        return float(v) if v else 0.0
    except ValueError:
        return 0.0


def _ler_xml(conteudo: bytes, rows: list, canc: set) -> None:
    try:
        r = ET.fromstring(conteudo)
    except ET.ParseError:
        return
    if r.find(".//" + NS + "infEvento") is not None and r.find(".//" + NS + "infNFe") is None:
        if _t(r, "tpEvento") == "110111":
            canc.add(_t(r, "chNFe"))
        return
    inf = r.find(".//" + NS + "infNFe")
    if inf is None:
        return
    st = _t(r, "cStat")
    ide, emit, dest = inf.find(NS + "ide"), inf.find(NS + "emit"), inf.find(NS + "dest")
    ch = inf.get("Id", "")[3:]
    cab = dict(chave=ch, cancelada=st not in ("100", "150", ""), mod=_t(ide, "mod"), nNF=_t(ide, "nNF"),
               dhEmi=_t(ide, "dhEmi")[:10], tpNF=_t(ide, "tpNF"), emit=_t(emit, "CNPJ"),
               dest=(_t(dest, "CNPJ") if dest is not None else ""), crt=_t(emit, "CRT"), nome_emit=_t(emit, "xNome"), fonte="xml")
    for det in inf.findall(NS + "det"):
        p, im = det.find(NS + "prod"), det.find(NS + "imposto")
        icms = im.find(NS + "ICMS") if im is not None else None
        icms = list(icms)[0] if icms is not None and len(icms) else None
        pis = im.find(NS + "PIS") if im is not None else None
        pis = list(pis)[0] if pis is not None and len(pis) else None
        cof = im.find(NS + "COFINS") if im is not None else None
        cof = list(cof)[0] if cof is not None and len(cof) else None
        g = im.find(NS + "IBSCBS") if im is not None else None
        rows.append({**cab, "cProd": _t(p, "cProd"), "cEAN": _t(p, "cEAN"), "xProd": _t(p, "xProd"), "NCM": _t(p, "NCM"),
                     "CEST": _t(p, "CEST"), "CFOP": _t(p, "CFOP"), "uCom": _t(p, "uCom"), "qCom": _f(p, "qCom"),
                     "vProd": _f(p, "vProd"), "vDesc": _f(p, "vDesc"),
                     "icmsGrp": icms.tag.replace(NS, "") if icms is not None else "",
                     "CST_ICMS": (_t(icms, "CST") or _t(icms, "CSOSN")) if icms is not None else "",
                     "pICMS": _f(icms, "pICMS"), "vICMS": _f(icms, "vICMS"), "vBC": _f(icms, "vBC"),
                     "vICMSST": _f(icms, "vICMSST") + _f(icms, "vICMSSTRet"),
                     "CST_PIS": _t(pis, "CST") if pis is not None else "", "pPIS": _f(pis, "pPIS"), "vPIS": _f(pis, "vPIS"),
                     "CST_COF": _t(cof, "CST") if cof is not None else "", "vCOF": _f(cof, "vCOFINS"),
                     "CST_IBS": _t(g, "CST") if g is not None else "", "cClassTrib": _t(g, "cClassTrib") if g is not None else "",
                     "bcIBS": _f(g, "vBC") if g is not None else 0.0, "vCBS": _f(g, "vCBS") if g is not None else 0.0,
                     "vIBSUF": _f(g, "vIBSUF") if g is not None else 0.0, "vIBSMun": _f(g, "vIBSMun") if g is not None else 0.0})


def _percorrer_zip(z: zipfile.ZipFile, rows, canc, speds, nivel=0):
    for n in z.namelist():
        nl = n.lower()
        if nl.endswith(".xml"):
            _ler_xml(z.read(n), rows, canc)
        elif nl.endswith(".zip") and nivel < 3:
            with zipfile.ZipFile(io.BytesIO(z.read(n))) as z2:
                _percorrer_zip(z2, rows, canc, speds, nivel + 1)
        elif nl.endswith(".txt"):
            b = z.read(n)
            if b[:6] == b"|0000|":
                speds.append((n, b))


# ----------------------------------------------------------------------------- planilha DF-e (SEFAZ/SC)
def _s(x):
    if x is None or (isinstance(x, float) and pd.isna(x)):
        return ""
    if isinstance(x, float) and x.is_integer():
        x = int(x)
    return str(x).strip()


def _n(x):
    try:
        return float(x) if x not in (None, "") and not (isinstance(x, float) and pd.isna(x)) else 0.0
    except (TypeError, ValueError):
        return 0.0


def eh_dfe_itens(caminho: Path) -> bool:
    try:
        cab = pd.read_excel(caminho, nrows=0)
    except Exception:
        return False
    return {"ChaveAcesso", "IdItem", "NcmProduto"} <= set(cab.columns)


def ler_dfe_itens(caminho: Path) -> list[dict]:
    df = pd.read_excel(caminho, dtype=object)
    rows = []
    for r in df.to_dict("records"):
        ch = _s(r.get("ChaveAcesso"))
        if not ch:
            continue
        sit = _s(r.get("SituacaoDocumento")).lower()
        pis = _s(r.get("PisCst"))
        cof = _s(r.get("CofinsCst"))
        ibs = _s(r.get("CstIbscbs"))
        cc = _s(r.get("CClassTribIbscbs"))
        rows.append(dict(
            chave=ch, cancelada=not sit.startswith("autoriz"), mod=ch[20:22], nNF=_s(r.get("NumeroDocumento")),
            dhEmi=pd.Timestamp(r["DataEmissaoNfe"]).strftime("%Y-%m-%d") if r.get("DataEmissaoNfe") is not None else "",
            tpNF="1" if _s(r.get("TipoOperacaoDocumento")) == "S" else "0", emit=_s(r.get("CnpjEmitente")),
            dest=_s(r.get("CnpjDoDestinatario")), crt="1" if _s(r.get("SnSnaEmitente")).upper().startswith("S") else "",
            nome_emit="", cProd=_s(r.get("Produto")), cEAN=_s(r.get("GtinProduto")), xProd=_s(r.get("DescricaoProduto")),
            NCM=_s(r.get("NcmProduto")).zfill(8) if _s(r.get("NcmProduto")) else "", CEST=_s(r.get("Cest")),
            CFOP=_s(r.get("CfopProduto")), uCom=_s(r.get("UnidadeComercial")), qCom=_n(r.get("QuantidadeUnidadeComercial")),
            vProd=_n(r.get("ValorTotalProduto")), vDesc=_n(r.get("ValorDesconto")), icmsGrp=_s(r.get("TipoIcmsTag")),
            CST_ICMS=_s(r.get("IcmsTributacao")), pICMS=_n(r.get("PercentualIcmsAliq")), vICMS=_n(r.get("ValorICMS")),
            vBC=_n(r.get("ValorBaseCalculoICMS")), vICMSST=_n(r.get("ValorIcmsst")) + _n(r.get("ValorIcmsstRet")),
            CST_PIS=pis.zfill(2) if pis else "", pPIS=_n(r.get("PercentualPisAliq")), vPIS=_n(r.get("ValorPis")),
            CST_COF=cof.zfill(2) if cof else "", vCOF=_n(r.get("ValorCofins")),
            CST_IBS=ibs.zfill(3) if ibs else "", cClassTrib=cc.zfill(6) if cc else "",
            bcIBS=_n(r.get("ValorBcIbscbs")), vCBS=_n(r.get("ValorCbs")), vIBSUF=_n(r.get("ValorIbsUf")),
            vIBSMun=_n(r.get("ValorIbsMun")), fonte="dfe"))
    return rows


# ----------------------------------------------------------------------------- cadastro de produtos da Trier
# Relatório "Relação de Produtos" (Rel_0087) do Trier/SGF exportado para Excel. Não tem nota fiscal nem cClassTrib:
# cada produto vira uma linha "de cadastro" (sem valor) para o motor aplicar as mesmas regras do gabarito.
TRIER_COLS = {"codigo": "CÓDIGO", "desc": "DESCRIÇÃO PRODUTO", "lab": "LABORATÓRIO", "fator": "FATOR", "lista": "LISTA",
              "icms": "ICMS", "ean": "CÓD. BARRAS", "icms_compra": "ICMS DA ÚLT.", "cst": "CST /", "pis": "CST PIS /",
              "ncm": "NCM", "cest": "CEST"}


def _cab_trier(ws, max_linhas=40):
    """Linha do cabeçalho e posição de cada coluna (o relatório usa células mescladas, então a posição muda)."""
    for i, r in enumerate(ws.iter_rows(max_row=max_linhas, values_only=True)):
        txt = [str(x).strip().upper() if x is not None else "" for x in r]
        if "DESCRIÇÃO PRODUTO" in txt and "NCM" in txt and any(t.startswith("CST PIS") for t in txt):
            pos = {}
            for k, h in TRIER_COLS.items():
                for j, t in enumerate(txt):
                    if t == h.strip() or (h.endswith("/") and t.startswith(h[:-1].strip())) or (k == "icms_compra" and t.startswith("ICMS DA")):
                        if k == "icms" and t != "ICMS":
                            continue
                        pos.setdefault(k, j)
                        break
            return i, pos
    return None, {}


def eh_trier_produtos(caminho: Path) -> bool:
    try:
        import openpyxl
        wb = openpyxl.load_workbook(caminho, read_only=True)
        ok = _cab_trier(wb.worksheets[0])[0] is not None
        wb.close()
        return ok
    except Exception:
        return False


def ler_trier_produtos(caminho: Path) -> tuple[list[dict], dict]:
    import openpyxl
    wb = openpyxl.load_workbook(caminho, read_only=True)
    ws = wb.worksheets[0]
    lin, pos = _cab_trier(ws)
    faltam = {"codigo", "desc", "ncm", "cst", "pis"} - set(pos)
    if lin is None or faltam:
        raise ValueError(f"Relação de produtos da Trier sem as colunas: {', '.join(sorted(faltam))}")
    nome, data = "", ""
    rows, ignorados = [], 0
    for i, r in enumerate(ws.iter_rows(values_only=True)):
        if i == 0 and r and r[0]:
            nome = str(r[0]).split(" - ", 1)[-1].strip()
        if i <= lin + 1:
            if not data:
                data = next((x.strftime("%Y-%m-%d") for x in r if hasattr(x, "strftime")), "")
            continue
        g = lambda k: r[pos[k]] if k in pos and pos[k] < len(r) else None
        cod, desc = g("codigo"), _s(g("desc"))
        if not isinstance(cod, (int, float)) or not desc:
            ignorados += 1   # rodapé ("Total de Itens", "Página 1 de 1") e linhas em branco
            continue
        inativo = desc.startswith("(*)")
        desc = desc.replace("(*)", "", 1).strip()
        ncm = re.sub(r"\D", "", _s(g("ncm")))
        cst = _s(g("cst"))
        pis = _s(g("pis"))
        rows.append(dict(
            chave=f"CAD{_s(cod)}", cancelada=False, mod="65", nNF="", dhEmi=data or "2026-12-01", tpNF="1", emit=CADASTRO, dest="",
            crt="1" if len(cst) == 3 else "3", nome_emit=nome, cProd=_s(cod), cEAN=_s(g("ean")), xProd=desc,
            NCM=ncm.zfill(8) if ncm else "", CEST=re.sub(r"\D", "", _s(g("cest"))), CFOP="5102", uCom="UN", qCom=0.0,
            vProd=0.0, vDesc=0.0, icmsGrp="", CST_ICMS=cst, pICMS=_n(g("icms")), vICMS=0.0, vBC=0.0, vICMSST=0.0,
            CST_PIS=pis[-2:].zfill(2) if pis else "", pPIS=0.0, vPIS=0.0, CST_COF=pis[-2:].zfill(2) if pis else "", vCOF=0.0,
            CST_IBS="", cClassTrib="", bcIBS=0.0, vCBS=0.0, vIBSUF=0.0, vIBSMun=0.0, fonte="cadastro",
            lista_trier=_s(g("lista")).upper(), lab=_s(g("lab")), inativo=inativo))
    wb.close()
    return rows, dict(nome=nome, data=data, produtos=len(rows), inativos=sum(x["inativo"] for x in rows), colunas=pos)


# ----------------------------------------------------------------------------- SPED Fiscal
def _num(s: str) -> float:
    try:
        return float(s.replace(".", "").replace(",", ".")) if s else 0.0
    except ValueError:
        return 0.0


def ler_sped(conteudo: bytes) -> tuple[list[dict], dict]:
    txt = conteudo.decode("cp1252", errors="replace")
    linhas = txt.replace("\r\n", "\n").split("\n")
    info, prod, part, rows = {}, {}, {}, []
    cab = None
    for l in linhas:
        p = l.split("|")
        if len(p) < 3:
            continue
        reg = p[1]
        if reg == "0000":
            info = dict(cnpj=p[7], nome=p[6], uf=p[9], ie=p[10], inicio=p[4], fim=p[5])
        elif reg == "0150":
            part[p[2]] = p[5] or p[6]
        elif reg == "0200":
            prod[p[2]] = dict(desc=p[3], ean=p[4], un=p[6], ncm=p[8], cest=p[13] if len(p) > 13 else "")
        elif reg == "C100":
            dt = p[10]
            cab = dict(chave=p[9], cancelada=p[6] not in ("00", "01", "06", "07", "08"), mod=p[5], nNF=p[8],
                       dhEmi=f"{dt[4:8]}-{dt[2:4]}-{dt[0:2]}" if len(dt) == 8 else "", tpNF="1" if p[2] == "1" else "0",
                       emit=info.get("cnpj", "") if p[2] == "1" else part.get(p[4], ""),
                       dest="" if p[2] == "1" else info.get("cnpj", ""), crt="", nome_emit="", fonte="sped")
        elif reg == "C170" and cab:
            pr = prod.get(p[3], {})
            rows.append({**cab, "cProd": p[3], "cEAN": pr.get("ean", ""), "xProd": pr.get("desc", ""), "NCM": pr.get("ncm", ""),
                         "CEST": pr.get("cest", ""), "CFOP": p[11], "uCom": p[6] or pr.get("un", ""), "qCom": _num(p[5]),
                         "vProd": _num(p[7]), "vDesc": _num(p[8]), "icmsGrp": "", "CST_ICMS": p[10][-2:] if len(p[10]) == 3 else p[10],
                         "pICMS": _num(p[14]), "vICMS": _num(p[15]), "vBC": _num(p[13]), "vICMSST": _num(p[18]),
                         "CST_PIS": p[25] if len(p) > 25 else "", "pPIS": _num(p[27]) if len(p) > 27 else 0.0,
                         "vPIS": _num(p[30]) if len(p) > 30 else 0.0, "CST_COF": p[31] if len(p) > 31 else "",
                         "vCOF": _num(p[36]) if len(p) > 36 else 0.0, "CST_IBS": "", "cClassTrib": "", "bcIBS": 0.0,
                         "vCBS": 0.0, "vIBSUF": 0.0, "vIBSMun": 0.0})
    return rows, info


# ----------------------------------------------------------------------------- pasta
def listar_arquivos(pasta: Path) -> list[dict]:
    """Arquivos reconhecidos na pasta da farmácia (sem ler o conteúdo todo)."""
    out = []
    for f in sorted(pasta.rglob("*")):
        if not f.is_file() or f.name.startswith("~$"):
            continue
        nome = f.name.lower()
        tipo = None
        if nome.startswith(("bula fiscal - ", "hgl_produtos_", "analise do cadastro - ", "cadastro atualizado - ")):
            continue  # resultados gerados pelo próprio programa
        if nome.endswith(".zip"):
            tipo = "Arquivo compactado (XML/SPED)"
        elif nome.endswith(".7z"):
            tipo = "SPED compactado (.7z)"
        elif nome.endswith(".xml"):
            tipo = "XML de nota"
        elif nome.endswith(".txt"):
            try:
                with open(f, "rb") as fh:
                    tipo = "SPED Fiscal" if fh.read(6) == b"|0000|" else None
            except OSError:
                tipo = None
        elif nome.endswith(".xlsx"):
            if "itens das notas" in nome:
                tipo = "Planilha DF-e (itens)"
            elif "dfe" in nome and "notas" in nome:
                tipo = "Planilha DF-e (notas, sem itens)"
            elif eh_trier_produtos(f):
                tipo = "Cadastro de produtos (Trier)"
        if tipo:
            out.append(dict(nome=str(f.relative_to(pasta)), tipo=tipo, tamanho=f.stat().st_size))
    return out


def ler_pasta(pasta: Path) -> tuple[pd.DataFrame, dict]:
    rows, canc, speds, avisos = [], set(), [], []
    cadastro = {}
    for f in sorted(pasta.rglob("*")):
        if not f.is_file() or f.name.startswith("~$"):
            continue
        nome = f.name.lower()
        if nome.startswith(("bula fiscal - ", "hgl_produtos_", "analise do cadastro - ", "cadastro atualizado - ")):
            continue
        try:
            if nome.endswith(".zip"):
                with zipfile.ZipFile(f) as z:
                    _percorrer_zip(z, rows, canc, speds)
            elif nome.endswith(".7z"):
                try:
                    import py7zr
                    with py7zr.SevenZipFile(f, "r") as z:
                        for n, bio in z.readall().items():
                            b = bio.read()
                            if b[:6] == b"|0000|":
                                speds.append((n, b))
                            elif n.lower().endswith(".xml"):
                                _ler_xml(b, rows, canc)
                except ImportError:
                    avisos.append(f"{f.name}: não foi possível abrir .7z.")
            elif nome.endswith(".xml"):
                _ler_xml(f.read_bytes(), rows, canc)
            elif nome.endswith(".txt"):
                b = f.read_bytes()
                if b[:6] == b"|0000|":
                    speds.append((f.name, b))
            elif nome.endswith(".xlsx") and eh_dfe_itens(f):
                rows.extend(ler_dfe_itens(f))
            elif nome.endswith(".xlsx") and eh_trier_produtos(f):
                r_cad, info_cad = ler_trier_produtos(f)
                rows.extend(r_cad)
                cadastro = info_cad
        except Exception as e:  # um arquivo ruim não derruba a análise
            avisos.append(f"{f.name}: {e}")
    info_sped = {}
    for n, b in speds:
        r, info = ler_sped(b)
        rows.extend(r)
        info_sped = info or info_sped
    if not rows:
        return pd.DataFrame(columns=COLS), dict(avisos=avisos + ["Nenhuma nota encontrada na pasta."])
    d = pd.DataFrame(rows)
    for c in COLS:
        if c not in d:
            d[c] = "" if c not in ("vProd", "vDesc", "qCom") else 0.0
    d.loc[d.chave.isin(canc), "cancelada"] = True
    # mesma nota em mais de uma fonte: fica a de maior prioridade
    d["_p"] = d.fonte.map(PRIORIDADE)
    melhor = d.groupby("chave")._p.transform("min")
    d = d[d._p == melhor].drop(columns="_p")
    d["NCM"] = d.NCM.astype(str).str.replace(r"\D", "", regex=True)
    d["cEAN"] = d.cEAN.replace({"SEM GTIN": ""})
    fontes = d.drop_duplicates("chave").fonte.value_counts().to_dict()
    return d.reset_index(drop=True), dict(avisos=avisos, fontes=fontes, sped=info_sped, cadastro=cadastro)


def identificar(d: pd.DataFrame) -> dict:
    """CNPJ da farmácia (quem mais emite NFC-e / notas de saída), mês e regime pelo CRT."""
    if d.empty:
        return {}
    if "fonte" in d and (d.fonte != "cadastro").sum() == 0:
        cad = d[d.fonte == "cadastro"]
        cst = Counter(len(x) for x in cad.CST_ICMS if x).most_common(1)
        return dict(cnpj=CADASTRO, crt="", competencia=cad.dhEmi.iat[0][:7], meses=[cad.dhEmi.iat[0][:7]],
                    nome=cad.nome_emit.iat[0] if "nome_emit" in cad else "", so_cadastro=True,
                    regime_sugerido="simples" if cst and cst[0][0] == 3 else "")
    d = d[d.fonte != "cadastro"] if "fonte" in d else d
    emis = d[(d.tpNF == "1") & (d["mod"] == "65")]
    base = emis if len(emis) else d[d.tpNF == "1"]
    cnpj = Counter(base.emit).most_common(1)[0][0] if len(base) else ""
    proprias = d[d.emit == cnpj]
    crt = Counter(x for x in proprias.crt if x).most_common(1)
    crt = crt[0][0] if crt else ""
    meses = Counter(proprias.dhEmi.str[:7]).most_common()
    nome = Counter(x for x in proprias.nome_emit if x).most_common(1)
    return dict(cnpj=cnpj, crt=crt, competencia=meses[0][0] if meses else "", meses=[m for m, _ in meses],
                nome=nome[0][0] if nome else "",
                regime_sugerido="simples" if crt in ("1", "2", "4") else ("normal" if crt == "3" else ""))
