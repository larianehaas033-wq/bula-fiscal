import re
import sys
from pathlib import Path

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from app import dominio  # noqa: E402
from app.motor import monofasico, regra_pis  # noqa: E402


def test_monofasico_lei_10147():
    assert monofasico("30049099")[0] and monofasico("30049099")[1] == "201"
    assert not monofasico("30049046")[0]                  # exceção da alínea a
    assert monofasico("33049990") == (True, "202")
    assert not monofasico("33061000")[0]                  # 33.06 saiu do monofásico (Lei 12.839/2013)
    assert not monofasico("34011190", "SABONETE DOVE 90G")[0]   # Ex 01 (sabão)
    assert monofasico("34011190", "LENCOS UMEDECIDOS 100UN")[0]
    assert monofasico("96032100")[0]


def test_regime_normal_aliquota_zero_com_natureza():
    r = regra_pis("33061000", "CREME DENTAL", None, "presumido")
    assert (r["cst"], r["nat"]) == ("06", "129")
    r = regra_pis("34011190", "SABONETE PROTEX 85G", None, "real")
    assert (r["cst"], r["nat"]) == ("06", "128")
    r = regra_pis("90211010", "MUNHEQUEIRA", None, "presumido")
    assert (r["cst"], r["nat"]) == ("06", "302")
    r = regra_pis("30049099", "DIPIRONA", None, "presumido")
    assert (r["cst"], r["nat"]) == ("04", "201")


def test_simples_so_monofasico_sai_do_das():
    assert regra_pis("30049099", "DIPIRONA", None, "simples")["cst"] == "04"
    assert regra_pis("22011000", "AGUA MINERAL", None, "simples")["cst"] == "49"   # alíquota zero não vale no Simples
    assert regra_pis("33061000", "CREME DENTAL", None, "simples")["cst"] == "49"
    assert regra_pis("21069030", "SUPLEMENTO", None, "simples")["cst"] == "49"


def test_dominio_campos_no_lugar():
    B = pd.DataFrame([dict(cod="12093", desc="MUNHEQUEIRA TENSOR 2UN", ncm="90211010", ean="7896191267000", un="UN", cest="",
                           icms_cst="40", icms_aliq=0, pc="06", nat="302", cc="200030")])
    txt, av = dominio.gerar(B, "16966629000120", "2026-11")
    l = txt.split("\r\n")
    assert l[0] == "|0000|16966629000120|"
    assert l[1] == ("|0100|12093|MUNHEQUEIRA TENSOR 2UN||90211010||7896191267000||1|UN|N|O||||N|||||040|0,00||M||N|||||||||N||||N||||N"
                    "|||||||N||||||||||||||||||0||54|55|55||||N|||N|N|||||||||||12093|")
    assert l[2] == ("|0115|01/11/2026|HGL BULA FISCAL 11/2026|C|N|N|70|01|01|||N|N|N|N|||||N|||06|302|||N||N|N|||N|||N|N|||||N|||040|040"
                    "|1|0,00|N||||M||N|N|||||N||N|||||||||||N|||N|||N||N|N|N|200030|200030|N|N|||||")
    assert not av


def test_dominio_sem_natureza_fica_fora():
    B = pd.DataFrame([dict(cod="1", desc="X", ncm="22011000", ean="", un="UN", cest="", icms_cst="00", icms_aliq=17, pc="06", nat="",
                           cc="000001")])
    txt, av = dominio.gerar(B, "1", "2026-11")
    assert "|0100|" not in txt and av


def test_simples_aliquota_zero_vai_para_conferir_e_ncm_fornecedor_nao_afirma():
    import pandas as pd
    from app.motor import analisar
    base = dict(cancelada=False, mod="65", tpNF="1", emit="1", dest="", crt="1", cEAN="", CEST="", CFOP="5102", uCom="UN", qCom=1.0,
                vDesc=0.0, icmsGrp="ICMSSN102", CST_ICMS="102", pICMS=0.0, vICMS=0.0, vBC=0.0, vICMSST=0.0, pPIS=0.0, vPIS=0.0,
                CST_COF="", vCOF=0.0, CST_IBS="", cClassTrib="", bcIBS=0.0, vCBS=0.0, vIBSUF=0.0, vIBSMun=0.0, fonte="xml",
                nome_emit="", dhEmi="2026-11-05", nNF="1")
    d = pd.DataFrame([
        dict(base, chave="A", cProd="1", xProd="AGUA MINERAL 500ML", NCM="22011000", CST_PIS="06", vProd=10.0),
        dict(base, chave="B", cProd="2", xProd="VITAFER 109MG", NCM="21069030", CST_PIS="49", vProd=20.0, cEAN="7896004712857"),
        dict(base, chave="C", emit="9", dest="1", cProd="X", xProd="VITAFER", NCM="30049099", CST_PIS="04", vProd=5.0,
             cEAN="7896004712857", CFOP="6102"),
    ])
    r = analisar(d, "1", "simples", "T")
    assert not len(r["L"]) or "1" not in set(r["L"].cod)                # água não vira erro
    assert "1" in set(r["C"].cod)                                        # vai para conferir
    ef = r["N"].iloc[0].efeito
    assert "Conferir" in ef and "pago a mais" not in ef


def test_duas_planilhas(tmp_path):
    """Análise mostra o que está na nota; Cadastro atualizado mostra o certo e marca o que muda."""
    import openpyxl
    import pandas as pd
    from app import relatorio
    B = pd.DataFrame([dict(cod="1", ean="789", desc="DIPIRONA 500MG", ncm="30049099", cest="1300200", un="UN", fonte="xml",
                           icms_cst="102", icms_aliq="", pc="04", nat="", cst_ibs="200", cc="200009", red=100, val=10.0, nv=2,
                           ncm_atual="30049099", pc_atual="04", icms_atual="102", cc_atual="", aliq_atual=0, cst_ibs_atual="",
                           cfop="5102", pc_lei="Lei 10.147/2000", cc_lei="LC 214/2025, art. 146", cc_motivo="", situacao="OK")])
    res = dict(B=B, L=pd.DataFrame(), C=pd.DataFrame(columns=["cod"]), N=pd.DataFrame(),
               resumo=dict(regime="simples", farmacia="Teste", meses=["2026-11"]))
    out = tmp_path / "atu.xlsx"
    assert relatorio.gerar_atualizacao(res, out) == 1
    ws = openpyxl.load_workbook(out)["Cadastro atualizado"]
    assert ws.cell(5, 11).value == "200009" and "cClassTrib vazio → 200009" in ws.cell(5, 13).value


def _item(**k):
    base = dict(cancelada=False, mod="65", tpNF="1", emit="1", dest="", crt="1", cEAN="", CEST="", CFOP="5102", uCom="UN", qCom=1.0,
                vDesc=0.0, icmsGrp="ICMSSN102", CST_ICMS="102", pICMS=0.0, vICMS=0.0, vBC=0.0, vICMSST=0.0, pPIS=0.0, vPIS=0.0,
                CST_COF="", vCOF=0.0, CST_IBS="", cClassTrib="", bcIBS=0.0, vCBS=0.0, vIBSUF=0.0, vIBSMun=0.0, fonte="xml",
                nome_emit="", dhEmi="2026-12-05", nNF="1", CST_PIS="49", vProd=10.0)
    base.update(k)
    base.setdefault("chave", "K" + k["cProd"])
    return base


def test_ibs_cbs_ortese_absorvente_fralda_lenco():
    from app.motor import analisar
    d = pd.DataFrame([
        _item(cProd="1", xProd="JOELHEIRA MERCUR NEO OR PR M 1", NCM="90211010"),
        _item(cProd="2", xProd="ABS INTIMUS 2X1 SUA AB 8UN", NCM="96190000"),
        _item(cProd="3", xProd="FR MILI L&C JUMBO XG 22UN", NCM="96190000"),
        _item(cProd="4", xProd="ABS MATURITA AD 16UN", NCM="96190000"),
        _item(cProd="5", xProd="LENCOS UMED HUGGIES 48UN", NCM="34011190", CST_PIS="04"),
        _item(cProd="6", xProd="SAB DOVE ORIGINAL 90G", NCM="34011190"),
    ])
    r = analisar(d, "1", "simples", "T")
    cc = dict(zip(r["B"].cod, r["B"].cc))
    assert cc["1"] == "200004"            # Anexo XII (alíquota zero), não Anexo IV
    assert cc["2"] == "200013"            # absorvente: art. 147
    assert cc["3"] == "200035"            # fralda: Anexo VIII
    assert cc["6"] == "200035"            # sabonete: Anexo VIII
    conf = set(r["C"].cod)
    assert {"4", "5"} <= conf             # absorvente geriátrico e lenço umedecido: conferir


def test_3002_renumerado_vai_para_conferir():
    from app.motor import analisar
    d = pd.DataFrame([_item(cProd="1", xProd="TESTE COVID-19 ECO AG 1UN", NCM="30021590", CST_PIS="04")])
    r = analisar(d, "1", "simples", "T")
    assert not len(r["L"]) or "1" not in set(r["L"].cod)
    assert "1" in set(r["C"].cod)


def test_leitura_relacao_de_produtos_trier(tmp_path):
    import openpyxl
    from app import leitura
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["JAVA-CQ/COMERCIAL - FARMACIA TESTE"])
    ws.append([None] * 15 + ["Data: ", None, None, __import__("datetime").datetime(2026, 12, 11, 19, 18)])
    ws.append(["Relação de Produtos"])
    ws.append(["Código ", None, None, " Descrição Produto", None, None, "Laboratório", None, "Fator", "Lista", None, None, "ICMS",
               "Cód. Barras", "ICMS da últ.", None, None, "CST /", None, "CST PIS /", "NCM", None, "CEST"])
    ws.append(["Reduz. ", None, None, None, None, None, None, None, "Comp", "P/C", None, None, None, None, "compra", None, None, "CSOSN",
               None, "COFINS"])
    ws.append([533, None, None, "   ALDACTONE 25MG 30CP", None, None, "PFIZER", None, 1, "POSITIVA", None, None, 17, 7891268100211, None,
               None, None, "102", None, "004", "30043220", None, "1300100"])
    ws.append([1, None, None, "   (*)PRODUTO INATIVO", None, None, "", None, 1, "NEUTRA", None, None, 17, None, None, None, None, "102",
               None, "049", "21069030", None, ""])
    ws.append(["Total de Itens: ", None, None, "2"])
    f = tmp_path / "relacao de produtos.xlsx"
    wb.save(f)
    assert leitura.eh_trier_produtos(f)
    d, info = leitura.ler_pasta(tmp_path)
    assert len(d) == 2 and info["cadastro"]["nome"] == "FARMACIA TESTE"
    a = d[d.cProd == "533"].iloc[0]
    assert (a.NCM, a.CST_ICMS, a.CST_PIS, a.cEAN, a.CEST) == ("30043220", "102", "04", "7891268100211", "1300100")
    assert bool(d[d.cProd == "1"].iloc[0].inativo)
    ident = leitura.identificar(d)
    assert ident["so_cadastro"] and ident["regime_sugerido"] == "simples" and ident["competencia"] == "2026-12"


def test_anexo_xiv_revogado_medicamento_fica_60_e_vai_para_conferir():
    from app import motor
    base = motor.dados_base()
    ean, cm = next((e, c) for e, c in base["cmed"].items()
                   if c["subst"] and all(motor.norm(s) in base["xiv"] for s in re.split(r";|\+", c["subst"]) if s.strip()))
    d = pd.DataFrame([_item(cProd="1", xProd=cm["produto"][:30], NCM="30049099", CST_PIS="04", cEAN=ean)])
    r = motor.analisar(d, "1", "simples", "T")
    assert r["B"].iloc[0].cc == "200032"
    assert "1" in set(r["C"].cod)


def test_medicamento_fora_da_cmed_classifica_pelo_ncm():
    from app.motor import analisar
    d = pd.DataFrame([_item(cProd="1", xProd="ATORVASTATINA 40MG 30CP REV", NCM="30049099", CST_PIS="04", cEAN="7890000000001"),
                      _item(cProd="2", xProd="CUR BAND-AID TR 40UN", NCM="30051090", CST_PIS="49", cEAN="7890000000002")])
    r = analisar(d, "1", "simples", "T")
    cc = dict(zip(r["B"].cod, r["B"].cc))
    assert cc["1"] == "200032" and cc["2"] == "000001"


def test_analise_nao_entrega_cclasstrib(tmp_path):
    import openpyxl
    from app import relatorio
    from app.motor import analisar
    d = pd.DataFrame([_item(cProd="1", xProd="JOELHEIRA MERCUR NEO OR PR M 1", NCM="90211010", cClassTrib="000001", CST_IBS="000",
                            crt="3", CST_PIS="01"),
                      _item(cProd="2", xProd="ABS SEIOS LILLO 12UN", NCM="96190000", crt="3")])
    r = analisar(d, "1", "presumido", "T")
    out = tmp_path / "a.xlsx"
    relatorio.gerar_analise(r, out)
    wb = openpyxl.load_workbook(out)
    texto = " ".join(str(c.value) for ws in wb.worksheets for row in ws.iter_rows() for c in row if c.value is not None)
    for codigo in ("200004", "200030", "200013", "200035", "Anexo XII", "art. 144"):
        assert codigo not in texto, codigo
    assert relatorio.CC_PAGO in texto
    atu = tmp_path / "b.xlsx"
    relatorio.gerar_atualizacao(r, atu)
    t2 = " ".join(str(c.value) for row in openpyxl.load_workbook(atu)["Cadastro atualizado"].iter_rows() for c in row if c.value)
    assert "200004" in t2


def test_aba_fornecedor_sem_compras_tem_aviso(tmp_path):
    import openpyxl
    from app import relatorio
    assert "XML de compra" in relatorio.AVISO_SEM_COMPRAS
    wb = openpyxl.Workbook(); ws = wb.active
    ws.merge_cells(start_row=5, start_column=1, end_row=5, end_column=9)
    ws.cell(5, 1, relatorio.AVISO_SEM_COMPRAS)
    assert ws.cell(5, 1).value.startswith("Esta análise")
