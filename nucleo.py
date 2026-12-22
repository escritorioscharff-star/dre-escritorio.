"""Núcleo do DRE do Escritório: leitura de extratos, regras e cálculo.

Ricardo Scharff Assessoria Contábil – CRC/RS 069487
"""
import json
import os
import re
from copy import deepcopy

CATS = {
    "rec": "Receita (honorários e recebimentos)",
    "rep": "Guias de clientes (repasse)",
    "imp": "Impostos e taxas do escritório",
    "pes": "Funcionários",
    "adm": "Despesas administrativas",
    "crt": "Cartão de crédito",
    "acl": "A classificar",
    "tar": "Tarifas bancárias",
    "fin": "Juros e IOF",
    "ret": "Retiradas do sócio",
    "apo": "Aporte do sócio",
    "amo": "Amortização de empréstimos",
    "inv": "Capital / investimentos",
    "tra": "Transferência entre contas próprias",
    "neu": "Estorno / devolução (anula)",
}
CAIXA = ["ret", "apo", "amo", "inv", "tra", "neu"]

# Categorias: as 14 de base (uma por grupo do DRE, não podem ser excluídas) + as criadas pelo usuário.
# Cada categoria pertence a um grupo do DRE ("g"), que decide onde ela entra no cálculo.
CATEGORIAS_PADRAO = [{"id": k, "nome": v, "g": k} for k, v in CATS.items()]


def mapa_categorias(categorias):
    """id -> categoria, garantindo que as de base existam."""
    m = {c["id"]: c for c in (categorias or []) if c.get("g") in CATS}
    for b in CATEGORIAS_PADRAO:
        m.setdefault(b["id"], dict(b))
    return m


def novo_id_categoria(nome, categorias):
    base = "c_" + (re.sub(r"[^a-z0-9]+", "_", nome.lower()).strip("_") or "cat")
    ids, i, novo = {c["id"] for c in categorias}, 2, base
    while novo in ids:
        novo, i = f"{base}_{i}", i + 1
    return novo

# texto contido na descrição, categoria, sinal (C entrada, D saída, "" ambos), linha no DRE
_R = [
    ("R SCHARFF ASS", "tra", "", "Outra conta do escritório"),
    ("R. SCHARFF ASSESSOR", "tra", "", "Outra conta do escritório"),
    ("00195298055", "ret", "D", "Ricardo"),
    ("00195298055", "apo", "C", "Ricardo"),
    ("CESTA", "tar", "", "Cesta de serviços"),
    ("LIQ.COBRANCA", "rec", "C", "Boletos (cobrança)"),
    ("RECEBIMENTO PIX", "rec", "C", "PIX de clientes"),
    ("CERVINSKI", "rep", "D", "Lotérica (lotes de guias)"),
    ("SEFAZ", "rep", "D", "Guias pagas direto da conta"),
    ("RECEITA FEDERAL", "rep", "D", "Guias pagas direto da conta"),
    ("DARFC", "rep", "D", "Guias pagas direto da conta"),
    ("CEF MATRIZ", "rep", "D", "Guias pagas direto da conta"),
    ("TRIBUNAL DE JUSTICA", "rep", "D", "Guias pagas direto da conta"),
    ("ARRECADACAO DAS", "imp", "D", "DAS – Simples Nacional"),
    ("PMGETVA", "imp", "D", "Prefeitura de Getúlio Vargas"),
    ("KETLIN", "pes", "D", "Ketlin"), ("IRACEMA", "pes", "D", "Iracema"),
    ("ANNY", "pes", "D", "Anny"), ("EMILY", "pes", "D", "Emily"),
    ("CASSYANA", "pes", "D", "Cassyana"), ("JUCIELI", "pes", "D", "Jucieli"),
    ("FELIPE BORTOLOTO", "pes", "D", "Felipe"), ("CECILIA", "pes", "D", "Cecília"),
    ("PEDRO RICARDO", "pes", "D", "Pedro"),
    ("RUDI SCHARFF", "acl", "D", "Rudi Scharff"), ("SCHARFF E CIA", "acl", "D", "Scharff e Cia"),
    ("DEB.CTA.FATURA", "crt", "D", "Fatura cartão PJ"),
    ("ELISANDRA", "adm", "D", "Limpeza"), ("CLARO", "adm", "D", "Telefonia"),
    ("RGE", "adm", "D", "Energia elétrica"), ("ICATU", "adm", "D", "Seguro de vida"),
    ("AR SMAR", "adm", "D", "Certificados (AR)"), ("DOLCE A", "adm", "D", "Dolce Aroma"),
    ("SANTANDER", "adm", "D", "Boleto Santander"),
    ("JEAN CARLO", "adm", "D", "Serviços de terceiros"), ("LIDIO PAULO", "adm", "D", "Serviços de terceiros"),
    ("ANDREY", "adm", "D", "Serviços de terceiros"),
    ("MOVEIS", "adm", "D", "Material e impressos"), ("INFOCO", "adm", "D", "Material e impressos"),
    ("MARKETPLACE", "adm", "D", "Compras online"), ("YAPAY", "adm", "D", "Compras online"),
    ("MAREE", "adm", "D", "Compras online"),
    ("PAGTO CM", "amo", "D", "Rotativo (principal)"), ("LIQUIDACAO DE PARCELA", "amo", "D", "Parcela de empréstimo"),
    ("IOF", "fin", "D", "IOF"), ("JUROS", "fin", "D", "Juros"),
    ("TARIFA", "tar", "D", "Tarifas de cobrança"), ("MANUTENCAO DE TITULOS", "tar", "D", "Tarifas de cobrança"),
    ("PROTESTO", "tar", "D", "Protestos"),
    ("CAPITAL SUBSCRITO", "inv", "D", "Cota capital Sicredi"),
]
REGRAS_PADRAO = [{"t": t, "c": c, "s": s, "n": n} for t, c, s, n in _R]

# Receitas que NÃO são honorários: reconhecidas pelo valor exato da entrada (e pela origem, quando pedido).
# "t" aceita várias palavras separadas por | (basta uma aparecer na descrição).
ENTRADAS = "RECEBIMENTO PIX|PIX RECEBIDO|TED|TRANSF|DOC "
REGRAS_VALOR = [
    {"id": "v_certificado", "t": ENTRADAS, "c": "c_certificado_digital", "s": "C", "n": "Certificado digital", "v": 260.0, "o": "PJ"},
    {"id": "v_abertura", "t": ENTRADAS, "c": "c_abertura_de_empresa", "s": "C", "n": "Abertura de empresa", "v": 800.0, "o": ""},
    {"id": "v_encerramento", "t": ENTRADAS, "c": "c_encerramento_de_empresa", "s": "C", "n": "Encerramento de empresa", "v": 1200.0, "o": ""},
]
CATEGORIAS_EXTRAS = [
    {"id": "c_certificado_digital", "nome": "Certificado digital", "g": "rec"},
    {"id": "c_abertura_de_empresa", "nome": "Abertura de empresa", "g": "rec"},
    {"id": "c_encerramento_de_empresa", "nome": "Encerramento de empresa", "g": "rec"},
    {"id": "c_reembolso_guias", "nome": "Reembolso de guias", "g": "rep"},   # parte do PIX do cliente que paga guias dele
]
# entram logo depois das regras do sócio (antes de "RECEBIMENTO PIX" virar honorário)
REGRAS_PADRAO[4:4] = [dict(r) for r in REGRAS_VALOR]


def origem_doc(desc):
    """PJ se a descrição traz um CNPJ (14 dígitos), PF se traz CPF (11 dígitos)."""
    m = re.search(r"(?<!\d)(\d{14}|\d{11})(?!\d)", desc)
    if m:
        return "PJ" if len(m.group(1)) == 14 else "PF"
    return ""


def regra_combina(r, t):
    if r.get("s") and (r["s"] == "C") != (t["valor"] > 0):
        return False
    D = t["desc"].upper()
    partes = [p.strip().upper() for p in (r.get("t") or "").split("|") if p.strip()]
    if partes and not any(p in D for p in partes):
        return False
    v = r.get("v")
    if v not in (None, "", 0):
        if abs(abs(t["valor"]) - float(v)) > 0.005:
            return False
    elif not partes:
        return False  # regra sem texto e sem valor não vale para nada
    if r.get("o") and origem_doc(t["desc"]) != r["o"]:
        return False
    return True


def num_br(s):
    return float(str(s).replace(".", "").replace(",", "."))


def brl(v, parenteses=True):
    s = f"{abs(v):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"({s})" if v < 0 and parenteses else s


def pct(v, base):
    return f"{v / base * 100:.1f}%".replace(".", ",") if base else "–"


def chave(t):
    return f"{t['data']}|{t['desc']}|{t['valor']:.2f}"


# ---------------------------------------------------------------- extratos
class Extrato(dict):
    """banco, conta, titular, periodo, saldo_inicial, saldo_final, txs, arquivo"""


class DependenciaFaltando(Exception):
    """Nenhuma biblioteca de leitura de PDF instalada."""


def _linhas_pdf(caminho):
    """Texto do PDF em linhas, na ordem visual. Usa pdfplumber; se faltar, pypdf."""
    try:
        import pdfplumber
    except ImportError:
        pdfplumber = None
    linhas = []
    if pdfplumber:
        with pdfplumber.open(caminho) as pdf:
            for pg in pdf.pages:
                palavras = pg.extract_words(keep_blank_chars=False, use_text_flow=False, x_tolerance=1.5)
                palavras.sort(key=lambda w: (round(w["top"]), w["x0"]))
                atual, topo = [], None
                for w in palavras:  # agrupa por linha com tolerância de 3 pt
                    if topo is not None and abs(w["top"] - topo) > 3:
                        linhas.append(" ".join(x["text"] for x in sorted(atual, key=lambda x: x["x0"])))
                        atual = []
                    if not atual:
                        topo = w["top"]
                    atual.append(w)
                if atual:
                    linhas.append(" ".join(x["text"] for x in sorted(atual, key=lambda x: x["x0"])))
                linhas.append("<<PAGINA>>")
    else:
        try:
            from pypdf import PdfReader
        except ImportError:
            raise DependenciaFaltando("Instale o pdfplumber: pip install pdfplumber")
        for pg in PdfReader(caminho).pages:
            try:
                txt = pg.extract_text(extraction_mode="layout")
            except TypeError:
                txt = pg.extract_text()
            linhas += (txt or "").splitlines() + ["<<PAGINA>>"]
    return [re.sub(r"\s+", " ", l).strip() for l in linhas if l.strip()]


BANCOS = [("SICREDI", "Sicredi"), ("BANRISUL", "Banrisul"), ("ITAU", "Itaú"), ("ITAÚ", "Itaú"), ("BRADESCO", "Bradesco"),
          ("BANCO DO BRASIL", "Banco do Brasil"), ("CAIXA ECON", "Caixa"), ("SANTANDER", "Santander"), ("CRESOL", "Cresol"),
          ("SICOOB", "Sicoob"), ("UNIPRIME", "Uniprime"), ("BANCO INTER", "Inter"), ("NU PAGAMENTOS", "Nubank"), ("C6 BANK", "C6")]
_DATA = r"(\d{2}/\d{2}(?:/\d{2,4})?)"
_VALOR = r"(?:(?<![\d,])(-)\s?)?(?:R\$\s?)?(\d{1,3}(?:\.\d{3})*,\d{2})(\s?-)?(?:\s?([CD])\b)?"
_RX_FIM_VALOR = re.compile(r"\s*" + _VALOR + r"\s*$")
_PARAR = re.compile(r"LAN[CÇ]AMENTOS FUTUROS|LAN[CÇ]AMENTOS A VENCER|PROGRAMADOS|SALDO DE INVESTIMENTOS", re.I)
_CABECALHO = re.compile(r"^(DATA|P[AÁ]GINA|EXTRATO|ASSOCIADO|COOPERATIVA|AG[EÊ]NCIA|CONTA|PER[IÍ]ODO|OUVIDORIA|SAC|TOTAL|"
                        r"<<PAGINA>>|DESCRI[CÇ][AÃ]O|HIST[OÓ]RICO|VALOR|SALDO \(R\$\)|CLIENTE|NOME|CNPJ|CPF|EMITIDO|LIMITE)", re.I)
_SALDO = re.compile(r"^SALDO\b|\bSALDO (ANTERIOR|DO DIA|FINAL|EM|INICIAL|DISPON)", re.I)


def _valores_no_fim(linha):
    """Retira até dois valores do fim da linha. Devolve (resto, [(valor, sinal_explicito)])."""
    vals = []
    while len(vals) < 2:
        m = _RX_FIM_VALOR.search(linha)
        if not m:
            break
        menos = bool(m.group(1) or m.group(3)) or m.group(4) == "D"
        explicito = bool(m.group(1) or m.group(3) or m.group(4))
        v = num_br(m.group(2))
        vals.insert(0, (-v if menos else v, explicito))
        linha = linha[:m.start()].rstrip()
    return linha, vals


def ler_extrato_linhas(linhas):
    """Lê extratos em PDF de layout "data · descrição · valor · [saldo]" (Sicredi e a maioria dos bancos)."""
    ex = Extrato(banco="", conta="", titular="", periodo="", saldo_inicial=None, saldo_final=None, txs=[])
    texto = " ".join(linhas).upper()
    ex["banco"] = next((nome for chave_, nome in BANCOS if chave_ in texto), "Extrato PDF")
    ano = None
    ultima_data, ultimo, pendente = None, None, ""
    for l in linhas:
        if _PARAR.search(l):
            break
        if m := re.search(r"(?:Associado|Cliente|Titular|Nome)\s*:\s*(.+)", l, re.I):
            ex["titular"] = ex["titular"] or m.group(1).strip()
        if m := re.search(r"Conta(?: Corrente)?\s*:?\s*([\d.]+-[\dXx])", l, re.I):
            ex["conta"] = ex["conta"] or m.group(1)
        if m := re.search(r"(\d\d/\d\d/\d{4})\s*(?:a|at[eé]|-)\s*(\d\d/\d\d/\d{4})", l, re.I):
            if not ex["periodo"]:
                ex["periodo"] = f"{m.group(1)} a {m.group(2)}"
                ano = m.group(2)[-4:]
            continue
        if _SALDO.search(l):
            resto, vals = _valores_no_fim(l)
            if vals:
                s_ = vals[-1][0]
                if re.search(r"ANTERIOR|INICIAL", l, re.I) and ex["saldo_inicial"] is None and not ex["txs"]:
                    ex["saldo_inicial"] = s_
                elif ex["txs"]:
                    ex["saldo_final"] = s_
                    ex["txs"][-1].setdefault("saldo_dia", s_)
            ultimo = None
            continue
        md = re.match(_DATA + r"\s+(.*)$", l)
        corpo = md.group(2) if md else l
        desc, vals = _valores_no_fim(corpo)
        if md:
            d = md.group(1)
            if len(d) == 5:
                d += "/" + (ano or "")
            elif len(d) == 8:
                d = d[:6] + "20" + d[6:]
            ultima_data = d
        if vals and (md or (ultima_data and desc and not _CABECALHO.match(desc))):
            if not desc:
                continue
            if pendente and not md:
                desc = pendente + " " + desc
            pendente = ""
            t = {"data": ultima_data, "desc": desc, "valor": vals[0][0], "saldo": vals[1][0] if len(vals) > 1 else None,
                 "_explicito": vals[0][1]}
            ex["txs"].append(t)
            ultimo = t
        elif md and not vals and desc:
            pendente = desc  # data e descrição numa linha, valor na seguinte
            ultimo = None
        elif ultimo is not None and not md and not vals and not _CABECALHO.match(l) and len(l) <= 70:
            ultimo["desc"] += " " + l  # descrição quebrada em duas linhas
            ultimo = None
        else:
            ultimo = None
    _acertar_sinais(ex)
    for t in ex["txs"]:
        t.pop("_explicito", None)
        t.pop("saldo_dia", None)
    return ex


def _acertar_sinais(ex):
    """Usa a sequência de saldos para corrigir débitos impressos sem sinal."""
    txs = ex["txs"]
    if not txs:
        return
    anterior = ex["saldo_inicial"]
    if anterior is None and txs[0]["saldo"] is not None:
        v = txs[0]["valor"]
        anterior = round(txs[0]["saldo"] - v, 2) if txs[0]["_explicito"] else None
    for t in txs:
        if t["saldo"] is not None and anterior is not None:
            if abs(anterior + t["valor"] - t["saldo"]) > 0.009 and abs(anterior - t["valor"] - t["saldo"]) <= 0.009:
                t["valor"] = -t["valor"]
        anterior = t["saldo"] if t["saldo"] is not None else (anterior + t["valor"] if anterior is not None else None)
    if ex["saldo_inicial"] is None and txs[0]["saldo"] is not None:
        ex["saldo_inicial"] = round(txs[0]["saldo"] - txs[0]["valor"], 2)
    ultimo_saldo = next((t["saldo"] for t in reversed(txs) if t["saldo"] is not None), None)
    if ultimo_saldo is not None:
        ex["saldo_final"] = ultimo_saldo
    elif ex["saldo_final"] is None and ex["saldo_inicial"] is not None:
        ex["saldo_final"] = round(ex["saldo_inicial"] + sum(t["valor"] for t in txs), 2)


def ler_ofx(texto):
    ex = Extrato(banco="OFX", conta="", titular="", periodo="", saldo_inicial=None, saldo_final=None, txs=[])

    def tag(b, n):
        m = re.search(r"<" + n + r">([^<\r\n]*)", b, re.I)
        return m.group(1).strip() if m else ""

    dt = lambda d: f"{d[6:8]}/{d[4:6]}/{d[0:4]}"
    for b in re.split(r"<STMTTRN>", texto, flags=re.I)[1:]:
        d, v = tag(b, "DTPOSTED"), tag(b, "TRNAMT").replace(",", ".")
        try:
            v = float(v)
        except ValueError:
            continue
        if not d:
            continue
        desc = " ".join(x for x in (tag(b, "NAME"), tag(b, "MEMO")) if x) or tag(b, "TRNTYPE")
        ex["txs"].append({"data": dt(d), "desc": desc, "valor": v, "saldo": None})
    if m := re.search(r"<LEDGERBAL>[\s\S]*?<BALAMT>([^<\r\n]+)", texto, re.I):
        ex["saldo_final"] = float(m.group(1).replace(",", "."))
        ex["saldo_inicial"] = round(ex["saldo_final"] - sum(t["valor"] for t in ex["txs"]), 2)
    ex["conta"] = tag(texto, "ACCTID")
    codigos = {"748": "Sicredi", "041": "Banrisul", "41": "Banrisul", "133": "Cresol", "084": "Uniprime", "84": "Uniprime",
               "099": "Uniprime", "99": "Uniprime", "756": "Sicoob", "001": "Banco do Brasil", "104": "Caixa"}
    org = (tag(texto, "ORG") + " " + tag(texto, "FID")).upper()
    ex["banco"] = codigos.get(tag(texto, "BANKID").lstrip("0").rjust(3, "0"), codigos.get(tag(texto, "BANKID"), "")) or \
        next((nome for chave_, nome in BANCOS if chave_ in org), "OFX")
    ini, fim = tag(texto, "DTSTART"), tag(texto, "DTEND")
    if ini and fim:
        ex["periodo"] = f"{dt(ini)} a {dt(fim)}"
    return ex


def ler_arquivo(caminho):
    if caminho.lower().endswith(".ofx"):
        with open(caminho, "rb") as f:
            bruto = f.read()
        try:
            texto = bruto.decode("utf-8")
        except UnicodeDecodeError:
            texto = bruto.decode("latin-1")
        ex = ler_ofx(texto)
    else:
        ex = ler_extrato_linhas(_linhas_pdf(caminho))
    ex["arquivo"] = os.path.basename(caminho)
    if not ex["txs"] and caminho.lower().endswith(".pdf"):
        try:
            texto = " ".join(_linhas_pdf(caminho)[:80]).upper()
        except Exception:
            texto = ""
        if re.search(r"RELA[CÇ][AÃ]O DE RECEBIMENTOS|RELAT[OÓ]RIO DE HONOR|HONOR[AÁ]RIOS RECEBIDOS", texto):
            ex["tipo"] = "honorarios"
    return ex


def _data_ord(d):
    m = re.match(r"(\d\d)/(\d\d)/(\d{4})", d or "")
    return (m.group(3), m.group(2), m.group(1)) if m else ("", "", "")


def saldo_final_total(extratos):
    """Soma o saldo final de cada conta (vários PDFs da mesma conta contam uma vez: vale o mais recente)."""
    por_conta = {}
    for e in extratos:
        if e.get("saldo_final") is None or not e["txs"]:
            continue
        fim = max(_data_ord(t["data"]) for t in e["txs"])
        if e["conta"] not in por_conta or fim >= por_conta[e["conta"]][0]:
            por_conta[e["conta"]] = (fim, e["saldo_final"])
    return round(sum(v for _, v in por_conta.values()), 2)


def confere(ex):
    """True/False se fecha com o saldo do banco; None se não há saldo."""
    if ex["saldo_inicial"] is None or ex["saldo_final"] is None:
        return None
    return abs(ex["saldo_inicial"] + sum(t["valor"] for t in ex["txs"]) - ex["saldo_final"]) < 0.01


# ---------------------------------------------------------------- classificação
def classificar(txs, regras, correcoes, categorias=None):
    mapa = mapa_categorias(categorias)
    out = [dict(t, k=chave(t)) for t in txs]
    # estorno/devolução pareado com débito de mesmo valor no mesmo dia
    for c in out:
        if c["valor"] <= 0 or c.get("par") or not re.search(r"DEVOLUCAO|ESTORNO|^EST ", c["desc"], re.I) or "CESTA" in c["desc"].upper():
            continue
        for d in out:
            if d is not c and not d.get("par") and d["data"] == c["data"] and abs(d["valor"] + c["valor"]) < 0.005:
                for x in (c, d):
                    x.update(par=True, cat="neu", sub="Estornos", origem="auto")
                break
    for t in out:
        man = correcoes.get(t["k"])
        if man:
            t.update(cat=man["c"], sub=man.get("n") or "Ajuste manual", origem="manual")
            continue
        if t.get("par"):
            continue
        for r in regras:
            if regra_combina(r, t):
                t.update(cat=r["c"], sub=r["n"] or r["t"], origem="regra")
                break
        else:
            if t["valor"] > 0:
                t.update(cat="rec", sub="Outros recebimentos", origem="sem regra")
            else:
                t.update(cat="adm", sub="Outras despesas", origem="sem regra")
    for t in out:  # resolve categoria -> grupo do DRE
        c = mapa.get(t["cat"]) or mapa["acl"]
        t.update(catid=c["id"], catnome=c["nome"], cat=c["g"])
    return out


def calcular(txs, ajustes=(), categorias=None):
    mapa = mapa_categorias(categorias)
    g = {c: {"tot": 0.0, "sub": {}, "det": {}} for c in CATS}

    def add(grupo, cat, linha, v):
        x = g[grupo]
        x["tot"] += v
        x["sub"][cat] = x["sub"].get(cat, 0.0) + v
        x["det"].setdefault(cat, {})
        x["det"][cat][linha] = x["det"][cat].get(linha, 0.0) + v

    for t in txs:
        add(t["cat"], t.get("catnome") or CATS[t["cat"]], t["sub"], t["valor"])
    for a in ajustes:
        v = abs(float(a.get("v") or 0))
        de, para = mapa.get(a.get("de")), mapa.get(a.get("para"))
        if v and de and para:
            add(de["g"], de["nome"], a.get("d") or "Ajuste", v)
            add(para["g"], para["nome"], a.get("d") or "Ajuste", -v)
    rb = g["rec"]["tot"]
    base_rec = mapa["rec"]["nome"]
    outras = sum(v for c, v in g["rec"]["sub"].items() if c != base_rec)   # certificado, abertura, encerramento...
    hon = rb - outras + g["rep"]["tot"]
    rl = hon + outras + g["imp"]["tot"]
    ro = rl + g["pes"]["tot"] + g["adm"]["tot"] + g["crt"]["tot"] + g["acl"]["tot"] + g["tar"]["tot"]
    liq = ro + g["fin"]["tot"]
    var = liq + sum(g[c]["tot"] for c in CAIXA)
    r = lambda x: round(x, 2)
    return {"g": g, "rb": r(rb), "outras": r(outras), "base_rec": base_rec, "hon": r(hon), "rl": r(rl), "ro": r(ro), "liq": r(liq), "variacao": r(var)}


def linhas_dre(d):
    """Lista de (texto, valor, tipo, cat, subitens) — tipo: t total, g grupo, f final."""
    g, L = d["g"], []

    def subs(c, desc=False):
        """[(nome, valor, filhos)]: categorias do grupo (com as linhas como filhos);
        se o grupo só tem uma categoria em uso, mostra direto as linhas."""
        ordem = lambda x: -x[1] if desc else x[1]
        cats = [(s, v) for s, v in g[c]["sub"].items() if abs(v) > 0.004]
        if len(cats) <= 1:
            linhas = [(l, v) for det in g[c]["det"].values() for l, v in det.items() if abs(v) > 0.004]
            return [(l, v, []) for l, v in sorted(linhas, key=ordem)]
        return [(s, v, sorted(((l, lv) for l, lv in g[c]["det"][s].items() if abs(lv) > 0.004), key=ordem))
                for s, v in sorted(cats, key=ordem)]

    def grp(c, rot):
        if abs(g[c]["tot"]) > 0.004 or c == "pes":
            L.append((rot, g[c]["tot"], "g", c, subs(c)))

    L.append(("Receita bruta recebida", d["rb"], "t", "rec", subs("rec", True)))
    grp("rep", "(-) Guias de clientes repassadas")
    L.append(("= Receita de honorários", d["hon"], "t", None, []))
    if abs(d.get("outras", 0)) > 0.004:
        base = d.get("base_rec")
        outs = [(c, v, sorted(((l, lv) for l, lv in g["rec"]["det"][c].items() if abs(lv) > 0.004), key=lambda x: -x[1]))
                for c, v in sorted(g["rec"]["sub"].items(), key=lambda x: -x[1]) if c != base and abs(v) > 0.004]
        L.append(("(+) Outras receitas", d["outras"], "g", "out", outs))
    grp("imp", "(-) Impostos e taxas do escritório")
    L.append(("= Receita líquida", d["rl"], "t", None, []))
    grp("pes", "(-) Funcionários")
    grp("adm", "(-) Despesas administrativas")
    grp("crt", "(-) Cartão de crédito")
    grp("acl", "(-) A classificar")
    grp("tar", "(-) Tarifas bancárias")
    L.append(("= Resultado operacional", d["ro"], "t", None, []))
    grp("fin", "(-) Juros e IOF")
    L.append(("= Resultado líquido do mês", d["liq"], "f", None, []))
    return L


def linhas_caixa(d):
    g = d["g"]
    L = [("Resultado líquido", d["liq"], "t")]
    for c in ["ret", "apo", "amo", "inv", "tra"]:
        if abs(g[c]["tot"]) > 0.004:
            L.append((("(-) " if g[c]["tot"] < 0 else "(+) ") + CATS[c], g[c]["tot"], "s"))
    L.append(("= Variação do saldo", d["variacao"], "t"))
    return L


def observacoes(d, txs, ajustes=()):
    g = d["g"]
    ret = -(g["ret"]["tot"] + g["apo"]["tot"])
    n = [f"Funcionários: {pct(-g['pes']['tot'], d['hon'])} dos honorários. Administrativas: {pct(-g['adm']['tot'], d['hon'])}."]
    if d["liq"] > 0:
        n.append(f"Retiradas líquidas do sócio: R$ {brl(ret, False)} ({pct(ret, d['liq'])} do resultado).")
    else:
        n.append("Resultado negativo no mês.")
    if abs(g["acl"]["tot"]) > 0.004:
        n.append(f"Valores ainda \"a classificar\": R$ {brl(g['acl']['tot'], False)}.")
    sem = sum(1 for t in txs if t["origem"] == "sem regra")
    if sem:
        n.append(f"{sem} lançamento(s) classificados pela regra padrão (sem regra própria).")
    aj = [a for a in ajustes if float(a.get("v") or 0)]
    if aj:
        n.append("Ajustes de composição: " + "; ".join(f"{a.get('d') or 'ajuste'} R$ {brl(float(a['v']), False)}" for a in aj) + ".")
    return n


# ---------------------------------------------------------------- configuração
def pasta_config():
    base = os.environ.get("APPDATA") or os.path.join(os.path.expanduser("~"), ".config")
    p = os.path.join(base, "DRE-RS")
    os.makedirs(p, exist_ok=True)
    return p


BANCO_DANIFICADO = None   # se o banco estava danificado ao abrir: caminho da cópia separada


def _gravar_json(arq, obj, indent=None):
    """Grava o arquivo .json de forma segura: arquivo temporário + gravação no disco + troca."""
    tmp = arq + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False, indent=indent)
        f.flush()
        os.fsync(f.fileno())
    os.replace(tmp, arq)


def _ler_json(arq):
    try:
        with open(arq, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return None


def iniciar_banco():
    """Abre o banco; se estiver danificado separa e remonta; traz para dentro dele os .json antigos."""
    global BANCO_DANIFICADO
    import banco
    BANCO_DANIFICADO = banco.separar_corrompido()
    tem = set(banco.chaves())
    if "config" not in tem:
        c = _ler_json(os.path.join(pasta_config(), "config.json"))
        if isinstance(c, dict):
            banco.gravar("config", c)
    for nome in os.listdir(pasta_meses()):
        if nome.endswith(".json") and f"mes:{nome[:-5]}" not in tem:
            d = _ler_json(os.path.join(pasta_meses(), nome))
            if isinstance(d, dict):
                banco.gravar(f"mes:{nome[:-5]}", d)


def carregar_config():
    import banco
    iniciar_banco()
    cfg = {"regras": deepcopy(REGRAS_PADRAO), "correcoes": {}, "ajustes": {}, "categorias": deepcopy(CATEGORIAS_PADRAO)}
    c = banco.ler("config") or _ler_json(os.path.join(pasta_config(), "config.json"))
    if isinstance(c, dict):
        for k, v in c.items():   # demais dados do app (livro caixa, cartão, contagem, confronto...)
            if k not in cfg:
                cfg[k] = v
        if isinstance(c.get("regras"), list):
            cfg.update(regras=c["regras"], correcoes=c.get("correcoes", {}), ajustes=c.get("ajustes", {}))
        if isinstance(c.get("categorias"), list):
            cfg["categorias"] = c["categorias"]
    ids = {c["id"] for c in cfg["categorias"]}
    for c in CATEGORIAS_EXTRAS:  # receitas que não são honorários
        if c["id"] not in ids:
            cfg["categorias"].append(dict(c))
    tem = {r.get("id") for r in cfg["regras"]}
    faltam = [dict(r) for r in REGRAS_VALOR if r["id"] not in tem]
    if faltam:  # coloca antes da primeira regra de recebimento PIX/cobrança
        pos = next((i for i, r in enumerate(cfg["regras"]) if r.get("t") in ("LIQ.COBRANCA", "RECEBIMENTO PIX")), 0)
        cfg["regras"][pos:pos] = faltam
    for r in cfg["regras"]:  # a fatura do cartão tem grupo próprio no DRE
        if r.get("t") == "DEB.CTA.FATURA" and r.get("c") == "adm":
            r["c"] = "crt"
    for c in cfg["categorias"]:  # a categoria de base das receitas é a de honorários
        if c["id"] == "rec" and c["nome"] == CATS["rec"]:
            c["nome"] = "Honorários"
    for c in cfg["categorias"]:  # o grupo de pessoal sempre se chama "Funcionários"
        if c["id"] == "pes" and c["nome"] in ("Despesas com pessoal", "Pessoal"):
            c["nome"] = "Funcionários"
    cfg["categorias"] = list(mapa_categorias(cfg["categorias"]).values())
    return cfg


def salvar_config(cfg):
    """Grava no banco de dados (com histórico) e também no config.json (cópia em texto)."""
    import banco
    erro = None
    try:
        banco.gravar("config", cfg)
    except Exception as e:
        erro = e
    try:
        _gravar_json(os.path.join(pasta_config(), "config.json"), cfg, indent=1)
    except OSError as e:
        if erro:
            raise OSError(f"{erro} / {e}")


def mes_ref(periodo):
    m = re.search(r"\d\d/(\d\d)/(\d{4})", periodo or "")
    return f"{m.group(1)}/{m.group(2)}" if m else ""


# ---------------------------------------------------------------- meses salvos
MESES_PT = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho", "Agosto",
            "Setembro", "Outubro", "Novembro", "Dezembro"]


def pasta_meses():
    p = os.path.join(pasta_config(), "meses")
    os.makedirs(p, exist_ok=True)
    return p


def mes_dos_extratos(extratos):
    """Mês predominante nas datas dos lançamentos -> ("2026-11", "Novembro 2026")."""
    cont = {}
    for e in extratos:
        for t in e["txs"]:
            m = re.match(r"\d\d/(\d\d)/(\d{4})", t.get("data") or "")
            if m:
                k = f"{m.group(2)}-{m.group(1)}"
                cont[k] = cont.get(k, 0) + 1
    if not cont:
        return None, None
    k = max(cont, key=cont.get)
    return k, f"{MESES_PT[int(k[5:]) - 1]} {k[:4]}"


def salvar_mes(chave, nome, extratos, resumo, checks=()):
    import datetime
    dados = {"chave": chave, "nome": nome, "salvo_em": datetime.datetime.now().strftime("%d/%m/%Y %H:%M"),
             "extratos": [dict(e) for e in extratos], "resumo": resumo, "checks": list(checks)}
    import banco
    dados = json.loads(json.dumps(dados, ensure_ascii=False))
    banco.gravar(f"mes:{chave}", dados)                                  # banco de dados (com histórico)
    _gravar_json(os.path.join(pasta_meses(), f"{chave}.json"), dados)   # cópia em texto
    return dados


def listar_meses():
    import banco
    out = []
    for k in sorted(banco.chaves("mes:"), reverse=True):
        d = banco.ler(k)
        if isinstance(d, dict):
            d = dict(d)
            d.pop("extratos", None)
            out.append(d)
    return out


def carregar_mes(chave):
    import banco
    d = banco.ler(f"mes:{chave}") or _ler_json(os.path.join(pasta_meses(), f"{chave}.json"))
    if not isinstance(d, dict):
        raise ValueError(f"mês {chave} não encontrado")
    d["extratos"] = [Extrato(e) for e in d.get("extratos", [])]
    return d


def excluir_mes(chave):
    """Sai da lista de meses, mas continua guardado no histórico do banco (pode ser recuperado)."""
    import banco
    banco.apagar(f"mes:{chave}")
    arq = os.path.join(pasta_meses(), f"{chave}.json")
    if os.path.exists(arq):
        os.remove(arq)


# ---------------------------------------------------------------- receitas por cliente
def _fmt_doc(d):
    if len(d) == 14:
        return f"{d[:2]}.{d[2:5]}.{d[5:8]}/{d[8:12]}-{d[12:]}"
    if len(d) == 11:
        return f"{d[:3]}.{d[3:6]}.{d[6:9]}-{d[9:]}"
    return d


def cliente_de(t):
    """Identifica quem pagou: (chave, nome, documento). Boletos de cobrança vêm em lote, sem o cliente."""
    desc = re.sub(r"\s+(PIX_\w+|CX\d+|COB\d+|SI\d+|[A-Z]{2,4}\d{3,})$", "", t["desc"].strip())  # código do documento
    m = re.search(r"(?:RECEBIMENTO PIX|PIX RECEBIDO|TED RECEBIDA|TRANSF(?:ERENCIA)? RECEBIDA|DOC RECEBIDO)\s+(\d{11,14})\s+(.+)", desc, re.I)
    if m:
        doc = m.group(1)
        nome = re.sub(r"^[\d.]+\s+", "", m.group(2)).strip()  # MEI: "67.707.105 KAUE L" -> "KAUE L"
        return doc, nome.title(), _fmt_doc(doc)
    if re.search(r"COBRANCA|BOLETO", desc, re.I):
        return "_boletos", "Boletos (cobrança) – lote sem nome do cliente", ""
    m = re.search(r"(\d{11,14})\s+(.+)", desc)
    if m:
        return m.group(1), m.group(2).strip().title(), _fmt_doc(m.group(1))
    return "_outros", "Outros recebimentos", ""


def receitas_por_cliente(txs):
    """Entradas da categoria de receita agrupadas por cliente, do maior para o menor."""
    g = {}
    for t in txs:
        if t.get("catid", t["cat"]) != "rec" or t["valor"] <= 0:
            continue
        k, nome, doc = cliente_de(t)
        x = g.setdefault(k, {"nome": nome, "doc": doc, "qtd": 0, "total": 0.0})
        x["qtd"] += 1
        x["total"] += t["valor"]
        if len(nome) > len(x["nome"]):
            x["nome"] = nome
    return sorted(g.values(), key=lambda x: (x["doc"] == "", -x["total"]))


# ---------------------------------------------------------------- extrato do cartão de crédito
CARTAO_CATS_PADRAO = ["Combustível", "Alimentação", "Mercado", "Software e assinaturas", "Compras online",
                      "Material de escritório", "Transporte e viagens", "Farmácia e saúde", "Telefonia e internet",
                      "Tarifas e anuidade", "Outros"]
_CARTAO_PALAVRAS = [
    ("Combustível", r"POSTO|COMBUST|SHELL|IPIRANGA|PETROBRAS|\bBR\b|AUTO ?POSTO"),
    ("Alimentação", r"RESTAUR|LANCH|PIZZ|IFOOD|BURGER|CAFE|PADARIA|CHURRAS|BAR |SORVET|DELIVERY|MCDONALD"),
    ("Software e assinaturas", r"GOOGLE|MICROSOFT|ADOBE|CANVA|APPLE|SPOTIFY|NETFLIX|AMAZON PRIME|DROPBOX|OPENAI|ANTHROPIC|CLAUDE|ZOOM|NOTION|DOMINIO|THOMSON"),
    ("Compras online", r"MERCADO ?LIVRE|MERCADOLIVRE|SHOPEE|AMAZON|MAGALU|MAGAZINE|ALIEXPRESS|SHEIN|AMERICANAS|KABUM"),
    ("Mercado", r"MERCADO|SUPERMERC|ATACAD|ASSAI|ZAFFARI|BIG |CARREFOUR|COMERCIAL"),
    ("Material de escritório", r"PAPEL|KALUNGA|LIVRAR|INFORMATICA|ESCRITORIO"),
    ("Transporte e viagens", r"UBER|\b99\b|TAXI|LATAM|GOL |AZUL|HOTEL|BOOKING|AIRBNB|ESTACION|PEDAGIO|SEM PARAR|CONECTCAR"),
    ("Farmácia e saúde", r"FARMA|DROGA|PANVEL|RAIA|HOSPITAL|CLINICA|LABORAT"),
    ("Telefonia e internet", r"CLARO|VIVO|TIM |OI |NET |INTERNET|TELECOM"),
    ("Tarifas e anuidade", r"ANUIDADE|TARIFA|IOF|JUROS|ENCARGO|MULTA"),
]
_CARTAO_IGNORAR = re.compile(r"PAGAMENTO|PAGTO|SALDO|TOTAL DA FATURA|TOTAL|CREDITO DE PAGAMENTO|LIMITE", re.I)


def ler_cartao(caminho):
    """Lê o extrato/fatura do cartão (PDF, OFX). Devolve lista de gastos {data, desc, v} (v negativo = gasto)."""
    if caminho.lower().endswith(".ofx"):
        with open(caminho, "rb") as f:
            bruto = f.read()
        try:
            texto = bruto.decode("utf-8")
        except UnicodeDecodeError:
            texto = bruto.decode("latin-1")
        txs = ler_ofx(texto)["txs"]
        itens = [{"data": t["data"], "desc": t["desc"], "v": t["valor"]} for t in txs]
    else:
        ex = ler_extrato_linhas(_linhas_pdf(caminho))
        # na fatura, valor sem sinal é compra (gasto) e valor negativo é estorno/crédito
        itens = [{"data": t["data"], "desc": t["desc"], "v": -t["valor"]} for t in ex["txs"]]
    return [i for i in itens if not _CARTAO_IGNORAR.search(i["desc"]) and abs(i["v"]) > 0.004]


# categoria do cartão -> grupo do DRE onde o gasto entra (o resto vai para Despesas administrativas)
CARTAO_GRUPOS = {"Tarifas e anuidade": "tar"}


def grupo_cartao(cat):
    return CARTAO_GRUPOS.get(cat, "adm")


def chave_cartao(desc):
    """Trecho da descrição usado para lembrar a categoria (2 primeiras palavras, sem números de parcela)."""
    d = re.sub(r"\d+/\d+|\d{2,}|[*#\-]", " ", desc.upper())
    return " ".join(d.split()[:2])


def categorizar_cartao(item, aprendidas):
    k = chave_cartao(item["desc"])
    if k in aprendidas:
        return aprendidas[k]
    D = item["desc"].upper()
    for cat, rx in _CARTAO_PALAVRAS:
        if re.search(rx, D):
            return cat
    return "Outros"


# ---------------------------------------------------------------- confrontamento de honorários
CONFRONTO_PADRAO = [
    {"nome": "Vilson Remor", "id": "VILSON REMOR"},
    {"nome": "Cerineu Araldi", "id": "CERINEU ARALDI"},
    {"nome": "Condomínio Rural Sul Grãos", "id": "SUL GRAOS|CONDOMINIO RURAL"},
    {"nome": "Vanzo", "id": "VANZO"},
    {"nome": "Santi", "id": "SANTI"},
    {"nome": "Marco Sana", "id": "MARCO SANA"},
]


def _sem_acento(t):
    import unicodedata
    return "".join(c for c in unicodedata.normalize("NFD", t) if unicodedata.category(c) != "Mn").upper()


def confronto_combina(ident, desc):
    """O cliente é reconhecido pelo nome/CPF/CNPJ (palavras inteiras; várias opções separadas por |)."""
    D = _sem_acento(desc)
    for p in (ident or "").split("|"):
        p = _sem_acento(p.strip())
        if p and re.search(r"(?<![A-Z0-9])" + re.escape(p) + r"(?![A-Z0-9])", D):
            return True
    return False
