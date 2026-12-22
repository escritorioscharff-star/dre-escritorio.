"""Geração do DRE em PDF (marca do escritório) e em Excel."""
import os
import sys

import nucleo as n

PRETO, DOURADO, BRANCO = "#211915", "#CBB04E", "#FFFFFF"
DOURADO_CLARO, CINZA = "#F5EFD9", "#D9D4CF"
RODAPE = "Ricardo Scharff Assessoria Contábil – CRC/RS 069487"


def asset(nome):
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    if nome.startswith("Inter-"):                       # as fontes ficam na pasta "fontes"
        p = os.path.join(base, "fontes", nome)
        if os.path.exists(p):
            return p
    return os.path.join(base, "assets", nome)


def registrar_inter():
    """Todos os PDFs do app usam só a fonte Inter (Light = Regular, Regular = Medium, Black = Bold)."""
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    for nome, arq in (("Light", "Regular"), ("Regular", "Medium"), ("Black", "Bold")):
        if f"Inter-{nome}" not in pdfmetrics.getRegisteredFontNames():
            pdfmetrics.registerFont(TTFont(f"Inter-{nome}", asset(f"Inter-{arq}.ttf")))
    from reportlab import rl_config
    rl_config.canvas_basefontname = "Inter-Light"   # nem a fonte padrão do PDF fica fora da Inter
    from reportlab.platypus.tables import CellStyle
    CellStyle.fontname = "Inter-Light"


def _cabecalho(extratos):
    periodo = next((e["periodo"] for e in extratos if e["periodo"]), "")
    contas = " | ".join(((e["titular"] + " · ") if e["titular"] else "") + f"{e['banco']} {e['conta']}" for e in extratos)
    return periodo, contas


# ---------------------------------------------------------------- PDF
def gerar_pdf(caminho, extratos, txs, d, ajustes=()):
    from reportlab.lib.colors import HexColor
    from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY, TA_RIGHT
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import cm
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.platypus import KeepTogether, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    registrar_inter()
    P, D, B, DC = HexColor(PRETO), HexColor(DOURADO), HexColor(BRANCO), HexColor(DOURADO_CLARO)
    st = lambda nome, f, tam, cor=P, **k: ParagraphStyle(nome, fontName=f"Inter-{f}", fontSize=tam, leading=tam * 1.3, textColor=cor, **k)
    titulo, sub = st("t", "Black", 20, spaceAfter=4), st("s", "Regular", 10.5, spaceAfter=12)
    secao = st("se", "Black", 12.5, D, spaceBefore=12, spaceAfter=6)
    corpo = st("c", "Light", 10, alignment=TA_JUSTIFY, spaceAfter=5)
    cel, celb, celi = st("cel", "Light", 9.3), st("celb", "Black", 9.3), st("celi", "Light", 8.6, leftIndent=12)
    num, numb, numi = st("n", "Light", 9.3, alignment=TA_RIGHT), st("nb", "Black", 9.3, alignment=TA_RIGHT), st("ni", "Light", 8.6, alignment=TA_RIGHT)
    cab, cabn = st("cab", "Regular", 9.3, B), st("cabn", "Regular", 9.3, B, alignment=TA_RIGHT)

    def moldura(cv, doc):
        W, H = doc.pagesize
        cv.saveState()
        alt = 1.55 * cm
        cv.drawImage(asset("logo-completo-fundo-branco.png"), doc.leftMargin, H - 0.9 * cm - alt,
                     width=alt * 1600 / 993, height=alt, mask="auto")
        cv.setStrokeColor(D)
        cv.setLineWidth(1.2)
        y = H - 0.9 * cm - alt - 0.35 * cm
        cv.line(doc.leftMargin, y, W - doc.rightMargin, y)
        cv.setLineWidth(0.6)
        cv.line(doc.leftMargin, 1.55 * cm, W - doc.rightMargin, 1.55 * cm)
        cv.setFont("Inter-Light", 8)
        cv.setFillColor(P)
        cv.drawString(doc.leftMargin, 1.05 * cm, RODAPE)
        cv.drawRightString(W - doc.rightMargin, 1.05 * cm, f"Página {doc.page}")
        cv.restoreState()

    periodo, contas = _cabecalho(extratos)
    saldo_f = n.saldo_final_total(extratos)
    story = [Paragraph(f"DRE Gerencial – {n.mes_ref(periodo) or periodo}", titulo),
             Paragraph(f"Regime de caixa · {contas} · {periodo}", sub)]

    big = st("big", "Black", 15, D, alignment=TA_CENTER)
    lab = st("lab", "Regular", 8, B, alignment=TA_CENTER)
    tiles = [(f"R$ {n.brl(d['hon'], False)}", "Receita de honorários"),
             (("- " if d["liq"] < 0 else "") + f"R$ {n.brl(d['liq'], False)}", "Resultado líquido"),
             (n.pct(d["liq"], d["hon"]), "Margem líquida"),
             (f"R$ {n.brl(saldo_f, False)}", "Saldo final no banco")]
    t = Table([[Paragraph(a, big) for a, _ in tiles], [Paragraph(b, lab) for _, b in tiles]], colWidths=[4.15 * cm] * 4)
    t.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, -1), P), ("TOPPADDING", (0, 0), (-1, 0), 10),
                           ("BOTTOMPADDING", (0, 1), (-1, 1), 10), ("LINEAFTER", (0, 0), (-2, -1), 0.6, D)]))
    story += [t, Spacer(1, 8), Paragraph("1. Demonstração do resultado", secao)]

    def tabela(linhas, com_pct=True):
        hdr = [Paragraph("Conta", cab), Paragraph("R$", cabn)] + ([Paragraph("% hon.", cabn)] if com_pct else [])
        data, sty = [hdr], [("BACKGROUND", (0, 0), (-1, 0), P), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                            ("TOPPADDING", (0, 0), (-1, -1), 4), ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                            ("LINEBELOW", (0, -1), (-1, -1), 1.2, D)]
        for i, (txt, v, tipo) in enumerate(linhas, start=1):
            tot = tipo in ("t", "f")
            if tipo == "i":
                row = [Paragraph(txt, celi), Paragraph(n.brl(v), numi)]
                sty += [("TOPPADDING", (0, i), (-1, i), 1), ("BOTTOMPADDING", (0, i), (-1, i), 1)]
            else:
                row = [Paragraph(txt, celb if tot else cel), Paragraph(n.brl(v), numb if tot else num)]
            if tot:
                sty += [("BACKGROUND", (0, i), (-1, i), DC), ("LINEABOVE", (0, i), (-1, i), 0.8, D)]
            if com_pct:
                row.append(Paragraph(n.pct(v, d["hon"]), numb if tot else (numi if tipo == "i" else num)))
            data.append(row)
        tb = Table(data, colWidths=[11.2 * cm, 3.4 * cm, 2.0 * cm] if com_pct else [13.2 * cm, 3.4 * cm], repeatRows=1)
        tb.setStyle(TableStyle(sty))
        return tb

    linhas = []
    for txt, v, tipo, cat, subs in n.linhas_dre(d):
        linhas.append((txt, v, "s" if tipo == "g" else tipo))
        if tipo == "g":
            for s, sv, _ in subs[:6]:
                linhas.append((s, sv, "i"))
            if len(subs) > 6:
                linhas.append((f"Outras {len(subs) - 6} linhas", sum(x[1] for x in subs[6:]), "i"))
    story += [tabela(linhas), Spacer(1, 3),
              Paragraph("Percentuais sobre a receita de honorários (receita bruta menos as guias de clientes, que só passam pelo caixa).", st("p", "Regular", 8))]

    cx = list(n.linhas_caixa(d))
    for e in extratos:
        if e["saldo_inicial"] is not None:
            cx.append((f"Saldo conta {e['conta']}: {n.brl(e['saldo_inicial'])} no início e {n.brl(e['saldo_final'])} no fim",
                       e["saldo_final"] - e["saldo_inicial"], "i"))
    story.append(KeepTogether([Paragraph("2. Do resultado ao caixa", secao), tabela(cx, com_pct=False)]))
    story.append(Paragraph("3. Observações", secao))
    for o in n.observacoes(d, txs, ajustes):
        story.append(Paragraph("- " + o, corpo))

    doc = SimpleDocTemplate(caminho, pagesize=A4, leftMargin=2.2 * cm, rightMargin=2.2 * cm, topMargin=3.4 * cm,
                            bottomMargin=2.3 * cm, title=f"DRE Gerencial – {n.mes_ref(periodo)}", author=RODAPE)
    doc.build(story, onFirstPage=moldura, onLaterPages=moldura)


# ---------------------------------------------------------------- PDF da folha de guias (aba Pagamentos)
def gerar_pdf_pagamentos(caminho, data, folha, notas):
    """Folha das guias de uma data de vencimento, no mesmo arranjo da planilha (A4 retrato, para imprimir):
    à esquerda as duas listas de guias (total em cima), à direita os pagamentos e o resumo."""
    from reportlab.lib.colors import HexColor
    from reportlab.lib.enums import TA_RIGHT
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import cm
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    registrar_inter()
    P, D, B, DC, CZ = HexColor(PRETO), HexColor(DOURADO), HexColor(BRANCO), HexColor(DOURADO_CLARO), HexColor(CINZA)
    st = lambda nome, f, tam, cor=P, **k: ParagraphStyle(nome, fontName=f"Inter-{f}", fontSize=tam, leading=tam * 1.25, textColor=cor, **k)
    cel, celb = st("c", "Light", 9), st("cb", "Black", 9)
    num, numb = st("n", "Light", 9, alignment=TA_RIGHT), st("nb", "Black", 9, alignment=TA_RIGHT)
    cab, cabn = st("h", "Regular", 8.5, B), st("hn", "Regular", 8.5, B, alignment=TA_RIGHT)
    rs = lambda v: f"R$ {n.brl(v, False)}" if v else "R$ –"

    def moldura(cv, doc):
        W, H = doc.pagesize
        cv.saveState()
        alt = 1.2 * cm
        topo = H - 0.8 * cm - alt
        cv.drawImage(asset("logo-completo-fundo-branco.png"), doc.leftMargin, topo, width=alt * 1600 / 993, height=alt, mask="auto")
        cv.setFont("Inter-Regular", 8.5)                     # bem pequeno, embaixo do logo
        cv.setFillColor(P)
        cv.drawString(doc.leftMargin, topo - 0.45 * cm, f"Guias com vencimento em {data}")
        cv.setStrokeColor(D)
        cv.setLineWidth(1.2)
        y = topo - 0.7 * cm
        cv.line(doc.leftMargin, y, W - doc.rightMargin, y)
        cv.setLineWidth(0.6)
        cv.line(doc.leftMargin, 1.45 * cm, W - doc.rightMargin, 1.45 * cm)
        cv.setFont("Inter-Light", 8)
        cv.drawString(doc.leftMargin, 0.95 * cm, RODAPE)
        cv.drawRightString(W - doc.rightMargin, 0.95 * cm, f"Página {doc.page}")
        cv.restoreState()

    base = [("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("TOPPADDING", (0, 0), (-1, -1), 3), ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
            ("LEFTPADDING", (0, 0), (-1, -1), 5), ("RIGHTPADDING", (0, 0), (-1, -1), 5)]
    soma = lambda lst: sum(float(x.get("v") or 0) for x in lst)

    def guias(rotulo, lst):
        """Como na planilha: linha do Total, depois Cliente | Guias."""
        t = soma(lst)
        data_ = [[Paragraph(rotulo, celb), Paragraph(rs(t), numb)], [Paragraph("Cliente", cab), Paragraph("Guias", cabn)]]
        sty = base + [("BACKGROUND", (0, 0), (-1, 0), DC), ("LINEBELOW", (0, 0), (-1, 0), 0.9, D), ("BACKGROUND", (0, 1), (-1, 1), P)]
        for i, x in enumerate(lst, start=2):
            nome = x.get("c", "") + ("  <font size=7 color='#7A6F68'>(banco)</font>" if x.get("p") == "banco" else "")
            data_.append([Paragraph(nome, cel), Paragraph(rs(float(x.get("v") or 0)), num)])
            sty.append(("LINEBELOW", (0, i), (-1, i), 0.3, CZ))
            if i % 2:
                sty.append(("BACKGROUND", (0, i), (-1, i), HexColor("#FAF8F4")))
        tb = Table(data_, colWidths=[5.6 * cm, 2.8 * cm], repeatRows=2)
        tb.setStyle(TableStyle(sty))
        return tb, t

    g1, t1 = guias("Total", folha.get("l1", []))
    g2, t2 = guias("Total", folha.get("l2", []))

    # pagamentos: Pagamentos | Valores | Qtd | Nota
    linhas = [[Paragraph(h, cabn if i else cab) for i, h in enumerate(("Pagamentos", "Valores", "Qtd", "Nota"))]]
    tp = 0.0
    for nt in notas:
        q = int(folha.get("notas", {}).get(str(nt)) or 0)
        tp += nt * q
        linhas.append([Paragraph("Dinheiro", cel), Paragraph(rs(nt * q), num), Paragraph(str(q) if q else "", num), Paragraph(f"R$ {nt},00", num)])
    for x in folha.get("out", []):
        v = float(x.get("v") or 0)
        tp += v
        rot = ("Cheque – " if x.get("t") == "cheque" else "") + x.get("c", "")
        linhas.append([Paragraph(rot, cel), Paragraph(rs(v), num), "", ""])
    sty = base + [("BACKGROUND", (0, 0), (-1, 0), P)]
    for i in range(1, len(linhas)):
        sty.append(("LINEBELOW", (0, i), (-1, i), 0.3, CZ))
        if i % 2 == 0:
            sty.append(("BACKGROUND", (0, i), (-1, i), HexColor("#FAF8F4")))
    pg = Table(linhas, colWidths=[2.9 * cm, 2.4 * cm, 1.1 * cm, 2.0 * cm], repeatRows=1)
    pg.setStyle(TableStyle(sty))

    tg = t1 + t2
    dif = tg - tp
    lot = sum(float(x.get("v") or 0) for k in ("l1", "l2") for x in folha.get(k, []) if x.get("p") != "banco")
    res = Table([[Paragraph("Pago na lotérica", cel), Paragraph(rs(lot), num)],
                 [Paragraph("Pago no banco", cel), Paragraph(rs(tg - lot), num)],
                 [Paragraph("Total Guias", celb), Paragraph(rs(tg), numb)],
                 [Paragraph("Total Pagamentos", cel), Paragraph(rs(tp), num)],
                 [Paragraph("Diferença", celb), Paragraph(("- " if dif < 0 else "") + rs(abs(dif)), numb)]],
                colWidths=[4.6 * cm, 3.8 * cm])
    res.setStyle(TableStyle(base + [("BACKGROUND", (0, 0), (-1, -1), DC), ("LINEABOVE", (0, 4), (-1, 4), 0.9, D),
                                    ("LINEBELOW", (0, 0), (-1, 0), 0.3, CZ), ("LINEBELOW", (0, 1), (-1, 1), 0.9, D),
                                    ("LINEBELOW", (0, 2), (-1, 2), 0.3, CZ)]))

    esq = Table([[g1], [Spacer(1, 10)], [g2]], colWidths=[8.4 * cm])
    dir_ = Table([[pg], [Spacer(1, 10)], [res]], colWidths=[8.4 * cm])
    for t in (esq, dir_):
        t.setStyle(TableStyle([("LEFTPADDING", (0, 0), (-1, -1), 0), ("RIGHTPADDING", (0, 0), (-1, -1), 0),
                               ("TOPPADDING", (0, 0), (-1, -1), 0), ("BOTTOMPADDING", (0, 0), (-1, -1), 0)]))
    folha_ = Table([[esq, dir_]], colWidths=[9.0 * cm, 8.4 * cm])
    folha_.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "TOP"), ("LEFTPADDING", (0, 0), (-1, -1), 0),
                                ("RIGHTPADDING", (0, 0), (-1, -1), 0), ("TOPPADDING", (0, 0), (-1, -1), 0)]))

    doc = SimpleDocTemplate(caminho, pagesize=A4, leftMargin=1.8 * cm, rightMargin=1.8 * cm, topMargin=3.1 * cm,
                            bottomMargin=2.0 * cm, title=f"Guias com vencimento em {data}", author=RODAPE)
    doc.build([folha_], onFirstPage=moldura, onLaterPages=moldura)


def gerar_pdf_loterica(caminho, data, itens, folha=None, notas=()):
    """Relatório só das guias pagas na lotérica: Cliente | Valor, com a quantidade e o total,
    e o dinheiro que vai junto (quantidade de cada cédula, cheques e outros)."""
    from reportlab.lib.colors import HexColor
    from reportlab.lib.enums import TA_RIGHT
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import cm
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    registrar_inter()
    P, D, B, DC, CZ = HexColor(PRETO), HexColor(DOURADO), HexColor(BRANCO), HexColor(DOURADO_CLARO), HexColor(CINZA)
    st = lambda nome, f, tam, cor=P, **k: ParagraphStyle(nome, fontName=f"Inter-{f}", fontSize=tam, leading=tam * 1.25, textColor=cor, **k)
    cel, celb = st("c", "Light", 10), st("cb", "Black", 10.5)
    num, numb = st("n", "Light", 10, alignment=TA_RIGHT), st("nb", "Black", 10.5, alignment=TA_RIGHT)
    cab, cabn = st("h", "Regular", 9, B), st("hn", "Regular", 9, B, alignment=TA_RIGHT)
    rs = lambda v: f"R$ {n.brl(v, False)}" if v else "R$ –"

    def moldura(cv, doc):
        W, H = doc.pagesize
        cv.saveState()
        alt = 1.2 * cm
        topo = H - 0.8 * cm - alt
        cv.drawImage(asset("logo-completo-fundo-branco.png"), doc.leftMargin, topo, width=alt * 1600 / 993, height=alt, mask="auto")
        cv.setFont("Inter-Regular", 8.5)
        cv.setFillColor(P)
        cv.drawString(doc.leftMargin, topo - 0.45 * cm, f"Pagamentos na lotérica – guias com vencimento em {data}")
        cv.setStrokeColor(D)
        cv.setLineWidth(1.2)
        y = topo - 0.7 * cm
        cv.line(doc.leftMargin, y, W - doc.rightMargin, y)
        cv.setLineWidth(0.6)
        cv.line(doc.leftMargin, 1.45 * cm, W - doc.rightMargin, 1.45 * cm)
        cv.setFont("Inter-Light", 8)
        cv.drawString(doc.leftMargin, 0.95 * cm, RODAPE)
        cv.drawRightString(W - doc.rightMargin, 0.95 * cm, f"Página {doc.page}")
        cv.restoreState()

    total = sum(float(x.get("v") or 0) for x in itens)
    linhas = [[Paragraph("Pago na lotérica", celb), Paragraph(rs(total), numb)],
              [Paragraph(f"Cliente  ({len(itens)} guia{'s' if len(itens) != 1 else ''})", cab), Paragraph("Valor", cabn)]]
    sty = [("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("TOPPADDING", (0, 0), (-1, -1), 4), ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
           ("LEFTPADDING", (0, 0), (-1, -1), 6), ("RIGHTPADDING", (0, 0), (-1, -1), 6),
           ("BACKGROUND", (0, 0), (-1, 0), DC), ("LINEBELOW", (0, 0), (-1, 0), 0.9, D), ("BACKGROUND", (0, 1), (-1, 1), P)]
    for i, x in enumerate(itens, start=2):
        linhas.append([Paragraph(x.get("c", ""), cel), Paragraph(rs(float(x.get("v") or 0)), num)])
        sty.append(("LINEBELOW", (0, i), (-1, i), 0.3, CZ))
        if i % 2:
            sty.append(("BACKGROUND", (0, i), (-1, i), HexColor("#FAF8F4")))
    k = len(linhas)
    linhas.append([Paragraph("Total pago na lotérica", celb), Paragraph(rs(total), numb)])
    sty += [("BACKGROUND", (0, k), (-1, k), DC), ("LINEABOVE", (0, k), (-1, k), 0.9, D)]
    tb = Table(linhas, colWidths=[12.4 * cm, 5.0 * cm], repeatRows=2)
    tb.setStyle(TableStyle(sty))
    partes = [tb]

    # dinheiro que vai junto: cédulas (quantidade de cada uma), cheques e outros
    folha = folha or {}
    q = {nt: int(folha.get("notas", {}).get(str(nt)) or 0) for nt in notas}
    outros = [x for x in folha.get("out", []) if float(x.get("v") or 0)]
    if any(q.values()) or outros:
        base_ = [("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("TOPPADDING", (0, 0), (-1, -1), 4),
                 ("BOTTOMPADDING", (0, 0), (-1, -1), 4), ("LEFTPADDING", (0, 0), (-1, -1), 6), ("RIGHTPADDING", (0, 0), (-1, -1), 6)]
        din = [[Paragraph("Dinheiro que vai junto", cab), Paragraph("Quantidade", cabn), Paragraph("Valor", cabn)]]
        sd = base_ + [("BACKGROUND", (0, 0), (-1, 0), P)]
        tot_din, ced = 0.0, 0
        for nt in sorted(notas, reverse=True):
            if not q[nt]:
                continue
            tot_din += nt * q[nt]
            ced += q[nt]
            din.append([Paragraph(f"Cédulas de R$ {nt},00", cel),
                        Paragraph(f"{q[nt]} cédula{'s' if q[nt] != 1 else ''}", num), Paragraph(rs(nt * q[nt]), num)])
        tot_out = 0.0
        for x in outros:
            v = float(x.get("v") or 0)
            tot_out += v
            rot = ("Cheque – " if x.get("t") == "cheque" else "") + (x.get("c") or "Outro pagamento")
            din.append([Paragraph(rot, cel), Paragraph("", num), Paragraph(rs(v), num)])
        for i in range(1, len(din)):
            sd.append(("LINEBELOW", (0, i), (-1, i), 0.3, CZ))
            if i % 2 == 0:
                sd.append(("BACKGROUND", (0, i), (-1, i), HexColor("#FAF8F4")))
        k = len(din)
        din.append([Paragraph("Total em dinheiro", cel), Paragraph(f"{ced} cédula{'s' if ced != 1 else ''}", num), Paragraph(rs(tot_din), num)])
        if outros:
            din.append([Paragraph("Cheques e outros", cel), Paragraph("", num), Paragraph(rs(tot_out), num)])
        din.append([Paragraph("Total que vai junto", celb), Paragraph("", numb), Paragraph(rs(tot_din + tot_out), numb)])
        dif = total - (tot_din + tot_out)
        din.append([Paragraph("Diferença (lotérica – total que vai junto)", cel), Paragraph("", num),
                    Paragraph(("- " if dif < 0 else "") + rs(abs(dif)), num)])
        sd += [("BACKGROUND", (0, k), (-1, -1), DC), ("LINEABOVE", (0, k), (-1, k), 0.9, D),
               ("LINEABOVE", (0, len(din) - 2), (-1, len(din) - 2), 0.9, D)]
        td = Table(din, colWidths=[9.4 * cm, 3.4 * cm, 4.6 * cm])
        td.setStyle(TableStyle(sd))
        partes += [Spacer(1, 18), td]
    doc = SimpleDocTemplate(caminho, pagesize=A4, leftMargin=1.8 * cm, rightMargin=1.8 * cm, topMargin=3.1 * cm,
                            bottomMargin=2.0 * cm, title=f"Pagamentos na lotérica {data}", author=RODAPE)
    doc.build(partes, onFirstPage=moldura, onLaterPages=moldura)


# ---------------------------------------------------------------- Excel
def gerar_excel(caminho, extratos, txs, d, ajustes=()):
    from openpyxl import Workbook
    from openpyxl.drawing.image import Image as XLImage
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    F = "Inter"
    preto, dour, claro = PatternFill("solid", fgColor="211915"), PatternFill("solid", fgColor="CBB04E"), PatternFill("solid", fgColor="F5EFD9")
    fn = lambda **k: Font(name=F, color=k.pop("color", "211915"), **k)
    linha_d = Border(top=Side("thin", color="CBB04E"))
    moeda = '#,##0.00;(#,##0.00)'
    periodo, contas = _cabecalho(extratos)
    wb = Workbook()

    ws = wb.active
    ws.title = "DRE"
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 58
    ws.column_dimensions["B"].width = 17
    ws.column_dimensions["C"].width = 10
    try:
        img = XLImage(asset("logo-completo-fundo-branco.png"))
        img.height, img.width = 60, 97
        ws.add_image(img, "A1")
    except Exception:
        pass
    ws.row_dimensions[1].height = 50
    ws["A3"] = f"DRE Gerencial – {n.mes_ref(periodo) or periodo}"
    ws["A3"].font = fn(size=16, bold=True)
    ws["A4"] = f"Regime de caixa · {contas} · {periodo}"
    ws["A4"].font = fn(size=9)
    r = 6
    for col, txt in zip("ABC", ("Conta", "R$", "% hon.")):
        c = ws[f"{col}{r}"]
        c.value, c.fill, c.font = txt, preto, fn(color="FFFFFF", bold=True)
        if col != "A":
            c.alignment = Alignment(horizontal="right")
    hon_cell = None
    for txt, v, tipo, cat, subs in n.linhas_dre(d):
        r += 1
        ws[f"A{r}"], ws[f"B{r}"] = txt, round(v, 2)
        ws[f"A{r}"].data_type = "s"
        tot = tipo in ("t", "f")
        ws[f"A{r}"].font = ws[f"B{r}"].font = ws[f"C{r}"].font = fn(bold=tot)
        if txt.startswith("= Receita de honorários"):
            hon_cell = f"$B${r}"
        if tot:
            for col in "ABC":
                ws[f"{col}{r}"].fill, ws[f"{col}{r}"].border = claro, linha_d
        rows = [r]
        if tipo == "g" or cat == "rec":
            for s, sv, filhos in subs:
                r += 1
                ws[f"A{r}"], ws[f"B{r}"] = "      " + s, round(sv, 2)
                ws[f"A{r}"].font = ws[f"B{r}"].font = ws[f"C{r}"].font = fn(size=9, color="6B605A", bold=bool(filhos))
                rows.append(r)
                for l, lv in filhos:
                    r += 1
                    ws[f"A{r}"], ws[f"B{r}"] = "            " + l, round(lv, 2)
                    ws[f"A{r}"].font = ws[f"B{r}"].font = ws[f"C{r}"].font = fn(size=8, color="6B605A")
                    rows.append(r)
        for rr in rows:
            ws[f"B{rr}"].number_format = moeda
            ws[f"C{rr}"].number_format = "0.0%"
    # % sobre honorários (fórmula), depois de saber em que linha ficou a receita de honorários
    for rr in range(7, r + 1):
        if ws[f"B{rr}"].value is not None and hon_cell:
            ws[f"C{rr}"] = f"=IFERROR(B{rr}/{hon_cell},\"\")"
    r += 2
    ws[f"A{r}"] = "Do resultado ao caixa"
    ws[f"A{r}"].font = fn(size=12, bold=True, color="CBB04E")
    for txt, v, tipo in n.linhas_caixa(d):
        r += 1
        ws[f"A{r}"], ws[f"B{r}"] = txt, round(v, 2)
        ws[f"A{r}"].data_type = "s"
        ws[f"B{r}"].number_format = moeda
        ws[f"A{r}"].font = ws[f"B{r}"].font = fn(bold=tipo == "t")
        if tipo == "t":
            ws[f"A{r}"].fill = ws[f"B{r}"].fill = claro
    r += 2
    ws[f"A{r}"] = "Observações"
    ws[f"A{r}"].font = fn(size=12, bold=True, color="CBB04E")
    for o in n.observacoes(d, txs, ajustes):
        r += 1
        ws[f"A{r}"] = "- " + o
        ws[f"A{r}"].font = fn(size=9)
        ws.merge_cells(f"A{r}:C{r}")
        ws[f"A{r}"].alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[r].height = 26
    r += 2
    ws[f"A{r}"] = RODAPE
    ws[f"A{r}"].font = fn(size=8)

    wl = wb.create_sheet("Lançamentos")
    wl.sheet_view.showGridLines = False
    cols = [("Data", 11), ("Descrição", 60), ("Valor", 14), ("Categoria", 34), ("Linha no DRE", 28), ("Origem", 11)]
    for i, (h, w) in enumerate(cols, start=1):
        c = wl.cell(1, i, h)
        c.fill, c.font = preto, fn(color="FFFFFF", bold=True)
        wl.column_dimensions[c.column_letter].width = w
    for i, t in enumerate(txs, start=2):
        for j, v in enumerate([t["data"], t["desc"], round(t["valor"], 2), t.get("catnome") or n.CATS[t["cat"]], t["sub"], t["origem"]], start=1):
            c = wl.cell(i, j, v)
            if isinstance(v, str):
                c.data_type = "s"
            c.font = fn(size=10)
            if i % 2:
                c.fill = claro
        wl.cell(i, 3).number_format = moeda
    wl.freeze_panes = "A2"

    wc = wb.create_sheet("Receita por cliente")
    wc.sheet_view.showGridLines = False
    for i, (h, w) in enumerate([("Cliente", 44), ("CPF/CNPJ", 22), ("Pagamentos", 13), ("Total recebido", 18)], start=1):
        c = wc.cell(1, i, h)
        c.fill, c.font = preto, fn(color="FFFFFF", bold=True)
        wc.column_dimensions[c.column_letter].width = w
    clientes = n.receitas_por_cliente(txs)
    for i, cl in enumerate(clientes, start=2):
        for j, v in enumerate([cl["nome"], cl["doc"], cl["qtd"], round(cl["total"], 2)], start=1):
            c = wc.cell(i, j, v)
            if isinstance(v, str):
                c.data_type = "s"
            c.font = fn(size=10)
            if i % 2:
                c.fill = claro
        wc.cell(i, 4).number_format = moeda
    r = len(clientes) + 2
    wc.cell(r, 1, "Total").font = fn(bold=True)
    wc.cell(r, 4, f"=SUM(D2:D{r - 1})").font = fn(bold=True)
    wc.cell(r, 4).number_format = moeda
    wc.freeze_panes = "A2"
    wl.auto_filter.ref = f"A1:F{len(txs) + 1}"
    wb.save(caminho)
