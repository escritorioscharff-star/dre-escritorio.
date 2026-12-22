"""Backups automáticos do app: cópia do banco de dados (.db) e planilha Excel completa (.xlsx).

Ficam em duas pastas:
- a pasta de backup escolhida (padrão: Documentos\\DRE-RS Backup; o ideal é uma pasta do OneDrive/Google Drive);
- uma cópia local em %APPDATA%\\DRE-RS\\backups (caso a pasta escolhida não esteja disponível).
Um arquivo por dia (o do dia é atualizado a cada backup). Guarda todos os dos últimos 60 dias e,
dos mais antigos, o primeiro de cada mês, para sempre.
"""
import datetime
import json
import os
import re
import shutil

import banco
import nucleo as n

PREFIXO = "DRE-RS-backup-"
PARTE = 30000   # tamanho de cada pedaço do JSON numa célula do Excel (limite da célula: 32.767)


# ------------------------------------------------------------------ pastas
def _arq_ajustes():
    return os.path.join(banco.pasta(), "backup.json")


def ajustes():
    try:
        with open(_arq_ajustes(), encoding="utf-8") as f:
            a = json.load(f)
            return a if isinstance(a, dict) else {}
    except (OSError, ValueError):
        return {}


def _gravar_ajustes(a):
    tmp = _arq_ajustes() + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(a, f, ensure_ascii=False, indent=1)
    os.replace(tmp, _arq_ajustes())


def pasta_padrao():
    casa = os.path.expanduser("~")
    for p in (os.path.join(casa, "Documents"), os.path.join(casa, "Documentos")):
        if os.path.isdir(p):
            return os.path.join(p, "DRE-RS Backup")
    return os.path.join(casa, "DRE-RS Backup")


def pasta_backup():
    return ajustes().get("pasta") or pasta_padrao()


def definir_pasta(p):
    a = ajustes()
    a["pasta"] = p
    _gravar_ajustes(a)


def pasta_local():
    p = os.path.join(banco.pasta(), "backups")
    os.makedirs(p, exist_ok=True)
    return p


def pastas():
    out = []
    try:
        os.makedirs(pasta_backup(), exist_ok=True)
        out.append(pasta_backup())
    except OSError:
        pass
    if pasta_local() not in out:
        out.append(pasta_local())
    return out


# ------------------------------------------------------------------ fazer backup
def fazer_backup(excel=True):
    """Faz o backup do dia nas pastas. Devolve {"arquivos": [...], "erros": [...], "quando": "..."}."""
    hoje = datetime.date.today().isoformat()
    arquivos, erros = [], []
    dados = None
    for p in pastas():
        try:
            db = os.path.join(p, f"{PREFIXO}{hoje}.db")
            banco.copiar_para(db)
            arquivos.append(db)
            if excel:
                if dados is None:
                    dados = banco.tudo()
                xl = os.path.join(p, f"{PREFIXO}{hoje}.xlsx")
                gerar_planilha(xl, dados)
                arquivos.append(xl)
            _limpar(p)
        except Exception as e:  # uma pasta com problema não impede a outra
            erros.append(f"{p}: {e}")
    quando = datetime.datetime.now().strftime("%d/%m/%Y %H:%M")
    if arquivos:
        a = ajustes()
        a["ultimo"] = quando
        a["ultimo_arquivos"] = arquivos
        _gravar_ajustes(a)
    return {"arquivos": arquivos, "erros": erros, "quando": quando}


def backup_do_dia_feito():
    hoje = datetime.date.today().isoformat()
    return os.path.exists(os.path.join(pasta_backup(), f"{PREFIXO}{hoje}.xlsx"))


def _limpar(p):
    """Mantém os últimos 60 dias e o primeiro arquivo de cada mês mais antigo."""
    limite = datetime.date.today() - datetime.timedelta(days=60)
    por_tipo = {}
    for nome in os.listdir(p):
        m = re.fullmatch(re.escape(PREFIXO) + r"(\d{4})-(\d\d)-(\d\d)\.(db|xlsx)", nome)
        if m:
            por_tipo.setdefault(m.group(4), []).append((datetime.date(int(m.group(1)), int(m.group(2)), int(m.group(3))), nome))
    for itens in por_tipo.values():
        primeiro_do_mes = {}
        for d, nome in sorted(itens):
            primeiro_do_mes.setdefault((d.year, d.month), nome)
        manter = set(primeiro_do_mes.values())
        for d, nome in itens:
            if d < limite and nome not in manter:
                try:
                    os.remove(os.path.join(p, nome))
                except OSError:
                    pass


def listar_backups():
    """[(data 'dd/mm/aaaa', caminho, tipo, tamanho em KB, pasta)] do mais novo ao mais antigo."""
    out = []
    for p in pastas():
        try:
            nomes = os.listdir(p)
        except OSError:
            continue
        for nome in nomes:
            m = re.fullmatch(re.escape(PREFIXO) + r"(\d{4})-(\d\d)-(\d\d)\.(db|xlsx)", nome)
            if m:
                cam = os.path.join(p, nome)
                out.append((f"{m.group(3)}/{m.group(2)}/{m.group(1)}", cam, "Banco de dados" if m.group(4) == "db" else "Planilha Excel",
                            max(1, os.path.getsize(cam) // 1024), "Local (no app)" if p == pasta_local() else p))
    out.sort(key=lambda x: (x[0][6:], x[0][3:5], x[0][:2], x[2]), reverse=True)
    return out


# ------------------------------------------------------------------ restaurar
def ler_backup(caminho):
    """{chave: valor} guardado num backup (.db ou .xlsx)."""
    if caminho.lower().endswith(".db"):
        if not banco.integro(caminho):
            raise ValueError("o arquivo de banco de dados está danificado")
        return banco.tudo(caminho)
    from openpyxl import load_workbook
    wb = load_workbook(caminho, read_only=True)
    if "_dados" not in wb.sheetnames:
        raise ValueError("esta planilha não é um backup do app (falta a aba _dados)")
    partes = {}
    for linha in wb["_dados"].iter_rows(min_row=2, values_only=True):
        if linha and linha[0]:
            partes.setdefault(linha[0], []).append((int(linha[1]), linha[2] or ""))
    return {k: json.loads("".join(t for _, t in sorted(v))) for k, v in partes.items()}


def restaurar(caminho):
    """Volta os dados de um backup. Antes, guarda o estado atual (nada se perde) e devolve quantos itens voltaram."""
    dados = ler_backup(caminho)
    if not dados:
        raise ValueError("o backup está vazio")
    agora = datetime.datetime.now().strftime("%Y-%m-%d-%H%M%S")
    banco.copiar_para(os.path.join(pasta_local(), f"antes-de-restaurar-{agora}.db"))
    for k, v in dados.items():
        banco.gravar(k, v)
        try:   # mantém também as cópias em texto
            if k == "config":
                n._gravar_json(os.path.join(n.pasta_config(), "config.json"), v, indent=1)
            elif k.startswith("mes:"):
                n._gravar_json(os.path.join(n.pasta_meses(), f"{k[4:]}.json"), v)
        except OSError:
            pass
    return len(dados)


# ------------------------------------------------------------------ planilha Excel
def _nome_mes(chave):
    try:
        return f"{n.MESES_PT[int(chave[5:7]) - 1]} {chave[:4]}"
    except (ValueError, IndexError):
        return chave


def gerar_planilha(caminho, dados):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    F = "Inter"
    preto, claro = PatternFill("solid", fgColor="211915"), PatternFill("solid", fgColor="F5EFD9")
    fonte = lambda **k: Font(name=F, color=k.pop("color", "211915"), **k)
    moeda = '#,##0.00;-#,##0.00'
    cfg = dados.get("config") or {}
    meses = {k[4:]: v for k, v in sorted(dados.items()) if k.startswith("mes:")}
    cats = n.mapa_categorias(cfg.get("categorias") or n.CATEGORIAS_PADRAO)

    wb = Workbook()
    ws = wb.active
    ws.title = "Leia-me"
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 110
    try:
        from openpyxl.drawing.image import Image as XLImage
        import relatorio
        img = XLImage(relatorio.asset("logo-completo-fundo-branco.png"))
        img.height, img.width = 60, 97
        ws.add_image(img, "A1")
    except Exception:
        pass
    ws.row_dimensions[1].height = 50
    textos = [
        ("Backup completo – DRE do Escritório", fonte(size=16, bold=True)),
        (f"Gerado em {datetime.datetime.now().strftime('%d/%m/%Y %H:%M')} · {len(meses)} mês(es) salvo(s)", fonte(size=10)),
        ("", None),
        ("Esta planilha tem todas as informações do app: meses salvos, lançamentos, livro caixa, contagem de cédulas,", fonte(size=10)),
        ("cheques, cartão, confrontamento, ajustes, regras e categorias.", fonte(size=10)),
        ("", None),
        ("Para restaurar: no app, abra Backup > Restaurar de um backup e escolha este arquivo.", fonte(size=10, bold=True)),
        ("Não altere a aba _dados: é ela que o app usa para restaurar.", fonte(size=10)),
        ("", None),
        ("Ricardo Scharff Assessoria Contábil – CRC/RS 069487", fonte(size=9, color="7A6F68")),
    ]
    for i, (t, f) in enumerate(textos, start=3):
        ws.cell(i, 1, t)
        if f:
            ws.cell(i, 1).font = f

    def aba(titulo, cols, larguras, linhas, dinheiro=()):
        w = wb.create_sheet(titulo)
        w.sheet_view.showGridLines = False
        for c, (t, lg) in enumerate(zip(cols, larguras), start=1):
            cel = w.cell(1, c, t)
            cel.font, cel.fill = fonte(bold=True, color="FFFFFF"), preto
            cel.alignment = Alignment(horizontal="right" if t in dinheiro else "left", vertical="center")
            w.column_dimensions[cel.column_letter].width = lg
        w.row_dimensions[1].height = 22
        for r, linha in enumerate(linhas, start=2):
            for c, v in enumerate(linha, start=1):
                cel = w.cell(r, c)
                if isinstance(v, str):
                    cel.value = v
                    cel.data_type = "s"
                else:
                    cel.value = v
                cel.font = fonte(size=10)
                if cols[c - 1] in dinheiro:
                    cel.number_format = moeda
                if r % 2 == 0:
                    cel.fill = claro
        w.freeze_panes = "A2"
        if linhas:
            w.auto_filter.ref = f"A1:{w.cell(1, len(cols)).column_letter}{len(linhas) + 1}"
        return w

    # meses
    aba("Meses salvos", ("Mês", "Salvo em", "Contas", "Lançamentos", "Receita bruta", "Honorários", "Resultado líquido", "Saldo final no banco"),
        (18, 17, 48, 13, 16, 16, 18, 20),
        [(m.get("nome") or _nome_mes(k), m.get("salvo_em", ""), (m.get("resumo") or {}).get("contas", ""),
          (m.get("resumo") or {}).get("lancamentos", 0), float((m.get("resumo") or {}).get("rb") or 0),
          float((m.get("resumo") or {}).get("hon") or 0), float((m.get("resumo") or {}).get("liq") or 0),
          float((m.get("resumo") or {}).get("saldo") or 0)) for k, m in sorted(meses.items(), reverse=True)],
        dinheiro=("Receita bruta", "Honorários", "Resultado líquido", "Saldo final no banco"))

    # lançamentos (classificados com as regras atuais)
    lin = []
    for k, m in sorted(meses.items()):
        todos = [dict(t, conta=e.get("conta", "")) for e in m.get("extratos", []) for t in e.get("txs", [])]
        try:
            cls = n.classificar(todos, cfg.get("regras") or n.REGRAS_PADRAO, cfg.get("correcoes") or {}, cfg.get("categorias"))
        except Exception:
            cls = [dict(t, catnome="") for t in todos]
        for t in cls:
            lin.append((_nome_mes(k), t.get("conta", ""), t.get("data", ""), t.get("desc", ""), float(t.get("valor") or 0),
                        t.get("catnome", ""), t.get("sub", "")))
    aba("Lançamentos", ("Mês", "Conta", "Data", "Descrição", "Valor", "Categoria", "Linha"), (16, 14, 12, 62, 15, 28, 30), lin,
        dinheiro=("Valor",))

    # livro caixa
    lin = []
    for k, lst in sorted(((cfg.get("livros") or {}).get("cxa") or {}).items()):
        for x in lst:
            if x.get("tipo") == "saldo":
                lin.append((_nome_mes(k), x.get("data", ""), x.get("desc", "SALDO"), None, None, float(x.get("saldo") or 0)))
            else:
                lin.append((_nome_mes(k), x.get("data", ""), x.get("desc", ""), float(x.get("ent") or 0) or None,
                            float(x.get("sai") or 0) or None, None))
    aba("Livro Caixa", ("Mês", "Data", "Discriminativo", "Entrada", "Saída", "Saldo inicial"), (16, 12, 60, 15, 15, 15), lin,
        dinheiro=("Entrada", "Saída", "Saldo inicial"))

    # contagem de cédulas e cheques
    lin, chq = [], []
    for k, c in sorted((cfg.get("contagem") or {}).items()):
        for ced, q in sorted((c.get("cedulas") or {}).items(), key=lambda z: int(z[0])):
            if int(q or 0):
                lin.append((_nome_mes(k), float(ced), int(q), float(ced) * int(q)))
        for x in c.get("cheques") or []:
            chq.append((_nome_mes(k), x.get("data", ""), float(x.get("v") or 0)))
    aba("Contagem de cédulas", ("Mês", "Cédula", "Quantidade", "Total"), (16, 12, 13, 15), lin, dinheiro=("Cédula", "Total"))
    aba("Cheques", ("Mês", "Data", "Valor"), (16, 12, 15), chq, dinheiro=("Valor",))

    # cartão
    lin = []
    for k, fat in sorted((cfg.get("cartao") or {}).items()):
        for x in (fat or {}).get("itens") or []:
            lin.append((_nome_mes(k), x.get("data", ""), x.get("desc", ""), x.get("cat", ""), float(x.get("v") or 0)))
    aba("Cartão", ("Mês", "Data", "Descrição", "Categoria", "Valor"), (16, 12, 55, 26, 15), lin, dinheiro=("Valor",))

    # pagamentos (folha das guias por data de vencimento)
    lin = []
    for k, fl in sorted((cfg.get("pagamentos") or {}).items()):
        data = f"{k[8:10]}/{k[5:7]}/{k[:4]}"
        for grupo, nome in (("l1", "Guias – Ricardo"), ("l2", "Guias – lista 2"), ("out", "")):
            for x in fl.get(grupo) or []:
                nm = nome or ("Cheque" if x.get("t") == "cheque" else "Outros pagamentos")
                lin.append((data, nm, x.get("c", ""), None, None, float(x.get("v") or 0)))
        for nota, q in sorted((fl.get("notas") or {}).items(), key=lambda z: int(z[0])):
            lin.append((data, "Dinheiro", "Dinheiro", float(nota), int(q), float(nota) * int(q)))
    aba("Pagamentos", ("Vencimento", "Grupo", "Cliente / descrição", "Nota", "Qtd", "Valor"), (13, 20, 36, 10, 8, 15), lin,
        dinheiro=("Nota", "Valor"))

    # confrontamento
    lin = []
    for k, partes in sorted((cfg.get("confrontos") or {}).items()):
        for p in partes or []:
            lin.append((k, p.get("d", ""), (cats.get(p.get("c")) or {}).get("nome", p.get("c", "")), float(p.get("v") or 0)))
    aba("Confrontamento", ("Lançamento", "Descrição", "Categoria", "Valor"), (60, 40, 28, 15), lin, dinheiro=("Valor",))

    # ajustes
    lin = []
    for per, lst in sorted((cfg.get("ajustes") or {}).items()):
        for a in lst or []:
            lin.append((per, a.get("d", ""), float(a.get("v") or 0), (cats.get(a.get("de")) or {}).get("nome", a.get("de", "")),
                        (cats.get(a.get("para")) or {}).get("nome", a.get("para", ""))))
    aba("Ajustes", ("Período", "Descrição", "Valor", "Sai de", "Vai para"), (26, 40, 15, 28, 28), lin, dinheiro=("Valor",))

    # regras e categorias
    aba("Regras", ("Nº", "Texto", "Categoria", "Sinal", "Valor exato", "Origem", "Linha no DRE"), (6, 40, 28, 8, 13, 9, 34),
        [(i, r.get("t", ""), (cats.get(r.get("c")) or {}).get("nome", r.get("c", "")), r.get("s", ""), r.get("v") or None,
          r.get("o", ""), r.get("n", "")) for i, r in enumerate(cfg.get("regras") or [], start=1)], dinheiro=("Valor exato",))
    aba("Categorias", ("Categoria", "Grupo do DRE"), (36, 30),
        [(c.get("nome", ""), n.CATS.get(c.get("g"), c.get("g", ""))) for c in (cfg.get("categorias") or [])])

    # dados completos para restaurar
    w = wb.create_sheet("_dados")
    w.append(("chave", "parte", "json"))
    for k, v in sorted(dados.items()):
        txt = json.dumps(v, ensure_ascii=False, sort_keys=True)
        for i in range(0, max(len(txt), 1), PARTE):
            w.append((k, i // PARTE, txt[i:i + PARTE]))
    for row in w.iter_rows(min_row=2):
        for cel in row:
            cel.data_type = "s" if cel.column == 3 or cel.column == 1 else cel.data_type
    w.sheet_state = "hidden"

    tmp = caminho + ".tmp.xlsx"
    wb.save(tmp)
    os.replace(tmp, caminho)
