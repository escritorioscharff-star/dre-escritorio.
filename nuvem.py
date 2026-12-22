"""Nuvem (Supabase) do DRE do Escritório: login, dados compartilhados entre os gestores e registro de ações.

- O app só conversa com funções do banco (RPC). As tabelas ficam fechadas; cada função confere a sessão do login.
- Os dados do app são divididos em partes (cada mês salvo, o Livro Caixa de cada mês, cada relatório de
  Pagamentos, a fatura do cartão de cada mês, regras, categorias...). Cada parte tem versão e autor.
- Sincronização: a cada 30 s o app baixa o que o outro gestor mudou e envia o que mudou aqui.
  Se os dois mexerem na mesma parte, junta as duas mudanças (o que cada um acrescentou continua).
- Sem internet: o app trabalha com a cópia local e envia tudo quando a conexão voltar.
"""
import copy
from collections import Counter
import datetime
import hashlib
import json
import os
import ssl
import sys
import threading
import urllib.error
import urllib.request

import banco

# ------------------------------------------------------------------ configuração
def _asset(nome):
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, "assets", nome)


def config():
    try:
        with open(_asset("nuvem.json"), encoding="utf-8") as f:
            c = json.load(f)
    except (OSError, ValueError):
        c = {}
    c["url"] = os.environ.get("DRE_NUVEM_URL") or c.get("url", "")
    c["chave"] = os.environ.get("DRE_NUVEM_CHAVE") or c.get("chave", "")
    return c


def ativa():
    c = config()
    return bool(c["url"] and c["chave"])


class ErroNuvem(Exception):
    pass


class SemConexao(ErroNuvem):
    pass


class SessaoInvalida(ErroNuvem):
    pass


MENSAGENS = {
    "sessao_invalida": "Sua sessão expirou. Entre de novo.",
    "senha_curta": "A senha precisa ter pelo menos 4 caracteres.",
    "dados_incompletos": "Preencha nome, nome de usuário e senha.",
    "usuario_existe": "Já existe um usuário com esse nome de usuário.",
    "ja_existe_usuario": "O primeiro acesso já foi criado. Entre com seu usuário.",
    "sem_permissao": "Só o administrador pode fazer isso.",
    "senha_atual_errada": "A senha atual não confere.",
    "usuario_nao_existe": "Usuário não encontrado.",
    "nao_pode_si_mesmo": "Você não pode desativar o seu próprio usuário.",
    "muitas_tentativas": "Muitas tentativas erradas. Aguarde 5 minutos.",
}


def _ctx():
    try:
        return ssl.create_default_context()
    except Exception:
        return None


def rpc(funcao, timeout=20, **params):
    """Chama uma função do banco na nuvem. Devolve o JSON da resposta (ou None)."""
    c = config()
    if not (c["url"] and c["chave"]):
        raise SemConexao("nuvem não configurada")
    corpo = json.dumps(params, ensure_ascii=False, default=str).encode("utf-8")
    req = urllib.request.Request(f"{c['url'].rstrip('/')}/rest/v1/rpc/{funcao}", data=corpo, method="POST",
                                 headers={"apikey": c["chave"], "Authorization": f"Bearer {c['chave']}",
                                          "Content-Type": "application/json", "Accept": "application/json"})
    try:
        try:
            r = urllib.request.urlopen(req, timeout=timeout, context=_ctx())
        except urllib.error.URLError as e:
            if isinstance(e, urllib.error.HTTPError) or "CERTIFICATE" not in str(e).upper():
                raise
            import certifi
            r = urllib.request.urlopen(req, timeout=timeout, context=ssl.create_default_context(cafile=certifi.where()))
        with r:
            txt = r.read().decode("utf-8")
        return json.loads(txt) if txt.strip() else None
    except urllib.error.HTTPError as e:
        try:
            msg = json.loads(e.read().decode("utf-8")).get("message", "")
        except Exception:
            msg = str(e)
        if msg == "sessao_invalida":
            raise SessaoInvalida(MENSAGENS[msg])
        raise ErroNuvem(MENSAGENS.get(msg, msg or f"erro {e.code}"))
    except (urllib.error.URLError, OSError, TimeoutError) as e:
        raise SemConexao(f"sem conexão com a nuvem ({e})")


# ------------------------------------------------------------------ partes dos dados
# chaves do config que são divididas em várias partes (e em quantos níveis)
DIVIDIR = {"livros": 2, "contagem": 1, "cartao": 1, "pagamentos": 1, "pagamentos_banco": 1, "confrontos": 1, "ajustes": 1}
SEP = "|"


def _hash(v):
    return hashlib.sha1(json.dumps(v, sort_keys=True, ensure_ascii=False, default=str).encode("utf-8")).hexdigest()


def dividir_chave(chave):
    """Corta a chave só nos níveis certos: o último pedaço pode ter "|" (ex.: confrontamento "data|descrição|valor")."""
    p = chave.split(SEP, 2)
    if p[0] == "cfg" and len(p) > 2:
        return ["cfg", p[1]] + p[2].split(SEP, max(DIVIDIR.get(p[1], 1) - 1, 0))
    return chave.split(SEP, 1) if p[0] == "mes" else p


def limpar_lixo(cfg):
    """Remove do confrontamento as entradas gravadas errado por versões antigas (dicionário no lugar da lista)."""
    c = cfg.get("confrontos")
    if isinstance(c, dict):
        for k in [k for k, v in c.items() if isinstance(v, dict)]:
            c.pop(k, None)


def partes_do_config(cfg):
    out = {}

    def descer(prefixo, valor, niveis):
        if niveis > 0 and isinstance(valor, dict):
            for k, v in valor.items():
                descer(prefixo + SEP + str(k), v, niveis - 1)
        else:
            out[prefixo] = valor

    for k, v in cfg.items():
        descer("cfg" + SEP + k, v, DIVIDIR.get(k, 0))
    return out


def partes_locais(cfg):
    """{chave: valor} de tudo o que é compartilhado: config dividido + meses salvos."""
    p = partes_do_config(cfg)
    for k in banco.chaves("mes:"):
        v = banco.ler(k)
        if v is not None:
            p["mes" + SEP + k[4:]] = v
    return p


def aplicar_parte(cfg, chave, valor, excluir=False):
    """Coloca (ou tira) uma parte no config / nos meses salvos deste computador."""
    nivel = dividir_chave(chave)
    if nivel[0] == "mes":
        import nucleo as n
        if excluir:
            banco.apagar(f"mes:{nivel[1]}")
            arq = os.path.join(n.pasta_meses(), f"{nivel[1]}.json")
            if os.path.exists(arq):
                os.remove(arq)
        else:
            banco.gravar(f"mes:{nivel[1]}", valor)
            try:
                n._gravar_json(os.path.join(n.pasta_meses(), f"{nivel[1]}.json"), valor)
            except OSError:
                pass
        return
    alvo = cfg
    caminho = nivel[1:]
    for k in caminho[:-1]:
        if not isinstance(alvo.get(k), dict):
            alvo[k] = {}
        alvo = alvo[k]
    if excluir:
        alvo.pop(caminho[-1], None)
    else:
        alvo[caminho[-1]] = valor


def descrever(chave):
    """Nome amigável de uma parte, para o histórico e os avisos."""
    p = dividir_chave(chave)
    mes = lambda s: f"{s[5:7]}/{s[:4]}" if len(s) == 7 and s[4] == "-" else s
    data = lambda s: f"{s[8:10]}/{s[5:7]}/{s[:4]}" if len(s) == 10 and s[4] == "-" else s
    if p[0] == "mes":
        return f"Mês salvo {mes(p[1])}"
    nomes = {"regras": "Regras", "categorias": "Categorias", "correcoes": "Correções de lançamentos",
             "cartao_cats": "Categorias do cartão", "cartao_aprendidas": "Categorias aprendidas do cartão",
             "confronto_clientes": "Clientes do confrontamento", "funcionarios_extra": "Funcionários (cartão)"}
    k = p[1] if len(p) > 1 else ""
    if k == "livros":
        return f"Livro Caixa {mes(p[3])}" if len(p) > 3 else "Livro Caixa"
    if k == "contagem":
        return f"Contagem de cédulas e cheques {mes(p[2])}" if len(p) > 2 else "Contagem de cédulas"
    if k == "cartao":
        return f"Fatura do cartão {mes(p[2])}" if len(p) > 2 else "Cartão"
    if k == "pagamentos":
        return f"Pag. Lotérica {data(p[2])}" if len(p) > 2 else "Pag. Lotérica"
    if k == "pagamentos_banco":
        return f"Pag. Banco {data(p[2])}" if len(p) > 2 else "Pag. Banco"
    if k == "confrontos":
        return "Confrontamento de honorários"
    if k == "ajustes":
        return f"Ajustes {p[2]}" if len(p) > 2 else "Ajustes"
    return nomes.get(k, k.replace("_", " ").capitalize())


def data_iso(s):
    """Lê a data/hora que vem da nuvem (aceita qualquer número de casas nos segundos)."""
    import re as _re
    m = _re.match(r"(\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d)(\.\d+)?(Z|[+-]\d\d:?\d\d)?", s or "")
    if not m:
        return None
    frac = (m.group(2) or ".0")[1:7].ljust(6, "0")
    tz = (m.group(3) or "+00:00").replace("Z", "+00:00")
    if len(tz) == 5:
        tz = tz[:3] + ":" + tz[3:]
    return datetime.datetime.fromisoformat(f"{m.group(1)}.{frac}{tz}")


def irrelevante(dif):
    """Mudança só interna (ex.: o app refez a linha SALDO automática): não vale registrar como ação."""
    return isinstance(dif, dict) and set(dif) <= {"incluiu", "excluiu"} and sorted(dif.get("incluiu", [])) == sorted(dif.get("excluiu", [])) \
        or dif == {"mudou": "ordem"} or dif == {}


def _resumo_item(x):
    if isinstance(x, dict):
        partes = []
        for k in ("data", "desc", "c", "cliente", "nome", "t", "cat", "func", "ent", "sai", "v", "valor"):
            if k in x and x[k] not in ("", None, 0, 0.0):
                partes.append(f"{k}={x[k]}")
        return ", ".join(partes)[:200] or json.dumps(x, ensure_ascii=False)[:200]
    return str(x)[:200]


def diferenca(antes, depois):
    """O que mudou numa parte: itens incluídos/excluídos (listas) ou campos alterados (dicionários)."""
    if isinstance(antes, list) and isinstance(depois, list):
        a = [json.dumps(x, sort_keys=True, ensure_ascii=False, default=str) for x in antes]
        d = [json.dumps(x, sort_keys=True, ensure_ascii=False, default=str) for x in depois]
        inc, exc = _a_mais(depois, d, a), _a_mais(antes, a, d)
        r = {}
        if inc:
            r["incluiu"] = [_resumo_item(x) for x in inc[:25]]
        if exc:
            r["excluiu"] = [_resumo_item(x) for x in exc[:25]]
        return r or {"mudou": "ordem"}
    if isinstance(antes, dict) and isinstance(depois, dict):
        r = {}
        for k in sorted(set(antes) | set(depois), key=str):
            if antes.get(k) != depois.get(k):
                va, vd = antes.get(k), depois.get(k)
                if isinstance(va, (dict, list)) or isinstance(vd, (dict, list)):
                    r[str(k)] = diferenca(va if va is not None else type(vd)(), vd if vd is not None else type(va)())
                else:
                    r[str(k)] = f"{va} → {vd}"
            if len(r) >= 25:
                break
        return r
    if antes is None:
        return {"novo": _resumo_item(depois) if not isinstance(depois, (list, dict)) else "criado"}
    return {"antes": str(antes)[:200], "depois": str(depois)[:200]}


def _a_mais(itens, chaves, outras):
    """Itens que aparecem mais vezes em 'itens' do que em 'outras' (conta linhas repetidas)."""
    sobra = Counter(chaves) - Counter(outras)
    out = []
    for x, k in zip(itens, chaves):
        if sobra.get(k):
            sobra[k] -= 1
            out.append(x)
    return out


def _sem_auto_repetida(lista):
    """Linhas que o próprio app gera (ex.: SALDO do Livro Caixa) existem uma vez só: fica a primeira."""
    vistas, out = set(), []
    for x in lista:
        if isinstance(x, dict) and x.get("auto"):
            k = (x.get("tipo"), x.get("data"))
            if k in vistas:
                continue
            vistas.add(k)
        out.append(x)
    return out


def juntar(base, local, remoto):
    """Junta as mudanças dos dois gestores na mesma parte (3 vias). Na dúvida, fica o que veio da nuvem."""
    if local == base:
        return copy.deepcopy(remoto)
    if remoto == base:
        return copy.deepcopy(local)
    if isinstance(local, dict) and isinstance(remoto, dict):
        b = base if isinstance(base, dict) else {}
        out = {}
        for k in list(remoto.keys()) + [k for k in local.keys() if k not in remoto]:
            em_l, em_r, em_b = k in local, k in remoto, k in b
            if em_l and em_r:
                out[k] = juntar(b.get(k), local[k], remoto[k])
            elif em_r:                     # não está aqui: novo lá, ou excluído aqui
                if em_b and remoto[k] == b[k]:
                    continue               # excluído aqui e não mexido lá
                out[k] = copy.deepcopy(remoto[k])
            else:                          # só aqui: novo aqui, ou excluído lá
                if em_b and local[k] == b[k]:
                    continue               # excluído lá e não mexido aqui
                out[k] = copy.deepcopy(local[k])
        return out
    if isinstance(local, list) and isinstance(remoto, list):
        bl = base if isinstance(base, list) else []
        s = lambda x: json.dumps(x, sort_keys=True, ensure_ascii=False, default=str)
        cl, cr = Counter(s(x) for x in local), Counter(s(x) for x in remoto)
        # sem o "último enviado" (base desconhecida): o que os dois lados têm em comum já existia
        cb = Counter(s(x) for x in bl) if isinstance(base, list) else cl & cr
        tirar = {k: cb[k] - cl[k] for k in cb if cb[k] > cl[k]}       # linhas excluídas aqui
        out = []
        for x in remoto:
            k = s(x)
            if tirar.get(k):
                tirar[k] -= 1
                continue
            out.append(copy.deepcopy(x))
        por = {k: cl[k] - cb[k] for k in cl if cl[k] > cb[k]}         # linhas incluídas aqui (contando repetidas)
        for x in local:
            k = s(x)
            if por.get(k):
                por[k] -= 1
                out.append(copy.deepcopy(x))
        return _sem_auto_repetida(out)
    return copy.deepcopy(remoto)


# ------------------------------------------------------------------ estado da sincronização (só deste PC)
def _arq_estado():
    return os.path.join(banco.pasta(), "nuvem_estado.json")


def ler_estado():
    try:
        with open(_arq_estado(), encoding="utf-8") as f:
            e = json.load(f)
    except (OSError, ValueError):
        e = {}
    e.setdefault("versoes", {})
    e.setdefault("base", {})
    e.setdefault("desde", None)
    e.setdefault("iniciado", False)
    return e


def gravar_estado(e):
    tmp = _arq_estado() + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(e, f, ensure_ascii=False)
        f.flush()
        os.fsync(f.fileno())
    os.replace(tmp, _arq_estado())


# ------------------------------------------------------------------ fila de ações (registro)
def _arq_fila():
    return os.path.join(banco.pasta(), "nuvem_acoes_pendentes.json")


_trava_fila = threading.Lock()


def enfileirar_acao(acao, parte=None, detalhe=None):
    with _trava_fila:
        try:
            with open(_arq_fila(), encoding="utf-8") as f:
                fila = json.load(f)
        except (OSError, ValueError):
            fila = []
        fila.append({"acao": acao, "parte": parte, "detalhe": detalhe,
                     "quando": datetime.datetime.now(datetime.timezone.utc).isoformat()})
        tmp = _arq_fila() + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(fila[-5000:], f, ensure_ascii=False, default=str)
        os.replace(tmp, _arq_fila())


def enviar_acoes(token):
    """Envia as ações guardadas (as que ficaram sem internet também). Devolve quantas foram."""
    with _trava_fila:
        try:
            with open(_arq_fila(), encoding="utf-8") as f:
                fila = json.load(f)
        except (OSError, ValueError):
            return 0
    enviadas = 0
    for a in fila:
        rpc("dre_registrar", p_token=token, p_acao=a["acao"], p_parte=a.get("parte"),
            p_detalhe=a.get("detalhe"), p_quando=a.get("quando"))
        enviadas += 1
    with _trava_fila:
        try:
            with open(_arq_fila(), encoding="utf-8") as f:
                atual = json.load(f)
        except (OSError, ValueError):
            atual = []
        resto = atual[enviadas:]
        tmp = _arq_fila() + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(resto, f, ensure_ascii=False, default=str)
        os.replace(tmp, _arq_fila())
    return enviadas


# ------------------------------------------------------------------ sessão (token) guardada neste PC
def _arq_sessoes():
    return os.path.join(banco.pasta(), "nuvem_sessoes.json")


def guardar_token(usuario, token):
    try:
        with open(_arq_sessoes(), encoding="utf-8") as f:
            s = json.load(f)
    except (OSError, ValueError):
        s = {}
    s[usuario] = token
    with open(_arq_sessoes(), "w", encoding="utf-8") as f:
        json.dump(s, f)


def token_guardado(usuario):
    try:
        with open(_arq_sessoes(), encoding="utf-8") as f:
            return json.load(f).get(usuario)
    except (OSError, ValueError):
        return None


def esquecer_token(usuario):
    try:
        with open(_arq_sessoes(), encoding="utf-8") as f:
            s = json.load(f)
        s.pop(usuario, None)
        with open(_arq_sessoes(), "w", encoding="utf-8") as f:
            json.dump(s, f)
    except (OSError, ValueError):
        pass


def registrar_erro(msg):
    """Diário de problemas da sincronização: %APPDATA%\\DRE-RS\\nuvem.log."""
    try:
        import datetime
        with open(os.path.join(banco.pasta(), "nuvem.log"), "a", encoding="utf-8") as f:
            f.write(f"{datetime.datetime.now():%d/%m/%Y %H:%M:%S}  {msg}\n")
    except OSError:
        pass
