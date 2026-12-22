"""Banco de dados do app (SQLite): guarda TUDO e nunca apaga nada de vez.

- estado:    o valor atual de cada informação ("config" e "mes:AAAA-MM").
- historico: cada versão gravada, compactada. Até mês excluído fica aqui e pode ser recuperado.
O arquivo fica em %APPDATA%\\DRE-RS\\dados.db. Gravação com WAL + synchronous=FULL:
se faltar luz no meio, o banco volta ao último estado completo.
"""
import datetime
import json
import os
import sqlite3
import threading
import zlib

_trava = threading.RLock()


def pasta():
    base = os.environ.get("APPDATA") or os.path.join(os.path.expanduser("~"), ".config")
    p = os.path.join(base, "DRE-RS")
    os.makedirs(p, exist_ok=True)
    return p


def arquivo():
    return os.path.join(pasta(), "dados.db")


def _agora():
    return datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def conectar(caminho=None):
    con = sqlite3.connect(caminho or arquivo(), timeout=15)
    con.execute("PRAGMA journal_mode=WAL")
    con.execute("PRAGMA synchronous=FULL")
    con.executescript("""
        CREATE TABLE IF NOT EXISTS estado (chave TEXT PRIMARY KEY, json TEXT NOT NULL, atualizado TEXT NOT NULL);
        CREATE TABLE IF NOT EXISTS historico (id INTEGER PRIMARY KEY AUTOINCREMENT, chave TEXT NOT NULL,
                                              dados BLOB, gravado_em TEXT NOT NULL, acao TEXT NOT NULL);
        CREATE INDEX IF NOT EXISTS ix_hist ON historico (chave, gravado_em);
    """)
    return con


def gravar(chave, obj):
    """Grava o valor atual e guarda a versão no histórico. Não faz nada se não mudou."""
    txt = json.dumps(obj, ensure_ascii=False, sort_keys=True)
    with _trava:
        con = conectar()
        try:
            atual = con.execute("SELECT json FROM estado WHERE chave=?", (chave,)).fetchone()
            if atual and atual[0] == txt:
                return False
            agora = _agora()
            with con:
                con.execute("INSERT INTO estado (chave, json, atualizado) VALUES (?,?,?) "
                            "ON CONFLICT(chave) DO UPDATE SET json=excluded.json, atualizado=excluded.atualizado",
                            (chave, txt, agora))
                con.execute("INSERT INTO historico (chave, dados, gravado_em, acao) VALUES (?,?,?,?)",
                            (chave, zlib.compress(txt.encode("utf-8")), agora, "gravou"))
            _enxugar(con, chave)
            return True
        finally:
            con.close()


def _enxugar(con, chave):
    """Versões de mais de 30 dias: fica só a última de cada dia (o histórico não cresce sem fim)."""
    limite = (datetime.datetime.now() - datetime.timedelta(days=30)).strftime("%Y-%m-%d")
    with con:
        con.execute("""DELETE FROM historico WHERE chave=? AND acao='gravou' AND gravado_em < ? AND id NOT IN (
                         SELECT MAX(id) FROM historico WHERE chave=? AND gravado_em < ? GROUP BY substr(gravado_em,1,10))""",
                    (chave, limite, chave, limite))


def ler(chave):
    with _trava:
        con = conectar()
        try:
            r = con.execute("SELECT json FROM estado WHERE chave=?", (chave,)).fetchone()
        finally:
            con.close()
    return json.loads(r[0]) if r else None


def chaves(prefixo=""):
    with _trava:
        con = conectar()
        try:
            return [r[0] for r in con.execute("SELECT chave FROM estado WHERE chave LIKE ? ORDER BY chave", (prefixo + "%",))]
        finally:
            con.close()


def apagar(chave):
    """Tira do estado atual, mas a última versão continua no histórico (dá para recuperar)."""
    with _trava:
        con = conectar()
        try:
            atual = con.execute("SELECT json FROM estado WHERE chave=?", (chave,)).fetchone()
            with con:
                if atual:
                    con.execute("INSERT INTO historico (chave, dados, gravado_em, acao) VALUES (?,?,?,?)",
                                (chave, zlib.compress(atual[0].encode("utf-8")), _agora(), "excluiu"))
                con.execute("DELETE FROM estado WHERE chave=?", (chave,))
        finally:
            con.close()


def excluidos(prefixo="mes:"):
    """Itens que foram excluídos e não existem mais no estado atual: [(chave, quando, dados)]."""
    with _trava:
        con = conectar()
        try:
            vivos = {r[0] for r in con.execute("SELECT chave FROM estado")}
            out = []
            for chave, dados, quando in con.execute(
                    "SELECT chave, dados, gravado_em FROM historico WHERE acao='excluiu' AND chave LIKE ? ORDER BY id DESC",
                    (prefixo + "%",)):
                if chave not in vivos and chave not in {o[0] for o in out}:
                    out.append((chave, quando, json.loads(zlib.decompress(dados).decode("utf-8"))))
            return out
        finally:
            con.close()


def tudo(caminho=None):
    """{chave: valor} de todo o estado atual (do banco do app ou de um arquivo de backup)."""
    with _trava:
        con = conectar(caminho) if caminho else conectar()
        try:
            return {k: json.loads(j) for k, j in con.execute("SELECT chave, json FROM estado")}
        finally:
            con.close()


def resumo():
    with _trava:
        con = conectar()
        try:
            n_est = con.execute("SELECT COUNT(*) FROM estado WHERE chave LIKE 'mes:%'").fetchone()[0]
            n_ver = con.execute("SELECT COUNT(*) FROM historico").fetchone()[0]
            ult = con.execute("SELECT MAX(atualizado) FROM estado").fetchone()[0]
            return {"meses": n_est, "versoes": n_ver, "ultima": ult}
        finally:
            con.close()


def integro(caminho=None):
    try:
        con = sqlite3.connect(caminho or arquivo(), timeout=15)
        try:
            return con.execute("PRAGMA integrity_check").fetchone()[0] == "ok"
        finally:
            con.close()
    except sqlite3.Error:
        return False


def copiar_para(destino):
    """Cópia consistente do banco (API de backup do SQLite), mesmo com o app aberto."""
    tmp = destino + ".tmp"
    if os.path.exists(tmp):
        os.remove(tmp)
    with _trava:
        origem = conectar()
        try:
            alvo = sqlite3.connect(tmp)
            try:
                origem.backup(alvo)
                alvo.execute("PRAGMA journal_mode=DELETE")
            finally:
                alvo.close()
        finally:
            origem.close()
    os.replace(tmp, destino)


def separar_corrompido():
    """Se o banco estiver danificado, guarda-o de lado (não apaga) para montar um novo."""
    arq = arquivo()
    if os.path.exists(arq) and not integro():
        nome = arq + datetime.datetime.now().strftime(".danificado-%Y%m%d-%H%M%S")
        for suf in ("", "-wal", "-shm"):
            if os.path.exists(arq + suf):
                os.replace(arq + suf, nome + suf)
        return nome
    return None
