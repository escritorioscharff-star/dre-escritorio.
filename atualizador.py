"""Atualização automática pelo GitHub (repositório público, sem chave).

Como funciona:
- O app instalado (pasta com .venv, criada pelo instalador) lê no GitHub o versao.py da branch main.
- Se a versão de lá for mais nova, baixa o código da main (zip), confere e troca os arquivos do app,
  guardando a versão anterior em ".anterior" (volta sozinho se algo falhar no meio).
- Se o requirements.txt mudou, instala as bibliotecas novas. Depois o app abre de novo.
- Os dados (banco, backups, login e nuvem em %APPDATA%\\DRE-RS) nunca são tocados.

Para lançar uma atualização: subir o código com a VERSAO maior em versao.py na branch main.
"""
import datetime
import filecmp
import io
import json
import os
import re
import shutil
import ssl
import subprocess
import sys
import tempfile
import time
import urllib.request
import zipfile

from versao import VERSAO

PASTA = os.path.dirname(os.path.abspath(__file__))
PADRAO = {"repo": "escritorioscharff-star/dre-escritorio", "ramo": "main"}
# o repositório pode estar com ou sem o ponto no fim do nome: tenta os dois
REPOS_ALTERNATIVOS = ("escritorioscharff-star/dre-escritorio", "escritorioscharff-star/dre-escritorio.")
_repo_ok = None
NAO_COPIAR = {".git", ".github", ".venv", "__pycache__", ".anterior", "dist", "build", "saida"}
NAO_TROCAR = {"Desinstalar.bat"}           # arquivos criados pelo instalador nesta pasta


def _cfg():
    c = dict(PADRAO)
    try:
        with open(os.path.join(PASTA, "assets", "atualizacao.json"), encoding="utf-8-sig") as f:
            c.update({k: v for k, v in json.load(f).items() if k in ("repo", "ramo") and v})
    except (OSError, ValueError):
        pass
    return c


def ativo():
    """Só o app instalado pelo instalador se atualiza (tem a pasta .venv e não é uma cópia do git)."""
    return (not getattr(sys, "frozen", False) and os.path.isdir(os.path.join(PASTA, ".venv"))
            and not os.path.isdir(os.path.join(PASTA, ".git")))


def registrar(msg):
    """Diário da atualização (para descobrir problemas): %APPDATA%\\DRE-RS\\atualizacao.log."""
    try:
        base = os.path.join(os.environ.get("APPDATA") or os.path.expanduser("~"), "DRE-RS")
        os.makedirs(base, exist_ok=True)
        with open(os.path.join(base, "atualizacao.log"), "a", encoding="utf-8") as f:
            f.write(f"{datetime.datetime.now():%d/%m/%Y %H:%M:%S}  v{VERSAO}  {msg}\n")
    except OSError:
        pass


def _num(v):
    return tuple(int(x) for x in re.findall(r"\d+", v or "")[:3]) or (0,)


def _abrir(url, timeout):
    req = urllib.request.Request(url, headers={"User-Agent": "DRE-Escritorio", "Cache-Control": "no-cache"})
    try:
        return urllib.request.urlopen(req, timeout=timeout)
    except Exception as e:
        if "CERTIFICATE" not in str(e).upper() and "SSL" not in str(e).upper():
            raise
        import certifi                       # Windows sem os certificados atualizados
        return urllib.request.urlopen(req, timeout=timeout, context=ssl.create_default_context(cafile=certifi.where()))


def _repos():
    c = _cfg()
    lista = [_repo_ok] if _repo_ok else []
    for r in (c["repo"],) + REPOS_ALTERNATIVOS:
        if r and r not in lista:
            lista.append(r)
    return lista


def _ler(caminho, timeout=15):
    global _repo_ok
    erro = None
    for repo in _repos():
        url = f"https://raw.githubusercontent.com/{repo}/{_cfg()['ramo']}/{caminho}?t={int(time.time())}"
        try:
            with _abrir(url, timeout) as r:
                _repo_ok = repo
                return r.read().decode("utf-8-sig")
        except Exception as e:
            erro = e
    raise erro


def _versao_api(timeout=15):
    """Versão pela API do GitHub (cache de no máximo 1 minuto, em vez dos 5 do endereço "raw")."""
    global _repo_ok
    for repo in _repos():
        url = f"https://api.github.com/repos/{repo}/contents/versao.py?ref={_cfg()['ramo']}"
        req = urllib.request.Request(url, headers={"User-Agent": "DRE-Escritorio", "Accept": "application/vnd.github.raw"})
        try:
            try:
                r = urllib.request.urlopen(req, timeout=timeout)
            except Exception as e:
                if "CERTIFICATE" not in str(e).upper() and "SSL" not in str(e).upper():
                    raise
                import certifi
                r = urllib.request.urlopen(req, timeout=timeout, context=ssl.create_default_context(cafile=certifi.where()))
            with r:
                m = re.search(r'VERSAO\s*=\s*"([^"]+)"', r.read().decode("utf-8-sig"))
            if m:
                _repo_ok = repo
                return m.group(1)
        except Exception:
            continue
    return None


def checar():
    """{'versao', 'notas'} se houver versão mais nova; senão None.
    Consulta a nuvem do escritório (na hora) e a API do GitHub (até 1 min); se as duas falharem, o endereço "raw"."""
    achadas, notas = [], ""
    try:
        import nuvem
        if nuvem.ativa():
            r = nuvem.rpc("dre_versao_app", timeout=10)
            if r and r.get("versao"):
                achadas.append(r["versao"])
                notas = r.get("notas") or ""
    except Exception:
        pass
    v_api = _versao_api()
    if v_api:
        achadas.append(v_api)
    if not achadas:
        m = re.search(r'VERSAO\s*=\s*"([^"]+)"', _ler("versao.py"))
        if m:
            achadas.append(m.group(1))
    if not achadas:
        return None
    nova = max(achadas, key=_num)
    if _num(nova) <= _num(VERSAO):
        return None
    if not notas:
        try:
            notas = "\n".join(_ler("NOVIDADES.md").strip().splitlines()[:6])
        except Exception:
            notas = ""
    return {"versao": nova, "notas": notas}


def baixar(v):
    """Baixa o código da versão nova e devolve a pasta (temporária) com os arquivos já conferidos."""
    dados, erro = None, None
    for repo in _repos():
        try:
            with _abrir(f"https://codeload.github.com/{repo}/zip/refs/heads/{_cfg()['ramo']}", 120) as r:
                dados = r.read()
            break
        except Exception as e:
            erro = e
    if dados is None:
        raise erro
    destino = tempfile.mkdtemp(prefix="DRE-atualizacao-")
    with zipfile.ZipFile(io.BytesIO(dados)) as z:
        z.extractall(destino)
    raiz = next((os.path.join(destino, d) for d in os.listdir(destino)
                 if os.path.isfile(os.path.join(destino, d, "app.py"))), None)
    if not raiz:
        raise RuntimeError("o pacote baixado não tem o app")
    with open(os.path.join(raiz, "versao.py"), encoding="utf-8") as f:
        baixada = re.search(r'VERSAO\s*=\s*"([^"]+)"', f.read())
    if not baixada or _num(baixada.group(1)) < _num(v["versao"]):
        raise RuntimeError("a versão baixada não confere (o GitHub ainda está atualizando, tente em 1 minuto)")
    for arq in ("app.py", "nucleo.py", "nuvem.py", "sincronia.py", "login.py"):      # código inteiro, sem erro de digitação
        p = os.path.join(raiz, arq)
        if os.path.exists(p):
            compile(open(p, encoding="utf-8").read(), p, "exec")
    registrar(f"baixou {baixada.group(1)}")
    return raiz


def _arquivos(raiz):
    for pasta, subs, arqs in os.walk(raiz):
        subs[:] = [s for s in subs if s not in NAO_COPIAR]
        for a in arqs:
            if a.endswith(".pyc") or a in NAO_TROCAR:
                continue
            yield os.path.relpath(os.path.join(pasta, a), raiz)


def _python_venv(janela=False):
    return os.path.join(PASTA, ".venv", "Scripts", "pythonw.exe" if janela else "python.exe") if os.name == "nt" \
        else os.path.join(PASTA, ".venv", "bin", "python")


def _iguais(a, b):
    try:
        return os.path.getsize(a) == os.path.getsize(b) and filecmp.cmp(a, b, shallow=False)
    except OSError:
        return False


def aplicar_pendentes():
    """Na abertura do app (antes de carregar fontes e imagens): troca os arquivos que estavam em uso
    na última atualização (*.pendente) e apaga sobras (*.novo)."""
    feitos = 0
    for pasta, subs, arqs in os.walk(PASTA):
        subs[:] = [x for x in subs if x not in (".venv", ".git", ".anterior")]
        for a in arqs:
            p = os.path.join(pasta, a)
            try:
                if a.endswith(".pendente"):
                    os.replace(p, p[:-len(".pendente")])
                    feitos += 1
                elif a.endswith(".novo"):
                    os.remove(p)
            except OSError:
                pass
    if feitos:
        registrar(f"aplicou {feitos} arquivo(s) que estavam em uso")


def instalar(raiz, reabrir=True):
    """Troca os arquivos do app pelos da versão nova (guardando os atuais em .anterior) e reabre o app.
    Arquivos iguais não são tocados; um arquivo em uso pelo Windows fica como .pendente e é trocado na próxima abertura."""
    anterior = os.path.join(PASTA, ".anterior")
    shutil.rmtree(anterior, ignore_errors=True)
    req_antes = open(os.path.join(PASTA, "requirements.txt"), encoding="utf-8").read() \
        if os.path.exists(os.path.join(PASTA, "requirements.txt")) else ""
    trocados, adiados = [], []
    try:
        for rel in _arquivos(raiz):
            novo, alvo = os.path.join(raiz, rel), os.path.join(PASTA, rel)
            if os.path.exists(alvo) and _iguais(novo, alvo):
                continue                                   # não mudou: nem mexe (evita arquivo em uso)
            os.makedirs(os.path.dirname(alvo), exist_ok=True)
            if os.path.exists(alvo):
                os.makedirs(os.path.dirname(os.path.join(anterior, rel)), exist_ok=True)
                shutil.copy2(alvo, os.path.join(anterior, rel))
            tmp = alvo + ".novo"
            shutil.copy2(novo, tmp)
            try:
                os.replace(tmp, alvo)
                trocados.append(rel)
            except PermissionError:
                os.replace(tmp, alvo + ".pendente")       # em uso agora: troca ao abrir de novo
                adiados.append(rel)
    except Exception as e:
        registrar(f"ERRO ao trocar arquivos ({e}); voltando a versão anterior")
        for rel in trocados:
            velho = os.path.join(anterior, rel)
            try:
                if os.path.exists(velho):
                    shutil.copy2(velho, os.path.join(PASTA, rel))
                else:
                    os.remove(os.path.join(PASTA, rel))
            except OSError:
                pass
        raise
    if adiados:
        registrar(f"{len(adiados)} arquivo(s) em uso ficam para a próxima abertura: {', '.join(adiados)}")
    novo_req = open(os.path.join(PASTA, "requirements.txt"), encoding="utf-8").read()
    if novo_req != req_antes:
        libs = [l.strip() for l in novo_req.splitlines() if l.strip() and not l.startswith("#") and "pyinstaller" not in l.lower()]
        flags = 0x08000000 if os.name == "nt" else 0            # sem janela preta
        r = subprocess.run([_python_venv(), "-m", "pip", "install", "--quiet", "--disable-pip-version-check", *libs],
                           creationflags=flags)
        registrar(f"bibliotecas atualizadas (pip saiu com {r.returncode})")
    shutil.rmtree(os.path.dirname(raiz), ignore_errors=True)
    registrar(f"instalou {len(trocados)} arquivo(s) novos ou alterados")
    if reabrir:
        flags = 0x00000008 | 0x00000200 if os.name == "nt" else 0   # processo separado do app que vai fechar
        subprocess.Popen([_python_venv(janela=True), os.path.join(PASTA, "app.py")], cwd=PASTA,
                         creationflags=flags, close_fds=True)
