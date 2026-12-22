"""Tela de login e cadastro de usuários do app.

Os usuários ficam no banco de dados do app (dados.db, tabela usuarios). A senha nunca é guardada:
só um "hash" PBKDF2-SHA256 com sal aleatório, então nem quem abrir o banco consegue ver a senha.
Cada tentativa de entrar fica registrada na tabela acessos.
"""
import datetime
import hashlib
import hmac
import json
import os
import secrets
import tkinter as tk
from tkinter import messagebox

import banco
import nuvem

PRETO, DOURADO, BRANCO, FUNDO, MUDO, CAMPO, ERRO = "#211915", "#CBB04E", "#FFFFFF", "#F4F2EE", "#7A6F68", "#F1EEE8", "#B3261E"
ITER = 200_000


# ------------------------------------------------------------------ banco de usuários
def _con():
    con = banco.conectar()
    con.executescript("""
        CREATE TABLE IF NOT EXISTS usuarios (usuario TEXT PRIMARY KEY, nome TEXT NOT NULL, hash TEXT NOT NULL,
                                             sal TEXT NOT NULL, admin INTEGER NOT NULL DEFAULT 0, criado_em TEXT NOT NULL);
        CREATE TABLE IF NOT EXISTS acessos (id INTEGER PRIMARY KEY AUTOINCREMENT, usuario TEXT, quando TEXT NOT NULL, ok INTEGER NOT NULL);
    """)
    return con


def _hash(senha, sal):
    return hashlib.pbkdf2_hmac("sha256", senha.encode("utf-8"), bytes.fromhex(sal), ITER).hex()


def _norm(usuario):
    return (usuario or "").strip().lower()


def tem_usuarios():
    con = _con()
    try:
        return con.execute("SELECT COUNT(*) FROM usuarios").fetchone()[0] > 0
    finally:
        con.close()


def listar():
    con = _con()
    try:
        return [{"usuario": u, "nome": nm, "admin": bool(a), "criado_em": c}
                for u, nm, a, c in con.execute("SELECT usuario, nome, admin, criado_em FROM usuarios ORDER BY nome")]
    finally:
        con.close()


def criar(usuario, nome, senha, admin=False):
    u = _norm(usuario)
    if not u or not nome.strip():
        raise ValueError("preencha o nome e o usuário")
    if len(senha) < 4:
        raise ValueError("a senha precisa ter pelo menos 4 caracteres")
    sal = secrets.token_hex(16)
    con = _con()
    try:
        if con.execute("SELECT 1 FROM usuarios WHERE usuario=?", (u,)).fetchone():
            raise ValueError("já existe um usuário com esse nome")
        with con:
            con.execute("INSERT INTO usuarios VALUES (?,?,?,?,?,?)", (u, nome.strip(), _hash(senha, sal), sal, int(admin),
                                                                      datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")))
    finally:
        con.close()


def trocar_senha(usuario, nova):
    if len(nova) < 4:
        raise ValueError("a senha precisa ter pelo menos 4 caracteres")
    sal = secrets.token_hex(16)
    con = _con()
    try:
        with con:
            con.execute("UPDATE usuarios SET hash=?, sal=? WHERE usuario=?", (_hash(nova, sal), sal, _norm(usuario)))
    finally:
        con.close()


def excluir(usuario):
    con = _con()
    try:
        with con:
            con.execute("DELETE FROM usuarios WHERE usuario=?", (_norm(usuario),))
    finally:
        con.close()


def conferir(usuario, senha):
    """Devolve o usuário (dict) se a senha confere; senão None. Registra a tentativa."""
    u = _norm(usuario)
    con = _con()
    try:
        r = con.execute("SELECT nome, hash, sal, admin FROM usuarios WHERE usuario=?", (u,)).fetchone()
        ok = bool(r) and hmac.compare_digest(_hash(senha, r[2]), r[1])
        with con:
            con.execute("INSERT INTO acessos (usuario, quando, ok) VALUES (?,?,?)",
                        (u, datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"), int(ok)))
        return {"usuario": u, "nome": r[0], "admin": bool(r[3])} if ok else None
    finally:
        con.close()


def trazer_do_computador(usuario, senha):
    """Usuário que só existe no banco antigo deste PC (antes da nuvem): se a senha confere aqui, cria o usuário
    na nuvem com a mesma senha, usando a sessão de um administrador já guardada neste computador.
    Devolve o login da nuvem (dict), ou um texto explicando por que não deu, ou None se a senha não confere aqui."""
    loc = conferir(usuario, senha)
    if not loc:
        return None
    try:
        with open(nuvem._arq_sessoes(), encoding="utf-8") as f:
            sessoes = json.load(f)
    except (OSError, ValueError):
        sessoes = {}
    for quem, tok in sessoes.items():
        if not tok or quem == loc["usuario"]:
            continue
        try:
            lista = nuvem.rpc("dre_listar_usuarios", p_token=tok) or []
        except nuvem.SemConexao:
            raise
        except nuvem.ErroNuvem:
            continue                      # sessão vencida ou não é administrador
        if any(x["usuario"] == loc["usuario"] for x in lista):
            return "Esse usuário já existe na nuvem com outra senha. Peça ao administrador para redefinir a senha."
        nuvem.rpc("dre_criar_usuario", p_token=tok, p_nome=loc["nome"], p_usuario=loc["usuario"],
                  p_senha=senha, p_admin=bool(loc["admin"]))
        return nuvem.rpc("dre_login", p_usuario=usuario, p_senha=senha)
    return ("Esse usuário existe só neste computador. Para levá-lo para a nuvem, um administrador precisa "
            "ter entrado no app neste PC; depois tente de novo.")


def _arq_passe():
    return os.path.join(banco.pasta(), "reabrir.json")


def deixar_passe(u):
    """Antes de reabrir por causa de uma atualização: quem já está logado entra direto (uso único, vale 2 min)."""
    try:
        import time
        with open(_arq_passe(), "w", encoding="utf-8") as f:
            json.dump({"u": u, "quando": time.time()}, f)
    except (OSError, TypeError, ValueError):
        pass


def apagar_passe():
    try:
        os.remove(_arq_passe())
    except OSError:
        pass


def usar_passe():
    """Devolve o usuário do passe (e apaga o arquivo), se ele foi deixado há menos de 2 minutos."""
    import time
    try:
        with open(_arq_passe(), encoding="utf-8") as f:
            d = json.load(f)
    except (OSError, ValueError):
        return None
    apagar_passe()
    u = d.get("u")
    if not isinstance(u, dict) or not u.get("usuario") or not 0 <= time.time() - float(d.get("quando") or 0) <= 120:
        return None
    return u


def guardar_cache(u, senha):
    """Guarda neste computador o login que deu certo na nuvem (para entrar mesmo sem internet)."""
    sal = secrets.token_hex(16)
    con = _con()
    try:
        with con:
            con.execute("INSERT INTO usuarios (usuario, nome, hash, sal, admin, criado_em) VALUES (?,?,?,?,?,?) "
                        "ON CONFLICT(usuario) DO UPDATE SET nome=excluded.nome, hash=excluded.hash, sal=excluded.sal, "
                        "admin=excluded.admin", (_norm(u["usuario"]), u["nome"], _hash(senha, sal), sal, int(bool(u.get("admin"))),
                                                 datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")))
    finally:
        con.close()


def ultimos_acessos(limite=30):
    con = _con()
    try:
        return list(con.execute("SELECT usuario, quando, ok FROM acessos ORDER BY id DESC LIMIT ?", (limite,)))
    finally:
        con.close()


def _arq_lembrar():
    return os.path.join(banco.pasta(), "login.json")


def lembrado():
    try:
        with open(_arq_lembrar(), encoding="utf-8") as f:
            return json.load(f).get("usuario", "")
    except (OSError, ValueError):
        return ""


def lembrar(usuario):
    try:
        with open(_arq_lembrar(), "w", encoding="utf-8") as f:
            json.dump({"usuario": _norm(usuario) if usuario else ""}, f)
    except OSError:
        pass


# ------------------------------------------------------------------ telas
def _campo(pai, rotulo, fonte, fonte_p, senha=False):
    tk.Label(pai, text=rotulo, bg=BRANCO, fg=MUDO, font=fonte_p).pack(anchor="w", pady=(10, 3))
    caixa = tk.Frame(pai, bg=CAMPO)
    caixa.pack(fill="x")
    v = tk.StringVar()
    e = tk.Entry(caixa, textvariable=v, font=fonte, bd=0, bg=CAMPO, fg=PRETO, highlightthickness=0, insertbackground=PRETO,
                 show="•" if senha else "")
    e.pack(side="left", fill="x", expand=True, padx=12, ipady=9)
    if senha:
        olho = tk.Label(caixa, text="mostrar", bg=CAMPO, fg=MUDO, font=fonte_p, cursor="hand2", padx=10)
        olho.pack(side="right")

        def alternar(ev):
            mostrando = e.cget("show") == ""
            e.configure(show="•" if mostrando else "")
            olho.configure(text="mostrar" if mostrando else "ocultar")
        olho.bind("<Button-1>", alternar)
    return v, e


class TelaLogin(tk.Toplevel):
    """Login (ou criação do primeiro acesso, se ainda não há usuários). ao_entrar(usuario) é chamado no sucesso."""

    def __init__(self, app, ao_entrar, ao_sair):
        super().__init__(app)
        self.app, self.ao_entrar, self.ao_sair = app, ao_entrar, ao_sair
        self.online = None                        # None = app sem nuvem configurada (só local)
        if nuvem.ativa():
            try:
                self.primeiro = not nuvem.rpc("dre_tem_usuarios", timeout=10)
                self.online = True
            except nuvem.ErroNuvem:
                self.online, self.primeiro = False, False
        else:
            self.primeiro = not tem_usuarios()
        self.erros, self.bloqueado_ate = 0, None
        self.title("DRE do Escritório – Entrar")
        self.configure(bg=FUNDO)
        self.resizable(False, False)
        fam = getattr(app, "fam", "Inter")
        self.f = (fam, 11)
        self.fp = (fam, 9)
        self.protocol("WM_DELETE_WINDOW", self.ao_sair)

        topo = tk.Frame(self, bg=PRETO, height=150)
        topo.pack(fill="x")
        topo.pack_propagate(False)
        try:
            from PIL import Image, ImageTk
            import relatorio
            im = Image.open(relatorio.asset("logo-completo-fundo-preto.png")).convert("RGBA")
            im = im.resize((int(im.width * 92 / im.height), 92), Image.LANCZOS)
            self._logo = ImageTk.PhotoImage(im)
            tk.Label(topo, image=self._logo, bg=PRETO).pack(expand=True)
        except Exception:
            tk.Label(topo, text="Ricardo Scharff", bg=PRETO, fg=BRANCO, font=(fam, 18, "bold")).pack(expand=True)

        corpo = tk.Frame(self, bg=BRANCO, padx=34, pady=22)
        corpo.pack(fill="both", expand=True, padx=22, pady=22)
        tk.Label(corpo, text="Criar o primeiro acesso" if self.primeiro else "Entrar", bg=BRANCO, fg=PRETO,
                 font=(fam, 18, "bold")).pack(anchor="w")
        sub = ("Este será o administrador do app." if self.primeiro else
               "Sem internet: entrando com o login guardado neste computador." if self.online is False else "DRE do Escritório")
        tk.Label(corpo, text=sub, bg=BRANCO, fg=ERRO if self.online is False else DOURADO, font=(fam, 10),
                 wraplength=330, justify="left").pack(anchor="w")
        if self.primeiro:
            self.v_nome, e_nome = _campo(corpo, "Nome", self.f, self.fp)
        self.v_user, self.e_user = _campo(corpo, "Nome de usuário", self.f, self.fp)
        self.v_senha, self.e_senha = _campo(corpo, "Senha", self.f, self.fp, senha=True)
        if self.primeiro:
            self.v_conf, _ = _campo(corpo, "Confirmar a senha", self.f, self.fp, senha=True)
        self.v_lembrar = tk.BooleanVar(value=True)
        if not self.primeiro:
            tk.Checkbutton(corpo, text="Lembrar meu usuário", variable=self.v_lembrar, bg=BRANCO, fg=PRETO,
                           activebackground=BRANCO, selectcolor=BRANCO, font=self.fp, bd=0, highlightthickness=0).pack(anchor="w", pady=(10, 0))
        self.lbl_erro = tk.Label(corpo, text="", bg=BRANCO, fg=ERRO, font=self.fp, wraplength=300, justify="center")
        self.lbl_erro.pack(anchor="w", pady=(8, 0))
        self.bt = tk.Label(corpo, text="Criar e entrar" if self.primeiro else "Entrar", bg=PRETO, fg=BRANCO,
                           font=(fam, 12, "bold"), pady=11, cursor="hand2")
        self.bt.pack(fill="x", pady=(14, 0))
        self.bt.bind("<Button-1>", lambda e: self.enviar())
        self.bind("<Return>", lambda e: self.enviar())

        self.update_idletasks()      # tamanho conforme o conteúdo, centralizado na tela
        L, A = 440, self.winfo_reqheight()
        self.geometry(f"{L}x{A}+{(self.winfo_screenwidth() - L) // 2}+{max(0, (self.winfo_screenheight() - A) // 2 - 30)}")
        u = lembrado()
        if self.primeiro:
            e_nome.focus_force()
        elif u:
            self.v_user.set(u)
            self.e_senha.focus_force()
        else:
            self.e_user.focus_force()
        self.lift()
        self.attributes("-topmost", True)
        self.after(300, lambda: self.attributes("-topmost", False))

    def enviar(self):
        agora = datetime.datetime.now()
        if self.bloqueado_ate and agora < self.bloqueado_ate:
            seg = int((self.bloqueado_ate - agora).total_seconds()) + 1
            self.lbl_erro.configure(text=f"Muitas tentativas. Aguarde {seg} s.")
            return
        if self.primeiro and self.v_senha.get() != self.v_conf.get():
            self.lbl_erro.configure(text="As senhas não são iguais.")
            return
        u = None
        if self.online:                                   # login pela nuvem
            self.bt.configure(text="Entrando...")
            self.update()
            try:
                if self.primeiro:
                    u = nuvem.rpc("dre_criar_primeiro", p_nome=self.v_nome.get(), p_usuario=self.v_user.get(),
                                  p_senha=self.v_senha.get())
                else:
                    u = nuvem.rpc("dre_login", p_usuario=self.v_user.get(), p_senha=self.v_senha.get())
                    if not u:                     # não existe na nuvem? pode ser um usuário do banco antigo deste PC
                        u = trazer_do_computador(self.v_user.get(), self.v_senha.get())
                        if isinstance(u, str):
                            self.lbl_erro.configure(text=u)
                            self.bt.configure(text="Entrar")
                            return
            except nuvem.SemConexao:
                self.online = False
                self.lbl_erro.configure(text="A internet caiu. Tente de novo: vou usar o login deste computador.")
                self.bt.configure(text="Entrar")
                return
            except nuvem.ErroNuvem as e:
                self.lbl_erro.configure(text=str(e))
                self.bt.configure(text="Criar e entrar" if self.primeiro else "Entrar")
                return
            self.bt.configure(text="Criar e entrar" if self.primeiro else "Entrar")
            if u:
                guardar_cache(u, self.v_senha.get())
                nuvem.guardar_token(u["usuario"], u["token"])
                u["online"] = True
        elif self.online is False:                        # sem internet: login guardado neste PC
            u = conferir(self.v_user.get(), self.v_senha.get())
            if u:
                u["token"], u["online"] = nuvem.token_guardado(u["usuario"]), False
        else:                                             # app sem nuvem (modo antigo, só local)
            if self.primeiro:
                try:
                    criar(self.v_user.get(), self.v_nome.get(), self.v_senha.get(), admin=True)
                except ValueError as e:
                    self.lbl_erro.configure(text=str(e).capitalize() + ".")
                    return
            u = conferir(self.v_user.get(), self.v_senha.get())
            if u:
                u["token"], u["online"] = None, False
        if not u:
            self.erros += 1
            self.v_senha.set("")
            if self.erros >= 5:
                self.bloqueado_ate = agora + datetime.timedelta(seconds=30)
                self.erros = 0
                self.lbl_erro.configure(text="Muitas tentativas. Aguarde 30 s.")
            else:
                self.lbl_erro.configure(text="Nome de usuário ou senha incorretos.")
            self.e_senha.focus_set()
            return
        lembrar(u["usuario"] if self.v_lembrar.get() else "")
        self.destroy()
        self.ao_entrar(u)


class GerenciarUsuarios(tk.Toplevel):
    """Usuários (na nuvem): criar (nome, nome de usuário e senha), redefinir senha, desativar/reativar."""

    def __init__(self, app):
        super().__init__(app)
        self.app = app
        self.token = (app.usuario or {}).get("token")
        self.title("Usuários")
        self.configure(bg=FUNDO, padx=20, pady=16)
        self.transient(app)
        self.geometry(f"640x440+{app.winfo_rootx() + 120}+{app.winfo_rooty() + 80}")
        fam = app.fam
        tk.Label(self, text="Usuários do app", bg=FUNDO, fg=PRETO, font=(fam, 16, "bold")).pack(anchor="w")
        tk.Label(self, text="Os usuários ficam na nuvem e valem nos dois computadores. As senhas ficam protegidas.",
                 bg=FUNDO, fg=MUDO, font=(fam, 9)).pack(anchor="w", pady=(0, 10))
        fr, self.tv = app._tree(self, ("Nome", "Nome de usuário", "Perfil", "Situação", "Criado em"), (170, 140, 110, 80, 100))
        fr.pack(fill="both", expand=True)
        bar = tk.Frame(self, bg=FUNDO)
        bar.pack(fill="x", pady=(10, 0))
        from app import Botao
        Botao(bar, "Novo usuário", self.novo, "preto", app.f_semi).pack(side="left")
        Botao(bar, "Redefinir senha", self.senha, "contorno", app.f_med).pack(side="left", padx=8)
        Botao(bar, "Desativar / reativar", self.ativar, "texto", app.f_med).pack(side="left")
        self.desenhar()

    def _rpc(self, fn, **k):
        if not self.token:
            messagebox.showwarning("Usuários", "Para mexer nos usuários é preciso estar conectado à internet.", parent=self)
            return None
        try:
            return nuvem.rpc(fn, p_token=self.token, **k)
        except nuvem.ErroNuvem as e:
            messagebox.showwarning("Usuários", str(e), parent=self)
            raise

    def desenhar(self):
        self.tv.delete(*self.tv.get_children())
        try:
            lst = self._rpc("dre_listar_usuarios") or []
        except nuvem.ErroNuvem:
            return
        for i, u in enumerate(lst):
            c = u["criado_em"]
            self.tv.insert("", "end", iid=u["usuario"], values=(u["nome"], u["usuario"], "Administrador" if u["admin"] else "Usuário",
                                                                "ativo" if u["ativo"] else "desativado",
                                                                f"{c[8:10]}/{c[5:7]}/{c[:4]}"), tags=("par",) if i % 2 else ())

    def novo(self):
        from app import Dialogo
        d = Dialogo(self.app, "Novo usuário", [("Nome", "nome", "entry", "", None), ("Nome de usuário", "usuario", "entry", "", None),
                                               ("Senha", "senha", "senha", "", None),
                                               ("Perfil", "perfil", "combo", "Administrador", ["Administrador", "Usuário"])], ("Criar",))
        r = d.resultado
        if not r:
            return
        try:
            self._rpc("dre_criar_usuario", p_nome=r["nome"], p_usuario=r["usuario"], p_senha=r["senha"],
                      p_admin=r.get("perfil") == "Administrador")
        except nuvem.ErroNuvem:
            return
        messagebox.showinfo("Novo usuário", f"Usuário criado. Entre com o nome de usuário \"{r['usuario'].strip().lower()}\" "
                            "e a senha definida.", parent=self)
        self.desenhar()

    def _sel(self):
        s = self.tv.selection()
        if not s:
            messagebox.showinfo("Usuários", "Selecione um usuário na lista.", parent=self)
        return s[0] if s else None

    def senha(self):
        u = self._sel()
        if not u:
            return
        from app import Dialogo
        d = Dialogo(self.app, f"Nova senha – {u}", [("Nova senha", "senha", "senha", "", None)], ("Salvar",))
        if d.resultado:
            try:
                self._rpc("dre_redefinir_senha", p_usuario=u, p_nova=d.resultado["senha"])
            except nuvem.ErroNuvem:
                return
            messagebox.showinfo("Redefinir senha", "Senha alterada.", parent=self)

    def ativar(self):
        u = self._sel()
        if not u:
            return
        ativo = self.tv.item(u, "values")[3] == "ativo"
        if messagebox.askyesno("Usuários", f"{'Desativar' if ativo else 'Reativar'} o usuário {u}?", parent=self):
            try:
                self._rpc("dre_ativar_usuario", p_usuario=u, p_ativo=not ativo)
            except nuvem.ErroNuvem:
                return
            self.desenhar()
