"""Sincronização do app com a nuvem (roda em segundo plano, sem travar a tela)."""
import copy
import datetime
import json
import queue
import threading
import tkinter as tk
from tkinter import messagebox

import backup as bk
import banco
import nucleo as n
import nuvem as nv

INTERVALO = 15000      # ms entre sincronizações


class Sincronia:
    def __init__(self, app):
        self.app = app
        self.token = None
        self.estado = nv.ler_estado()
        self.ocupado = False
        self.pausada = False
        self._job = None
        self._fila = queue.Queue()
        self.situacao = "desligada"
        self.ultimo_ok = None
        self.pendentes = 0

    # ---------------------------------------------------------------- utilidades
    def _em_segundo_plano(self, tarefa, depois):
        """Roda tarefa() numa thread e depois(resultado, erro) na tela."""
        def rodar():
            try:
                self._fila.put((depois, tarefa(), None))
            except Exception as e:  # noqa
                self._fila.put((depois, None, e))
        threading.Thread(target=rodar, daemon=True).start()
        self._esperar()

    def _esperar(self):
        try:
            depois, res, erro = self._fila.get_nowait()
        except queue.Empty:
            self.app.after(150, self._esperar)
            return
        depois(res, erro)

    def _status(self, txt):
        self.situacao = txt
        try:
            self.app.atualizar_status_nuvem()
        except Exception:
            pass

    def _erro(self, e):
        self.ocupado = False
        if isinstance(e, nv.SessaoInvalida):
            self.pausada = True
            self._status("sessão expirou – clique em Sair e entre de novo")
        elif isinstance(e, nv.SemConexao):
            self._status("sem internet – as alterações ficam guardadas e vão quando a conexão voltar")
            self._proximo()
        else:
            self._status(f"erro: {e}")
            self._proximo()

    def _proximo(self, atraso=INTERVALO):
        if self._job:
            self.app.after_cancel(self._job)
        self._job = self.app.after(atraso, self.ciclo)

    def agendar(self, atraso=3000):
        """Chamado depois de cada alteração: envia em poucos segundos."""
        if self.token and not self.pausada:
            self._proximo(atraso)

    def envio_final(self):
        """Ao fechar o app: envia na hora o que faltou (sem esperar o ciclo). Sem internet, fica para a próxima vez."""
        if not self.token or self.pausada or not self.estado.get("iniciado"):
            return
        est = self.estado
        try:
            locais = nv.partes_locais(self.app.cfg)
            for ch, val in locais.items():
                if ch in est["base"] and nv._hash(val) == nv._hash(est["base"].get(ch)):
                    continue
                r = nv.rpc("dre_gravar", timeout=15, p_token=self.token, p_chave=ch, p_dados=val,
                           p_versao_base=est["versoes"].get(ch, 0))
                if r and not r.get("conflito"):
                    dif = nv.diferenca(est["base"].get(ch), val)
                    if not nv.irrelevante(dif) and not ch.startswith("mes" + nv.SEP):   # meses: o app já registra "salvou o mês"
                        nv.enfileirar_acao("incluiu" if est["base"].get(ch) is None else "alterou", nv.descrever(ch), dif)
                    est["versoes"][ch], est["base"][ch] = r["versao"], copy.deepcopy(val)
            nv.gravar_estado(est)
            nv.enviar_acoes(self.token)
        except nv.ErroNuvem:
            pass

    def parar(self):
        if self._job:
            self.app.after_cancel(self._job)
        self._job, self.token = None, None
        self._status("desligada")

    # ---------------------------------------------------------------- início
    def iniciar(self, token):
        self.token, self.pausada = token, False
        if not token:
            self._status("sem internet – usando os dados deste computador")
            return
        self._status("conectando...")
        if self.estado.get("iniciado"):
            if not self.estado.get("conferido_234"):
                # Até a 2.3.3 o "último enviado" podia mudar junto com os dados da tela, e lançamentos ficavam presos
                # no computador. Uma vez só: esquece o "último enviado"; o ciclo envia o que está aqui e, se a nuvem
                # tiver mudado, junta os dois lados (sem apagar o que só um deles tem).
                self.estado["base"] = {}
                self.estado["conferido_234"] = True
                nv.gravar_estado(self.estado)
                nv.registrar_erro("conferência única da 2.3.4: reenviando e juntando os dados deste computador")
            self.ciclo()
            return
        self.ocupado = True
        self._em_segundo_plano(lambda: nv.rpc("dre_ler", timeout=60, p_token=self.token, p_desde=None) or [],
                               self._primeira_vez)

    def _primeira_vez(self, linhas, erro):
        self.ocupado = False
        if erro:
            return self._erro(erro)
        app = self.app
        locais = nv.partes_locais(app.cfg)
        tem_local = bool(banco.chaves("mes:")) or any(
            k.startswith("cfg|livros") or k.startswith("cfg|pagamentos") for k in locais)
        if not linhas:
            # nuvem vazia: este é o computador com os dados (usuário 1) -> envio inicial
            if not tem_local and not messagebox.askyesno(
                    "Nuvem", "A nuvem está vazia e este computador quase não tem dados.\n\n"
                    "Enviar mesmo assim as regras e categorias deste computador?", parent=app):
                self.pausada = True
                self._status("envio inicial pendente")
                return
            if tem_local and not messagebox.askyesno(
                    "Enviar dados para a nuvem",
                    "A nuvem do escritório ainda está vazia.\n\nEnviar agora TODOS os dados deste computador "
                    "(meses salvos, Livro Caixa, Pagamentos, Cartão, regras, categorias...)?\n\n"
                    "Antes, o app faz um backup completo aqui. Depois disso, os dados ficam compartilhados "
                    "e tudo o que cada um fizer fica registrado.", parent=app):
                self.pausada = True
                self._status("envio inicial pendente (clique em Sincronizar agora para enviar)")
                return
            try:
                bk.fazer_backup()
            except Exception:
                pass
            self._status("enviando os dados iniciais...")
            self.ocupado = True
            envios = list(locais.items())

            def enviar():
                res = {}
                for ch, val in envios:
                    res[ch] = nv.rpc("dre_gravar", timeout=60, p_token=self.token, p_chave=ch, p_dados=val, p_versao_base=None)
                return res

            def fim(res, erro):
                self.ocupado = False
                if erro:
                    return self._erro(erro)
                for ch, val in envios:
                    self.estado["versoes"][ch] = res[ch]["versao"]
                    self.estado["base"][ch] = copy.deepcopy(val)
                self.estado["iniciado"] = True
                self.estado["conferido_234"] = True
                nv.gravar_estado(self.estado)
                app.registrar("enviou os dados iniciais para a nuvem", None,
                              {"partes": len(envios), "meses": [k[4:] for k in banco.chaves("mes:")]})
                messagebox.showinfo("Nuvem", f"Pronto! {len(envios)} partes dos dados foram enviadas para a nuvem.\n\n"
                                    "A partir de agora os dados são compartilhados.", parent=app)
                self.ciclo()
            self._em_segundo_plano(enviar, fim)
            return
        # a nuvem já tem os dados do escritório: este computador passa a usar os dados dela
        if tem_local:
            messagebox.showinfo("Nuvem", "A nuvem já tem os dados do escritório.\n\nEste computador vai passar a usar "
                                "os dados da nuvem. Antes, o app faz um backup dos dados daqui (fica na aba Backup).",
                                parent=app)
            try:
                bk.fazer_backup()
            except Exception:
                pass
        remotos = {r["chave"]: r for r in linhas}
        novo_cfg = {}
        for k in banco.chaves("mes:"):
            if "mes|" + k[4:] not in remotos or remotos["mes|" + k[4:]]["excluido"]:
                nv.aplicar_parte(novo_cfg, "mes|" + k[4:], None, excluir=True)
        desde = None
        for ch, r in remotos.items():
            if not r["excluido"]:
                nv.aplicar_parte(novo_cfg, ch, copy.deepcopy(r["dados"]))
                self.estado["base"][ch] = r["dados"]
            self.estado["versoes"][ch] = r["versao"]
            desde = max(desde or r["atualizado_em"], r["atualizado_em"])
        app.cfg = novo_cfg
        n.salvar_config(app.cfg)
        app.cfg = n.carregar_config()        # completa o que faltar com os padrões
        self.estado["desde"] = desde
        self.estado["iniciado"] = True
        self.estado["conferido_234"] = True
        nv.gravar_estado(self.estado)
        app.recarregar_da_nuvem(set(remotos))
        self.ciclo()

    # ---------------------------------------------------------------- ciclo normal
    def ciclo(self):
        self._job = None
        if not self.token or self.pausada:
            return
        if self.ocupado:
            self._proximo(2000)
            return
        self.ocupado = True
        self._status("sincronizando...")
        desde = self.estado.get("desde")
        if desde:
            try:
                d = nv.data_iso(desde) - datetime.timedelta(seconds=3)
                desde = d.isoformat()
            except (ValueError, TypeError):
                desde = None

        def baixar():
            nv.enviar_acoes(self.token)
            return nv.rpc("dre_ler", timeout=60, p_token=self.token, p_desde=desde) or []
        self._em_segundo_plano(baixar, self._aplicar_baixados)

    def _aplicar_baixados(self, linhas, erro):
        if erro:
            return self._erro(erro)
        app, est = self.app, self.estado
        nv.limpar_lixo(app.cfg)
        locais = nv.partes_locais(app.cfg)
        aplicados, juntados, desde = [], [], est.get("desde")
        meu_nome = (app.usuario or {}).get("nome")
        for r in linhas:
            ch, v = r["chave"], r["versao"]
            desde = max(desde or r["atualizado_em"], r["atualizado_em"])
            if v <= est["versoes"].get(ch, 0):
                continue
            try:
                base, local = est["base"].get(ch), locais.get(ch)
                remoto = None if r["excluido"] else r["dados"]
                if local == base:
                    resultado = remoto
                elif remoto is None:
                    resultado = local                   # excluído lá, mas mexido aqui: fica (vai de novo)
                else:
                    resultado = nv.juntar(base, local, remoto)
                    juntados.append(nv.descrever(ch))
                nv.aplicar_parte(app.cfg, ch, copy.deepcopy(resultado), excluir=resultado is None)
                est["versoes"][ch] = v
                if remoto is None:
                    est["base"].pop(ch, None)
                else:
                    est["base"][ch] = copy.deepcopy(remoto)
                aplicados.append((ch, r.get("autor") or "outro usuário"))
            except Exception as e:                      # uma parte com problema não trava as outras
                nv.registrar_erro(f"ao aplicar {ch}: {type(e).__name__}: {e}")
        est["desde"] = desde
        nv.gravar_estado(est)
        if aplicados:
            # grava e redesenha sempre: também quando é o mesmo usuário entrando em outro computador
            n.salvar_config(app.cfg)
            app.recarregar_da_nuvem({c for c, _ in aplicados})
            nomes = sorted({nv.descrever(c) for c, _ in aplicados})
            autores = sorted({a for _, a in aplicados})
            quem = " e ".join(autores) + (" (em outro computador)" if autores == [meu_nome] else "")
            app._aviso(f"{quem} atualizou: {', '.join(nomes[:3])}{'...' if len(nomes) > 3 else ''}")
        if juntados:
            app.registrar("juntou alterações feitas ao mesmo tempo", ", ".join(sorted(set(juntados)))[:200], None)
        self._enviar()

    def _enviar(self):
        app, est = self.app, self.estado
        locais = nv.partes_locais(app.cfg)
        envios = [(ch, val, est["versoes"].get(ch, 0)) for ch, val in locais.items()
                  if ch not in est["base"] or nv._hash(val) != nv._hash(est["base"].get(ch))]
        apagar = [(ch, est["versoes"].get(ch, 0)) for ch in list(est["base"]) if ch not in locais]
        self.pendentes = len(envios) + len(apagar)
        if not envios and not apagar:
            return self._fim_ciclo(None, None)
        antes = {ch: est["base"].get(ch) for ch, _, _ in envios}
        antes.update({ch: est["base"].get(ch) for ch, _ in apagar})

        def subir():
            res = []
            for ch, val, ver in envios:
                res.append(("gravar", ch, val, nv.rpc("dre_gravar", timeout=60, p_token=self.token, p_chave=ch,
                                                     p_dados=val, p_versao_base=ver)))
            for ch, ver in apagar:
                res.append(("apagar", ch, None, nv.rpc("dre_apagar", timeout=30, p_token=self.token, p_chave=ch,
                                                      p_versao_base=ver)))
            return res

        def depois(res, erro):
            if erro:
                return self._erro(erro)
            conflitos = []
            for tipo, ch, val, r in res:
                if r.get("conflito"):
                    remoto = None if r.get("excluido") else r.get("dados")
                    base = est["base"].get(ch)
                    local = nv.partes_locais(app.cfg).get(ch)
                    resultado = nv.juntar(base, local, remoto) if remoto is not None else local
                    nv.aplicar_parte(app.cfg, ch, copy.deepcopy(resultado), excluir=resultado is None)
                    est["versoes"][ch] = r["versao"]
                    if remoto is None:
                        est["base"].pop(ch, None)
                    else:
                        est["base"][ch] = copy.deepcopy(remoto)
                    conflitos.append((ch, r.get("autor") or "outro usuário"))
                    continue
                if tipo == "apagar":
                    if not ch.startswith("mes" + nv.SEP):          # excluir mês já é registrado pelo app
                        nv.enfileirar_acao("excluiu", nv.descrever(ch), nv.diferenca(antes.get(ch), None)
                                           if isinstance(antes.get(ch), (list, dict)) else None)
                    est["base"].pop(ch, None)
                else:
                    dif = nv.diferenca(antes.get(ch), val)
                    if not nv.irrelevante(dif) and not ch.startswith("mes" + nv.SEP):   # meses: o app já registra "salvou o mês"
                        nv.enfileirar_acao("incluiu" if antes.get(ch) is None else "alterou", nv.descrever(ch), dif)
                    est["base"][ch] = copy.deepcopy(val)
                est["versoes"][ch] = r["versao"]
            nv.gravar_estado(est)
            if conflitos:
                n.salvar_config(app.cfg)
                app.recarregar_da_nuvem({c for c, _ in conflitos})
                quem = sorted({a for _, a in conflitos})
                app._aviso(f"{' e '.join(quem)} mexeu ao mesmo tempo em {nv.descrever(conflitos[0][0])}: as duas mudanças foram juntadas")
                self.ocupado = False
                self._proximo(1500)
                return
            self._fim_ciclo(None, None)
        self._em_segundo_plano(subir, depois)

    def _fim_ciclo(self, _r, _e):
        def mandar_acoes():
            return nv.enviar_acoes(self.token)

        def fim(_res, erro):
            self.ocupado = False
            self.pendentes = 0
            if erro and not isinstance(erro, nv.SemConexao):
                return self._erro(erro)
            self.ultimo_ok = datetime.datetime.now()
            self._status(f"sincronizado às {self.ultimo_ok:%H:%M}")
            self._proximo()
        self._em_segundo_plano(mandar_acoes, fim)
