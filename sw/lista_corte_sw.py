"""Lista & Corte — auxiliar do SOLIDWORKS.

A página (GitHub Pages ou index.html local) não consegue abrir .SLDASM/.SLDPRT: só o SOLIDWORKS lê esses
arquivos. Este programa fica rodando no PC e atende a página em http://127.0.0.1:47321:

  GET  /status          versão, protocolo e se há atualização
  POST /escolher        abre a janela do Windows para escolher peça(s)/montagem(ns); devolve os caminhos
  POST /ler             {"caminhos": [...]} → começa a leitura; devolve {"job": id}
  GET  /job/<id>        andamento; no fim, {"estado": "ok", "listas": [{"fonte", "tabela", "avisos"}]}
  POST /atualizar       baixa a versão nova (GitHub Releases) e reinicia

Atualização automática: ao abrir (e a cada 6 h) confere a última release do repositório; se houver versão
nova, baixa o .exe, troca o arquivo e reinicia sozinho. A página, por sua vez, confere o PROTOCOLO: se ela
precisar de um auxiliar mais novo, mostra o botão "Atualizar auxiliar".

Uso pela linha de comando (sem a página):
  lista-corte-sw.exe                       servidor (o normal)
  lista-corte-sw.exe --ler ARQ [ARQ ...]   imprime a tabela (TSV) — também serve para testar
"""
import json
import os
import queue
import re
import sys
import threading
import time
import traceback
import urllib.request
import uuid
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

VERSAO = "1.0.0"
# sobe quando a conversa com a página muda de um jeito que a página antiga/nova precisa saber
PROTOCOLO = 1
PORTA = 47321
REPO = "matheusmerlim1/lista-corte-web"
NOME_EXE = "lista-corte-sw.exe"
ORIGENS = re.compile(r"^(https://matheusmerlim1\.github\.io|null|http://(localhost|127\.0\.0\.1)(:\d+)?|file://.*)$")


def log(msg):
    print(time.strftime("%H:%M:%S"), msg, flush=True)


# ---------------------------------------------------------------- atualização automática

def _versao_tupla(v):
    return tuple(int(x) for x in re.findall(r"\d+", v)[:3]) or (0,)


def ultima_release():
    """(versão, url do .exe) da última release, ou None (sem internet, sem release)."""
    req = urllib.request.Request("https://api.github.com/repos/%s/releases/latest" % REPO,
                                 headers={"Accept": "application/vnd.github+json", "User-Agent": "lista-corte-sw"})
    with urllib.request.urlopen(req, timeout=10) as r:
        d = json.load(r)
    tag = d.get("tag_name", "")
    for a in d.get("assets", []):
        if a.get("name", "").lower() == NOME_EXE:
            return tag.split("v")[-1], a["browser_download_url"]
    return None


ESTADO_ATUALIZACAO = {"disponivel": False, "versao": None, "erro": None}


def conferir_atualizacao():
    try:
        r = ultima_release()
        if r and _versao_tupla(r[0]) > _versao_tupla(VERSAO):
            ESTADO_ATUALIZACAO.update(disponivel=True, versao=r[0], url=r[1], erro=None)
        else:
            ESTADO_ATUALIZACAO.update(disponivel=False, versao=r[0] if r else None, erro=None)
    except Exception as e:
        ESTADO_ATUALIZACAO.update(erro=str(e))
    return ESTADO_ATUALIZACAO


def aplicar_atualizacao():
    """Troca o .exe pela versão nova e reinicia. Só no .exe (rodando como .py, só avisa)."""
    if not ESTADO_ATUALIZACAO.get("disponivel"):
        return False
    if not getattr(sys, "frozen", False):
        log("Há versão nova (%s), mas rodando como .py: atualize com git pull." % ESTADO_ATUALIZACAO["versao"])
        return False
    exe = sys.executable
    novo = exe + ".novo"
    log("Baixando a versão %s…" % ESTADO_ATUALIZACAO["versao"])
    req = urllib.request.Request(ESTADO_ATUALIZACAO["url"], headers={"User-Agent": "lista-corte-sw"})
    with urllib.request.urlopen(req, timeout=120) as r, open(novo, "wb") as f:
        f.write(r.read())
    velho = exe + ".old"
    try:
        os.remove(velho)
    except OSError:
        pass
    os.replace(exe, velho)            # o Windows deixa renomear o .exe em uso
    os.replace(novo, exe)
    log("Atualizado. Reiniciando…")
    import subprocess
    subprocess.Popen([exe, "--depois-de-atualizar"], creationflags=getattr(subprocess, "CREATE_NEW_CONSOLE", 0))
    SW.fechar()
    os._exit(0)


def limpar_versao_antiga():
    if getattr(sys, "frozen", False):
        try:
            os.remove(sys.executable + ".old")
        except OSError:
            pass


# ---------------------------------------------------------------- trabalho no SOLIDWORKS (uma thread só)

class _SWNulo:
    def fechar(self):
        pass


SW = _SWNulo()
JOBS = {}
FILA = queue.Queue()


def _ler_caminhos(caminhos, job):
    import pythoncom
    import leitor_sw
    import tabela
    global SW
    pythoncom.CoInitialize()
    if not isinstance(SW, leitor_sw.SolidWorks):
        SW = leitor_sw.SolidWorks(log=log)
    job["msg"] = "Abrindo o SOLIDWORKS…"
    sw = SW.garantir()
    listas = []
    for i, cam in enumerate(caminhos, 1):
        nome = os.path.basename(cam)
        job["msg"] = "Lendo %s (%d de %d)…" % (nome, i, len(caminhos))

        def prog(feito, total, peca, nome=nome):
            job["msg"] = "%s — componente %d de %d: %s" % (nome, feito, total, peca)
            job["progresso"] = feito / total if total else None

        lt = leitor_sw.Leitor(sw, log=log, progresso=prog)
        try:
            regs = lt.ler_arquivo(cam)
            t = tabela.montar(regs, tabela.UNIDADES)
            listas.append({"fonte": nome, "caminho": cam, "tabela": t["tabela"], "avisos": lt.avisos})
            log("%s: %d linha(s)" % (nome, t["pecas"]))
        except Exception as e:
            log("%s: ERRO %s" % (nome, e))
            listas.append({"fonte": nome, "caminho": cam, "erro": str(e)})
    return listas


def _trabalhador():
    while True:
        job, caminhos = FILA.get()
        try:
            job["listas"] = _ler_caminhos(caminhos, job)
            job["estado"] = "ok"
        except Exception as e:
            traceback.print_exc()
            job.update(estado="erro", erro=str(e))
        job["fim"] = time.time()


def escolher_arquivos():
    import tkinter as tk
    from tkinter import filedialog
    raiz = tk.Tk(); raiz.withdraw(); raiz.attributes("-topmost", True)
    try:
        r = filedialog.askopenfilenames(parent=raiz, title="Lista & Corte — escolha a montagem ou peça do SOLIDWORKS",
                                        filetypes=[("SOLIDWORKS", "*.sldasm *.sldprt"), ("Montagem", "*.sldasm"),
                                                   ("Peça", "*.sldprt")])
    finally:
        raiz.destroy()
    return [os.path.normpath(c) for c in (r or ())]


_DIALOGO = threading.Lock()


# ---------------------------------------------------------------- HTTP

class Atendente(BaseHTTPRequestHandler):
    def log_message(self, *a):
        pass

    def _origem_ok(self):
        o = self.headers.get("Origin")
        return o is None or bool(ORIGENS.match(o))

    def _cors(self):
        o = self.headers.get("Origin")
        if o and ORIGENS.match(o):
            self.send_header("Access-Control-Allow-Origin", o)
            self.send_header("Vary", "Origin")
        self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "Content-Type")
        self.send_header("Access-Control-Allow-Private-Network", "true")

    def _json(self, d, codigo=200):
        b = json.dumps(d, ensure_ascii=False).encode("utf-8")
        self.send_response(codigo)
        self._cors()
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(b)))
        self.end_headers()
        self.wfile.write(b)

    def _corpo(self):
        n = int(self.headers.get("Content-Length") or 0)
        if not n:
            return {}
        try:
            return json.loads(self.rfile.read(n).decode("utf-8"))
        except ValueError:
            return {}

    def do_OPTIONS(self):
        self.send_response(204 if self._origem_ok() else 403)
        self._cors()
        self.end_headers()

    def do_GET(self):
        if not self._origem_ok():
            return self._json({"erro": "origem não permitida"}, 403)
        if self.path == "/status":
            return self._json({"app": "lista-corte-sw", "versao": VERSAO, "protocolo": PROTOCOLO,
                               "solidworks": bool(getattr(SW, "sw", None)),
                               "atualizacao": {k: v for k, v in ESTADO_ATUALIZACAO.items() if k != "url"},
                               "exe": bool(getattr(sys, "frozen", False))})
        m = re.match(r"^/job/([0-9a-f]+)$", self.path)
        if m:
            job = JOBS.get(m.group(1))
            if not job:
                return self._json({"erro": "leitura não encontrada"}, 404)
            return self._json({k: v for k, v in job.items() if k != "fim"})
        self._json({"erro": "não encontrado"}, 404)

    def do_POST(self):
        if not self._origem_ok():
            return self._json({"erro": "origem não permitida"}, 403)
        corpo = self._corpo()
        if self.path == "/escolher":
            if not _DIALOGO.acquire(blocking=False):
                return self._json({"erro": "a janela de escolha já está aberta"}, 409)
            try:
                return self._json({"caminhos": escolher_arquivos()})
            finally:
                _DIALOGO.release()
        if self.path == "/ler":
            caminhos = [c for c in corpo.get("caminhos") or [] if isinstance(c, str)]
            caminhos = [c for c in caminhos if c.lower().endswith((".sldasm", ".sldprt"))]
            if not caminhos:
                return self._json({"erro": "nenhum arquivo .sldasm/.sldprt informado"}, 400)
            jid = uuid.uuid4().hex[:12]
            JOBS[jid] = {"estado": "lendo", "msg": "Na fila…", "progresso": None}
            FILA.put((JOBS[jid], caminhos))
            return self._json({"job": jid})
        if self.path == "/atualizar":
            conferir_atualizacao()
            if not ESTADO_ATUALIZACAO.get("disponivel"):
                return self._json({"ok": False, "msg": "já está na versão mais nova (%s)" % VERSAO})
            self._json({"ok": True, "msg": "atualizando para %s — o auxiliar reinicia sozinho" % ESTADO_ATUALIZACAO["versao"]})
            threading.Thread(target=aplicar_atualizacao, daemon=True).start()
            return
        self._json({"erro": "não encontrado"}, 404)


def _vigia_atualizacao():
    """A cada 6 h: se houver versão nova e nenhuma leitura em andamento, atualiza sozinho."""
    while True:
        time.sleep(6 * 3600)
        conferir_atualizacao()
        ocupado = any(j.get("estado") == "lendo" for j in JOBS.values())
        if ESTADO_ATUALIZACAO.get("disponivel") and not ocupado:
            try:
                aplicar_atualizacao()
            except Exception as e:
                log("Falha ao atualizar: %s" % e)


def _ao_fechar_janela():
    """Fechar a janela preta (ou Ctrl+C / logoff) fecha também o SOLIDWORKS que o auxiliar abriu."""
    try:
        import win32api

        def tratar(evento):
            SW.fechar()
            return False
        win32api.SetConsoleCtrlHandler(tratar, True)
    except Exception:
        pass
    import atexit
    atexit.register(lambda: SW.fechar())


def servidor():
    limpar_versao_antiga()
    _ao_fechar_janela()
    log("Lista & Corte — auxiliar do SOLIDWORKS %s" % VERSAO)
    conferir_atualizacao()
    if ESTADO_ATUALIZACAO.get("disponivel"):
        try:
            aplicar_atualizacao()
        except Exception as e:
            log("Falha ao atualizar (%s): seguindo com a %s." % (e, VERSAO))
    elif ESTADO_ATUALIZACAO.get("erro"):
        log("Sem conferir atualização (%s)." % ESTADO_ATUALIZACAO["erro"])
    try:
        srv = ThreadingHTTPServer(("127.0.0.1", PORTA), Atendente)
    except OSError:
        log("A porta %d já está em uso: o auxiliar já está aberto?" % PORTA)
        time.sleep(8)
        return
    threading.Thread(target=_trabalhador, daemon=True).start()
    threading.Thread(target=_vigia_atualizacao, daemon=True).start()
    log("Pronto. Abra a página e use o botão “Ler do SOLIDWORKS”. Deixe esta janela aberta (fechar = sair).")
    log("https://%s.github.io/%s/" % tuple(REPO.split("/")))
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        SW.fechar()


def linha_de_comando(caminhos):
    job = {}
    listas = _ler_caminhos([os.path.abspath(c) for c in caminhos], job)
    for l in listas:
        print("#", l["fonte"], l.get("erro", ""))
        for a in l.get("avisos", []):
            print("# aviso:", a)
        for linha in l.get("tabela", []):
            print("\t".join(str(c) for c in linha))
    SW.fechar()


if __name__ == "__main__":
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    if len(sys.argv) > 2 and sys.argv[1] == "--ler":
        linha_de_comando(sys.argv[2:])
    else:
        servidor()
