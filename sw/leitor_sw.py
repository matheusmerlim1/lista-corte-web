"""Leitura da lista de material no SOLIDWORKS, SOMENTE LEITURA (nada é salvo).

- O auxiliar abre um SOLIDWORKS PRÓPRIO (processo novo, janela pequena e minimizada) e só conversa com ele;
  o SOLIDWORKS em que o usuário trabalha nunca é tocado.
- Montagem: percorre todos os componentes, subconjuntos inclusive (sem suprimidos, sem "excluir da lista de
  materiais", sem envelopes). Cada ocorrência conta 1.
- Peça soldada (weldment) ou chapa metálica: cada item da cut list vira uma linha, com as propriedades do item
  (Title/TitlePT, Spec/SpecPT, Material, LENGTH, Mass...) e quantidade = corpos do item × ocorrências da peça.
- Peça comum: propriedades do arquivo + as da configuração usada (a da configuração vale mais).
"""
import os
import re
import subprocess
import sys
import time


def _gen_path():
    """No .exe o cache do makepy precisa de pasta gravável."""
    if getattr(sys, "frozen", False):
        import win32com
        p = os.path.join(os.environ.get("LOCALAPPDATA", os.path.expanduser("~")), "ListaCorteSW", "gen_py")
        os.makedirs(p, exist_ok=True)
        win32com.__gen_path__ = p
        import win32com.gen_py
        win32com.gen_py.__path__ = [p]


_gen_path()
import pythoncom                    # noqa: E402
import win32com.client              # noqa: E402

SW_TLB = "{83A33D31-27C5-11CE-BFD4-00400513BB57}"
_MOD = None

# swUserPreferenceIntegerValue_e (swconst.tlb): unidade linear e de massa do documento
SW_UNITS_LINEAR = 47
SW_UNITS_MASSA = 259
# swLengthUnit_e → fator para mm; swUnitsMassPropMass_e → fator para kg
PARA_MM = {0: 1.0, 1: 10.0, 2: 1000.0, 3: 25.4, 4: 304.8, 5: 304.8}
PARA_KG = {1: 1e-6, 2: 1e-3, 3: 1.0, 4: 0.45359237}
# propriedades convertidas para a unidade fixa da tabela (o título leva a unidade: "LENGTH (mm)")
PROPS_COMPRIMENTO = {"length", "total length", "comprimento"}
PROPS_MASSA = {"mass", "massa"}
PREFIXO_PECA = "Peça · "


def tlb():
    """Wrapper tipado (makepy) da type library do SOLIDWORKS instalada (a versão mais nova)."""
    global _MOD
    if _MOD is None:
        import winreg
        vers = []
        try:
            k = winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"TypeLib\%s" % SW_TLB)
            i = 0
            while True:
                try:
                    vers.append(winreg.EnumKey(k, i)); i += 1
                except OSError:
                    break
        except OSError:
            raise RuntimeError("SOLIDWORKS não está instalado neste computador (type library não encontrada).")
        ult = max(vers, key=lambda v: [int(x, 16) for x in v.split(".")])
        ma, mi = [int(x, 16) for x in ult.split(".")]
        _MOD = win32com.client.gencache.EnsureModule(SW_TLB, 0, ma, mi)
    return _MOD


def cast(nome, x):
    return getattr(tlb(), nome)(getattr(x, "_oleobj_", x))


def _tupla(r, i=0):
    """Método com parâmetro de saída devolve tupla no makepy; sem ele, o valor puro."""
    return r[i] if isinstance(r, tuple) else r


# ---------------------------------------------------------------- SOLIDWORKS próprio

def _instancias():
    """{pid: ISldWorks} dos SOLIDWORKS registrados na Running Object Table."""
    out = {}
    rot = pythoncom.GetRunningObjectTable(); ctx = pythoncom.CreateBindCtx(0)
    for mk in rot.EnumRunning():
        try:
            n = mk.GetDisplayName(ctx, None)
        except Exception:
            continue
        if not n.startswith("SolidWorks_PID_"):
            continue
        try:
            sw = win32com.client.Dispatch(rot.GetObject(mk).QueryInterface(pythoncom.IID_IDispatch))
            out[int(n.rsplit("_", 1)[1])] = cast("ISldWorks", sw)
        except Exception:
            continue
    return out


def _exe_solidworks():
    import winreg
    clsid = winreg.QueryValue(winreg.HKEY_CLASSES_ROOT, r"SldWorks.Application\CLSID")
    cmd = winreg.QueryValue(winreg.HKEY_CLASSES_ROOT, r"CLSID\%s\LocalServer32" % clsid)
    exe = cmd.split('"')[1] if cmd.startswith('"') else cmd.split(" /")[0]
    if not os.path.exists(exe):
        raise RuntimeError("SLDWORKS.exe não encontrado (%s)" % exe)
    return exe


def _pai(pid):
    """PID do processo pai (para reconhecer o SOLIDWORKS que EU lancei)."""
    import ctypes
    from ctypes import wintypes as wt

    class PE(ctypes.Structure):
        _fields_ = [("dwSize", wt.DWORD), ("cntUsage", wt.DWORD), ("th32ProcessID", wt.DWORD),
                    ("th32DefaultHeapID", ctypes.c_size_t), ("th32ModuleID", wt.DWORD), ("cntThreads", wt.DWORD),
                    ("th32ParentProcessID", wt.DWORD), ("pcPriClassBase", ctypes.c_long), ("dwFlags", wt.DWORD),
                    ("szExeFile", ctypes.c_wchar * 260)]
    k32 = ctypes.WinDLL("kernel32")
    snap = k32.CreateToolhelp32Snapshot(2, 0)
    pe = PE(); pe.dwSize = ctypes.sizeof(PE)
    try:
        ok = k32.Process32FirstW(snap, ctypes.byref(pe))
        while ok:
            if pe.th32ProcessID == pid:
                return pe.th32ParentProcessID
            ok = k32.Process32NextW(snap, ctypes.byref(pe))
    finally:
        k32.CloseHandle(snap)
    return 0


def _janela_discreta(sw):
    """Janela pequena no canto inferior direito, minimizada: não atrapalha quem está trabalhando."""
    try:
        import win32con
        import win32gui
        hwnd = int(sw.Frame().GetHWnd())
        win32gui.ShowWindow(hwnd, win32con.SW_SHOWMINNOACTIVE)
    except Exception:
        pass


class SolidWorks:
    """Um SOLIDWORKS só do auxiliar: abre na 1ª leitura, fica aberto entre leituras e fecha ao sair."""

    def __init__(self, log=print):
        self.log = log
        self.sw = None
        self.pid = None
        self.proc = None

    def conectado(self):
        if self.sw is None:
            return False
        try:
            self.sw.RevisionNumber()
            return True
        except Exception:
            self.sw = None
            return False

    def garantir(self, espera=300):
        if self.conectado():
            return self.sw
        antes = set(_instancias())
        self.log("Abrindo um SOLIDWORKS só para a leitura (o seu não é usado)…")
        self.proc = subprocess.Popen([_exe_solidworks()])
        t0 = time.time()
        while time.time() - t0 < espera:
            for pid, sw in _instancias().items():
                if pid in antes or (pid != self.proc.pid and _pai(pid) != self.proc.pid):
                    continue
                try:
                    sw.RevisionNumber()
                except Exception:
                    continue
                self.sw, self.pid = sw, pid
                try:
                    self.sw.UserControl = False
                    self.sw.Visible = True
                except Exception:
                    pass
                _janela_discreta(self.sw)
                self.log("SOLIDWORKS pronto (PID %d)." % pid)
                return self.sw
            time.sleep(1.5)
        raise RuntimeError("o SOLIDWORKS não respondeu em %d s" % espera)

    def fechar(self):
        if self.sw is not None:
            try:
                self.sw.CloseAllDocuments(True)
                self.sw.ExitApp()
            except Exception:
                pass
        self.sw = None


# ---------------------------------------------------------------- leitura

def _props(cpm):
    """{nome: valor resolvido} de um CustomPropertyManager."""
    out = {}
    if cpm is None:
        return out
    try:
        nomes = cpm.GetNames() or ()
    except Exception:
        nomes = ()
    for n in nomes:
        v = ""
        try:
            r = cpm.Get6(n, False)
            v = r[2] if isinstance(r, tuple) and len(r) > 2 else r
        except Exception:
            try:
                r = cpm.Get4(n, False)
                v = r[2] if isinstance(r, tuple) and len(r) > 2 else r
            except Exception:
                pass
        out[str(n)] = "" if v is None else str(v)
    return out


def _subfeatures(feat):
    f = feat.GetFirstSubFeature()
    while f is not None:
        f = cast("IFeature", f)
        yield f
        f = f.GetNextSubFeature()


def _features(doc):
    f = doc.FirstFeature()
    while f is not None:
        f = cast("IFeature", f)
        yield f
        f = f.GetNextFeature()


def _tipo_peca(doc):
    """'soldada', 'chapa' ou 'peca'."""
    try:
        if cast("IPartDoc", doc).IsWeldment():
            return "soldada"
    except Exception:
        pass
    for f in _features(doc):
        try:
            if f.GetTypeName2() in ("SheetMetal", "SMBaseFlange"):
                return "chapa"
        except Exception:
            pass
    return "peca"


def _cut_list(doc):
    """[(nome do item, n_corpos, props)] — itens da cut list com corpo (atualiza a cut list antes)."""
    itens = []
    for f in _features(doc):
        try:
            tipo = f.GetTypeName2()
        except Exception:
            continue
        if tipo == "SolidBodyFolder":
            try:
                cast("IBodyFolder", f.GetSpecificFeature2()).UpdateCutList()
            except Exception:
                pass
            for s in _subfeatures(f):
                if s.GetTypeName2() != "CutListFolder":
                    continue
                try:
                    if getattr(s, "ExcludeFromCutList", False):
                        continue
                except Exception:
                    pass
                try:
                    n = cast("IBodyFolder", s.GetSpecificFeature2()).GetBodyCount()
                except Exception:
                    n = 0
                if n:
                    itens.append((s.Name, n, _props(s.CustomPropertyManager)))
    return itens


def _material(doc, config):
    try:
        return _tupla(cast("IPartDoc", doc).GetMaterialPropertyName2(config, "")) or ""
    except Exception:
        try:
            return _tupla(cast("IPartDoc", doc).GetMaterialPropertyName2(config)) or ""
        except Exception:
            return ""


def _massa_kg(doc):
    try:
        mp = doc.Extension.CreateMassProperty()
        return "%.3f" % mp.Mass if mp is not None else ""
    except Exception:
        return ""


def _tem(props, *nomes):
    low = {k.lower(): v for k, v in props.items()}
    return any(str(low.get(n, "")).strip() for n in nomes)


def _fatores(doc):
    """(fator para mm, fator para kg) das unidades do documento."""
    try:
        fc = PARA_MM.get(doc.GetUserPreferenceIntegerValue(SW_UNITS_LINEAR), 1.0)
    except Exception:
        fc = 1.0
    try:
        fm = PARA_KG.get(doc.GetUserPreferenceIntegerValue(SW_UNITS_MASSA), 1.0)
    except Exception:
        fm = 1.0
    return fc, fm


def _num(v):
    m = re.fullmatch(r"\s*(-?\d+(?:[.,]\d+)?)\s*([a-zA-Z]*)\s*", str(v or ""))
    return float(m.group(1).replace(",", ".")) if m else None


def converter_unidades(props, fc, fm):
    """LENGTH/Mass na unidade do documento → mm/kg (o valor fica como texto com ponto decimal)."""
    out = {}
    for k, v in props.items():
        kl = k.strip().lower()
        n = _num(v) if kl in PROPS_COMPRIMENTO | PROPS_MASSA else None
        if n is not None:
            f = fc if kl in PROPS_COMPRIMENTO else fm
            v = ("%.6f" % (n * f)).rstrip("0").rstrip(".")
        out[k] = v
    return out


class Leitor:
    def __init__(self, sw, log=print, progresso=lambda feito, total, msg: None):
        self.sw = sw
        self.log = log
        self.progresso = progresso
        self.cache = {}          # (arquivo, config) -> [registro sem qtd]
        self.avisos = []

    def abrir(self, caminho):
        ext = os.path.splitext(caminho)[1].lower()
        tipo = {".sldprt": 1, ".sldasm": 2}.get(ext)
        if not tipo:
            raise RuntimeError("arquivo não é peça nem montagem do SOLIDWORKS: %s" % caminho)
        if not os.path.exists(caminho):
            raise RuntimeError("arquivo não encontrado: %s" % caminho)
        r = self.sw.OpenDoc6(caminho, tipo, 1 | 2, "", 0, 0)       # silencioso + somente leitura
        doc = _tupla(r)
        if doc is None:
            raise RuntimeError("o SOLIDWORKS não abriu %s (erro %s)" % (caminho, r[1] if isinstance(r, tuple) else "?"))
        return cast("IModelDoc2", doc)

    def ler_arquivo(self, caminho):
        """Registros (uma entrada por ocorrência) de uma peça ou montagem."""
        doc = self.abrir(caminho)
        regs = []
        try:
            if doc.GetType() == 2:
                asm = cast("IAssemblyDoc", doc)
                try:
                    asm.ResolveAllLightWeightComponents(False)
                except Exception:
                    pass
                comps = []
                for c in asm.GetComponents(True) or ():
                    self._coletar(cast("IComponent2", c), comps)
                total = len(comps)
                for i, (c, cam, cfg) in enumerate(comps, 1):
                    self.progresso(i, total, os.path.basename(cam))
                    regs += self._registros_da_peca(cam, cfg, c)
            else:
                cfg = doc.ConfigurationManager.ActiveConfiguration.Name
                regs += self._registros_da_peca(caminho, cfg, None, doc)
        finally:
            try:
                self.sw.CloseDoc(doc.GetTitle())
            except Exception:
                pass
        return regs

    def _coletar(self, comp, out):
        """Ocorrências de PEÇA da montagem (desce nos subconjuntos)."""
        try:
            if comp.IsSuppressed() or comp.ExcludeFromBOM or comp.IsEnvelope():
                return
        except Exception:
            pass
        cam = comp.GetPathName() or ""
        if cam.lower().endswith(".sldasm"):
            for f in comp.GetChildren() or ():
                self._coletar(cast("IComponent2", f), out)
            return
        out.append((comp, cam, comp.ReferencedConfiguration or ""))

    def _registros_da_peca(self, cam, cfg, comp, doc=None):
        chave = (os.path.normcase(cam), cfg)
        if chave not in self.cache:
            if doc is None and comp is not None:
                d = comp.GetModelDoc2()
                doc = cast("IModelDoc2", d) if d is not None else None
            if doc is None:
                self.avisos.append("%s: não carregado (arquivo ausente?) — entrou só com o nome." % os.path.basename(cam))
                self.cache[chave] = [{"arquivo": cam, "config": cfg, "cutlist": "", "origem": "Peça", "props": {}}]
            else:
                self.cache[chave] = self._ler_peca(doc, cam, cfg)
        return [dict(r, qtd=r.get("qtd", 1)) for r in self.cache[chave]]

    def _ler_peca(self, doc, cam, cfg):
        try:
            if cfg and doc.ConfigurationManager.ActiveConfiguration.Name != cfg:
                doc.ShowConfiguration2(cfg)
        except Exception:
            pass
        fc, fm = _fatores(doc)
        ext = doc.Extension
        props = _props(ext.CustomPropertyManager(""))
        props.update({k: v for k, v in _props(ext.CustomPropertyManager(cfg)).items() if v.strip()})
        tipo = _tipo_peca(doc)
        if tipo in ("soldada", "chapa"):
            itens = _cut_list(doc)
            if itens:
                # propriedades da PEÇA (arquivo + configuração) também vão junto de cada item da cut
                # list, com o prefixo "Peça · " — a Mass da peça soldada inteira não é a do perfil
                da_peca = {PREFIXO_PECA + k: v for k, v in converter_unidades(props, fc, fm).items() if str(v).strip()}
                regs = []
                for nome, n, p in itens:
                    q = n
                    for k, v in p.items():
                        if k.lower() == "quantity":
                            try:
                                q = float(str(v).replace(",", "."))
                            except ValueError:
                                pass
                    regs.append({"arquivo": cam, "config": cfg, "cutlist": nome,
                                 "origem": "Cut list" if tipo == "soldada" else "Chapa", "qtd": q,
                                 "props": dict(converter_unidades(p, fc, fm), **da_peca)})
                return regs
        props = converter_unidades(props, fc, fm)
        if not _tem(props, "material"):
            m = _material(doc, cfg)
            if m:
                props["Material"] = m
        if not _tem(props, "mass", "massa", "weight", "peso"):
            m = _massa_kg(doc)
            if m:
                props["Mass"] = m
        return [{"arquivo": cam, "config": cfg, "cutlist": "", "origem": "Peça", "qtd": 1, "props": props}]
