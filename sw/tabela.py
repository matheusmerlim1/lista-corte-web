"""Monta a tabela (cabeçalho + linhas) que a página lê, a partir dos registros lidos no SOLIDWORKS.

Lógica pura (sem SOLIDWORKS), para ser testada sozinha (testes/test_tabela.py).

Cada registro é UMA ocorrência de peça ou de item de cut list encontrada ao percorrer a montagem:
    {"arquivo": "C:/.../CHAPA-01.SLDPRT", "config": "Default", "cutlist": "" | "Cut-List-Item1",
     "origem": "Peça" | "Cut list" | "Chapa", "qtd": 2, "props": {"Title": "Chapa", "Mass": "8.912", ...}}
Ocorrências iguais (mesmo arquivo, configuração e item da cut list) viram uma linha só, com a quantidade
somada — é a "lista só de peças" (parts only) da montagem inteira, subconjuntos inclusive.
"""
import os

# colunas fixas, nesta ordem, antes das propriedades. Os nomes são os que a página já reconhece pelo
# cabeçalho (Item → item, Qtd. → quantidade, Part Number → código).
FIXAS = ["Item", "Qtd.", "Part Number", "Configuração", "Cut list", "Origem"]

# o leitor converte estas propriedades para mm/kg; o título leva a unidade para a página não ler metro
UNIDADES = {"length": "mm", "total length": "mm", "comprimento": "mm", "mass": "kg", "massa": "kg"}

# propriedades que repetiriam uma coluna fixa (a quantidade da cut list já está somada em "Qtd.")
_IGNORAR = {"quantity", "qty", "qtd", "qtd.", "quantidade", "item", "item no", "item no."}

# propriedades que costumam vir primeiro no datacard (o resto segue na ordem em que apareceu)
_PRIMEIRO = ["title", "titlept", "description", "descrição", "descricao", "spec", "specpt", "specification",
             "dimensions", "material", "materialpt", "treating_1", "length", "mass"]


def _chave_prop(nome):
    return str(nome).strip().lower()


def montar(registros, rotulo_unidade=None):
    """Devolve {"tabela": [[cabeçalho], [linha], ...], "pecas": n_linhas}.

    rotulo_unidade: {"length": "mm"} — acrescenta a unidade no título ("LENGTH (mm)"), para a página saber
    que o comprimento está em mm e não em m.
    """
    rotulo_unidade = rotulo_unidade or {}
    linhas = {}          # chave -> linha agregada (dict ordenado pela 1ª aparição)
    nomes = {}           # chave minúscula -> nome como apareceu pela 1ª vez
    ordem_nomes = []
    for r in registros:
        chave = (os.path.normcase(r.get("arquivo", "")), r.get("config", ""), r.get("cutlist", ""))
        props = {}
        for nome, valor in (r.get("props") or {}).items():
            k = _chave_prop(nome)
            if not k or k in _IGNORAR:
                continue
            if k not in nomes:
                nomes[k] = str(nome).strip()
                ordem_nomes.append(k)
            v = "" if valor is None else str(valor).strip()
            if v and k not in props:
                props[k] = v
        if chave in linhas:
            linhas[chave]["qtd"] += r.get("qtd", 1) or 0
            for k, v in props.items():          # propriedade que faltava numa ocorrência e veio em outra
                linhas[chave]["props"].setdefault(k, v)
        else:
            linhas[chave] = {"arquivo": r.get("arquivo", ""), "config": r.get("config", ""),
                             "cutlist": r.get("cutlist", ""), "origem": r.get("origem", "Peça"),
                             "qtd": r.get("qtd", 1) or 0, "props": props}

    prio = {k: i for i, k in enumerate(_PRIMEIRO)}
    # as do item primeiro, depois as da peça ("Peça · Title"…), cada grupo na ordem do datacard
    base = lambda k: k.split("· ", 1)[1] if k.startswith("peça · ") else k
    cols = sorted(ordem_nomes, key=lambda k: (k.startswith("peça · "), prio.get(base(k), len(prio)), ordem_nomes.index(k)))
    # coluna de propriedade sem nenhum valor em nenhuma linha não ajuda ninguém
    cols = [k for k in cols if any(l["props"].get(k) for l in linhas.values())]

    def titulo(k):
        u = rotulo_unidade.get(k) or rotulo_unidade.get(base(k))
        return "%s (%s)" % (nomes[k], u) if u else nomes[k]

    cab = FIXAS + [titulo(k) for k in cols]
    corpo = []
    for n, l in enumerate(linhas.values(), 1):
        q = l["qtd"]
        q = int(q) if float(q).is_integer() else q
        nome = os.path.splitext(os.path.basename(l["arquivo"]))[0]
        corpo.append([str(n), q, nome, l["config"], l["cutlist"], l["origem"]] +
                     [l["props"].get(k, "") for k in cols])
    return {"tabela": [cab] + corpo, "pecas": len(corpo)}
