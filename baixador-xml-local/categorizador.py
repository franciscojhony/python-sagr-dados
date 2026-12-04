"""
Categorização automática das despesas pela descrição do produto.

As regras ficam na planilha categorias_despesas.xlsx, aba PALAVRAS-CHAVE, que qualquer pessoa pode
editar no Excel:

    PALAVRA-CHAVE      CATEGORIA                       SUBCATEGORIA                 ATIVA
    ARROZ              ALIMENTAÇÃO (MERENDA ESCOLAR)   ESTOCÁVEIS E GÊNEROS SECOS   SIM
    PAPEL HIGIENICO    MATERIAL LIMPEZA E HIGIENE      PAPÉIS E CONSUMÍVEIS ...     SIM
    DETERG*            MATERIAL LIMPEZA E HIGIENE      PRODUTOS QUÍMICOS ...        SIM

Como a comparação funciona:
  - Maiúsculas/minúsculas, acentos e pontuação não importam ("Feijão" = "FEIJAO" = "feijao").
  - Palavras de ligação são ignoradas (DE, DA, DO, P, PARA, C, COM, E, EM...): "SACO P/ LIXO" = "SACO LIXO".
  - A palavra-chave precisa aparecer como palavra inteira: "SAL" não pega "SALSICHA".
    Para aceitar o começo da palavra, termine com *: "DETERG*" pega DETERG, DETERGENTE, DETERGT...
  - Palavras-chave com várias palavras precisam aparecer juntas e na mesma ordem.
  - Se várias palavras-chave servirem, vale a que aparece PRIMEIRO na descrição
    (em descrição de nota, o produto costuma vir antes); no empate, a mais longa
    ("PAPEL HIGIENICO" vence "PAPEL").
"""
import re
import unicodedata
from pathlib import Path

ABA_REGRAS = "PALAVRAS-CHAVE"
LIGACAO = frozenset("DE DA DO DAS DOS E C P PARA COM EM NO NA NOS NAS A O AS OS".split())
SIM = {"", "SIM", "S", "1", "X", "VERDADEIRO", "TRUE", "ATIVA", "ATIVO"}


def normalizar(texto) -> str:
    """Maiúsculas, sem acentos, só letras/números separados por um espaço."""
    if texto is None:
        return ""
    t = unicodedata.normalize("NFKD", str(texto)).encode("ascii", "ignore").decode().upper()
    return " ".join(re.sub(r"[^A-Z0-9*]+", " ", t).split())


def palavras(texto) -> list:
    return [w for w in normalizar(texto).replace("*", " ").split() if w not in LIGACAO]


class Regra:
    __slots__ = ("texto", "termos", "categoria", "subcategoria", "linha")

    def __init__(self, texto, categoria, subcategoria, linha):
        self.texto = texto
        # cada termo: (palavra, aceita_prefixo)
        self.termos = []
        for w in normalizar(texto).split():
            pref = w.endswith("*")
            w = w.strip("*")
            if w and w not in LIGACAO:
                self.termos.append((w, pref))
        self.categoria = categoria
        self.subcategoria = subcategoria
        self.linha = linha

    def posicao(self, toks):
        """Primeira posição em que a regra aparece na lista de palavras, ou -1."""
        n = len(self.termos)
        for i in range(len(toks) - n + 1):
            for j, (w, pref) in enumerate(self.termos):
                t = toks[i + j]
                if not (t.startswith(w) if pref else t == w):
                    break
            else:
                return i
        return -1


class Dicionario:
    def __init__(self, regras, avisos=None, caminho=""):
        self.regras = regras
        self.avisos = avisos or []
        self.caminho = caminho
        # índice pela 1ª palavra (regras sem prefixo na 1ª palavra) para ficar rápido
        self._exatas, self._prefixo = {}, []
        for r in regras:
            w, pref = r.termos[0]
            if pref:
                self._prefixo.append(r)
            else:
                self._exatas.setdefault(w, []).append(r)

    # ------------------------------------------------------------------ #
    @classmethod
    def carregar(cls, caminho):
        """Lê a aba PALAVRAS-CHAVE. Linhas com problema viram avisos (não interrompem)."""
        import openpyxl

        caminho = str(caminho)
        wb = openpyxl.load_workbook(caminho, read_only=True, data_only=True)
        if ABA_REGRAS not in wb.sheetnames:
            wb.close()
            raise ValueError(f"A planilha não tem a aba {ABA_REGRAS}.")
        linhas = wb[ABA_REGRAS].iter_rows(values_only=True)
        col, n_cab = None, 0
        for n_cab, lin in enumerate(linhas, start=1):  # acha o cabeçalho (até a linha 10)
            nomes = [normalizar(v) for v in lin]
            if "PALAVRA CHAVE" in nomes and "SUBCATEGORIA" in nomes:
                col = {k: nomes.index(k) for k in ("PALAVRA CHAVE", "CATEGORIA", "SUBCATEGORIA", "ATIVA")
                       if k in nomes}
                break
            if n_cab >= 10:
                break
        if col is None:
            wb.close()
            raise ValueError("Não encontrei o cabeçalho PALAVRA-CHAVE / CATEGORIA / SUBCATEGORIA "
                             f"na aba {ABA_REGRAS}.")

        def cel(lin, k):
            i = col.get(k)
            return lin[i] if i is not None and i < len(lin) and lin[i] is not None else ""

        regras, avisos, vistos = [], [], {}
        for num, lin in enumerate(linhas, start=n_cab + 1):
            chave = str(cel(lin, "PALAVRA CHAVE")).strip()
            cat = " ".join(str(cel(lin, "CATEGORIA")).split())
            sub = " ".join(str(cel(lin, "SUBCATEGORIA")).split())
            if not chave and not sub:
                continue
            if normalizar(cel(lin, "ATIVA")) not in SIM:
                continue
            if not chave:
                avisos.append(f"Linha {num}: falta a palavra-chave.")
                continue
            if not sub:
                avisos.append(f"Linha {num} ({chave}): falta a subcategoria.")
                continue
            r = Regra(chave, cat, sub, num)
            if not r.termos:
                avisos.append(f"Linha {num} ({chave}): palavra-chave vazia depois de tirar acentos/pontuação.")
                continue
            ident = tuple(r.termos)
            if ident in vistos:
                ant = vistos[ident]
                if normalizar(ant.subcategoria) != normalizar(sub):
                    avisos.append(f"Linha {num} ({chave}): palavra-chave repetida (linha {ant.linha}) "
                                  "com outra subcategoria — vale a da primeira linha.")
                continue
            vistos[ident] = r
            regras.append(r)
        wb.close()
        return cls(regras, avisos, caminho)

    # ------------------------------------------------------------------ #
    def classificar(self, descricao):
        """Devolve a Regra que melhor se aplica à descrição, ou None."""
        toks = palavras(descricao)
        if not toks:
            return None
        cand = set()
        for t in toks:
            cand.update(self._exatas.get(t, ()))
        cand.update(self._prefixo)
        melhor, chave_melhor = None, None
        for r in cand:
            p = r.posicao(toks)
            if p < 0:
                continue
            k = (p, -len(r.termos), -sum(len(w) for w, _ in r.termos), r.linha)
            if chave_melhor is None or k < chave_melhor:
                melhor, chave_melhor = r, k
        return melhor

    def validar(self, arvore):
        """
        Confere os nomes com as categorias do SISGI.
        arvore = {nome_categoria: {"id": int, "subs": {nome_sub: id_sub}}}
        Devolve (mapa, avisos): mapa[linha] = (id_categoria, id_subcategoria, nome_cat, nome_sub).
        A categoria pode ficar em branco na planilha: ela é deduzida pela subcategoria.
        """
        cats = {normalizar(c): (c, d) for c, d in arvore.items()}
        sub_para_cat = {}
        for c, d in arvore.items():
            for s in d["subs"]:
                sub_para_cat.setdefault(normalizar(s), []).append(c)
        mapa, avisos = {}, []
        for r in self.regras:
            ns = normalizar(r.subcategoria)
            if r.categoria:
                nc = normalizar(r.categoria)
                if nc not in cats:
                    avisos.append(f"Linha {r.linha} ({r.texto}): categoria '{r.categoria}' não existe no SISGI.")
                    continue
                cnome, d = cats[nc]
            else:
                donos = sub_para_cat.get(ns, [])
                if len(donos) != 1:
                    avisos.append(f"Linha {r.linha} ({r.texto}): informe a categoria "
                                  f"(subcategoria '{r.subcategoria}' {'não existe' if not donos else 'é ambígua'}).")
                    continue
                cnome, d = donos[0], arvore[donos[0]]
            subs = {normalizar(s): (s, i) for s, i in d["subs"].items()}
            if ns not in subs:
                avisos.append(f"Linha {r.linha} ({r.texto}): subcategoria '{r.subcategoria}' "
                              f"não pertence a '{cnome}' no SISGI.")
                continue
            snome, sid = subs[ns]
            mapa[r.linha] = (d["id"], sid, cnome, snome)
        return mapa, avisos


ABA_CATEGORIAS = "CATEGORIAS"


class PlanilhaAberta(Exception):
    """A planilha está aberta no Excel (o arquivo fica travado para gravação)."""


def _cabecalho(ws):
    """(linha do cabeçalho, {nome normalizado: nº da coluna}) da aba PALAVRAS-CHAVE."""
    for r in range(1, 11):
        nomes = {normalizar(ws.cell(r, c).value): c for c in range(1, ws.max_column + 1) if ws.cell(r, c).value}
        if "PALAVRA CHAVE" in nomes and "SUBCATEGORIA" in nomes:
            return r, nomes
    raise ValueError(f"Não encontrei o cabeçalho PALAVRA-CHAVE / SUBCATEGORIA na aba {ABA_REGRAS}.")


def _colunas_categorias(cabecalho):
    """Nº das colunas (1, 2, ...) da aba CATEGORIAS pelo nome do cabeçalho, em qualquer posição:
    (CATEGORIA, SUBCATEGORIA, LISTA_CATEGORIAS ou None). Sem cabeçalho reconhecido: A e B."""
    nomes = [normalizar(v) for v in cabecalho]
    def achar(nome):
        return nomes.index(nome) + 1 if nome in nomes else None
    return achar("CATEGORIA") or 1, achar("SUBCATEGORIA") or 2, achar("LISTA CATEGORIAS")


def listar_categorias(caminho):
    """Categorias e subcategorias da aba CATEGORIAS: {categoria: [subcategorias]} (na ordem da aba)."""
    import openpyxl

    wb = openpyxl.load_workbook(str(caminho), read_only=True, data_only=True)
    try:
        if ABA_CATEGORIAS not in wb.sheetnames:
            raise ValueError(f"A planilha não tem a aba {ABA_CATEGORIAS}.")
        linhas = wb[ABA_CATEGORIAS].iter_rows(values_only=True)
        k_cat, k_sub, _ = _colunas_categorias(next(linhas, ()))
        arvore = {}
        for lin in linhas:
            lin = tuple(lin) + (None,) * max(0, max(k_cat, k_sub) - len(lin))
            cat, sub = (" ".join(str(lin[k - 1] or "").split()) for k in (k_cat, k_sub))
            if cat and sub:
                arvore.setdefault(cat, [])
                if sub not in arvore[cat]:
                    arvore[cat].append(sub)
        return arvore
    finally:
        wb.close()


def adicionar_regra(caminho, palavra, categoria, subcategoria, observacao="", origem="TELA"):
    """
    Acrescenta uma linha na aba PALAVRAS-CHAVE (no fim, com o mesmo formato da linha anterior).
    Recusa palavra-chave repetida (devolve a linha existente) e categoria/subcategoria fora da aba CATEGORIAS.
    Devolve {"linha": n} ou {"existe": {...}}. Levanta PlanilhaAberta se o Excel estiver com o arquivo aberto.
    """
    import copy
    from datetime import date

    import openpyxl

    caminho = str(caminho)
    palavra = " ".join(str(palavra or "").upper().split())
    categoria = " ".join(str(categoria or "").split())
    subcategoria = " ".join(str(subcategoria or "").split())
    nova = Regra(palavra, categoria, subcategoria, 0)
    if not nova.termos:
        raise ValueError("Informe a palavra-chave (só palavras de ligação ou pontuação não servem).")
    arvore = listar_categorias(caminho)
    if categoria not in arvore:
        raise ValueError(f"Categoria '{categoria}' não está na aba {ABA_CATEGORIAS}.")
    if subcategoria not in arvore[categoria]:
        raise ValueError(f"Subcategoria '{subcategoria}' não pertence a '{categoria}' na aba {ABA_CATEGORIAS}.")

    _verificar_fechada(caminho)
    wb = openpyxl.load_workbook(caminho)
    ws = wb[ABA_REGRAS]
    n_cab, col = _cabecalho(ws)
    c_pal, c_sub = col["PALAVRA CHAVE"], col["SUBCATEGORIA"]
    c_cat, c_ativa = col.get("CATEGORIA"), col.get("ATIVA")
    c_orig, c_obs = col.get("ORIGEM"), col.get("OBSERVACAO")

    ultima = n_cab
    for r in range(n_cab + 1, ws.max_row + 1):
        texto = ws.cell(r, c_pal).value
        if texto is None or not str(texto).strip():
            if not ws.cell(r, c_sub).value:
                continue
        ultima = r
        if texto and tuple(Regra(str(texto), "", "", r).termos) == tuple(nova.termos):
            ativa = normalizar(ws.cell(r, c_ativa).value if c_ativa else "") in SIM
            existe = {"linha": r, "palavra": str(texto), "ativa": ativa,
                      "categoria": ws.cell(r, c_cat).value if c_cat else "",
                      "subcategoria": ws.cell(r, c_sub).value}
            wb.close()
            return {"existe": existe}

    nova_lin = ultima + 1
    valores = {c_pal: palavra, c_cat: categoria, c_sub: subcategoria, c_ativa: "SIM", c_orig: origem,
               c_obs: f"{date.today():%d/%m/%Y}: " + (observacao.strip() or "incluída pela tela do programa")}
    for c in range(1, ws.max_column + 1):
        cel, modelo = ws.cell(nova_lin, c), ws.cell(ultima, c)
        if ultima > n_cab and modelo.has_style:
            cel._style = copy.copy(modelo._style)
        if c in valores and c is not None:
            cel.value = valores[c]

    _recriar_listas(wb, ws, n_cab, col, nova_lin)
    _salvar(wb, caminho)
    return {"linha": nova_lin}


def atualizar_listas(caminho):
    """Só refaz as listas suspensas da aba PALAVRAS-CHAVE (e a LISTA_CATEGORIAS), sem acrescentar regra."""
    import openpyxl

    caminho = str(caminho)
    _verificar_fechada(caminho)
    wb = openpyxl.load_workbook(caminho)
    ws = wb[ABA_REGRAS]
    n_cab, col = _cabecalho(ws)
    ultima = max((r for r in range(n_cab + 1, ws.max_row + 1) if ws.cell(r, col["PALAVRA CHAVE"]).value), default=n_cab)
    _recriar_listas(wb, ws, n_cab, col, ultima)
    _salvar(wb, caminho)


def _verificar_fechada(caminho):
    """O Excel trava o arquivo enquanto está aberto: testa antes de ler, para não perder nada."""
    import os

    pasta, nome = os.path.split(caminho)
    try:
        with open(caminho, "r+b"):
            pass
    except PermissionError:
        raise PlanilhaAberta("A planilha está aberta no Excel. Salve, feche o Excel e tente de novo.") from None
    if os.path.exists(os.path.join(pasta, "~$" + nome)):
        raise PlanilhaAberta("A planilha parece estar aberta no Excel (há o arquivo ~$ de bloqueio). "
                             "Salve, feche o Excel e tente de novo.")


def _recriar_listas(wb, ws, n_cab, col, ultima_lin):
    """
    Listas suspensas da aba PALAVRAS-CHAVE: CATEGORIA, SUBCATEGORIA e ATIVA.
    (o openpyxl descarta as que o Excel grava como "extensão", por isso são sempre recriadas)
    A lista de CATEGORIA usa a coluna LISTA_CATEGORIAS da aba CATEGORIAS, que o programa mantém sozinho:
    os nomes da coluna CATEGORIA sem repetição, numa coluna oculta (criada no fim da aba se não existir).
    """
    from openpyxl.utils import get_column_letter as letra
    from openpyxl.worksheet.datavalidation import DataValidation

    c_cat, c_sub, c_ativa = col.get("CATEGORIA"), col["SUBCATEGORIA"], col.get("ATIVA")
    wc = wb[ABA_CATEGORIAS]
    k_cat, k_sub, k_lst = _colunas_categorias([wc.cell(1, c).value for c in range(1, wc.max_column + 1)])
    n_sub = max((r for r in range(2, wc.max_row + 1) if wc.cell(r, k_sub).value), default=2)

    # LISTA_CATEGORIAS: categorias sem repetição, na ordem da coluna CATEGORIA
    cats = []
    for r in range(2, wc.max_row + 1):
        v = " ".join(str(wc.cell(r, k_cat).value or "").split())
        if v and v not in cats:
            cats.append(v)
    if not k_lst:
        k_lst = wc.max_column + 1
        wc.cell(1, k_lst).value = "LISTA_CATEGORIAS"
        if wc.cell(1, k_cat).has_style:
            wc.cell(1, k_lst)._style = wc.cell(1, k_cat)._style
    wc.column_dimensions[letra(k_lst)].hidden = True
    _comentar_lista(wc, k_cat, k_lst)
    for r in range(2, max(wc.max_row, len(cats) + 1) + 1):
        wc.cell(r, k_lst).value = cats[r - 2] if r - 2 < len(cats) else None
    n_lst = max(2, len(cats) + 1)

    fim = max(5000, ultima_lin + 1000)
    ws.data_validations.dataValidation = []
    listas = []
    if c_cat:
        l_lst = letra(k_lst)
        listas.append((DataValidation(type="list", formula1=f"={ABA_CATEGORIAS}!${l_lst}$2:${l_lst}${n_lst}",
                                      allow_blank=True, showErrorMessage=True, errorTitle="Categoria",
                                      error="Escolha uma categoria da lista (aba CATEGORIAS)."), c_cat))
    l_sub = letra(k_sub)
    listas.append((DataValidation(type="list", formula1=f"={ABA_CATEGORIAS}!${l_sub}$2:${l_sub}${n_sub}",
                                  allow_blank=True, showErrorMessage=True, errorTitle="Subcategoria",
                                  error="Escolha uma subcategoria da lista (aba CATEGORIAS)."), c_sub))
    if c_ativa:
        listas.append((DataValidation(type="list", formula1='"SIM,NÃO"', allow_blank=True), c_ativa))
    for dv, c in listas:
        ws.add_data_validation(dv)
        dv.add(f"{letra(c)}{n_cab + 1}:{letra(c)}{fim}")
    if ws.auto_filter.ref:
        ws.auto_filter.ref = f"A{n_cab}:{letra(ws.max_column)}{max(ultima_lin, n_cab + 1)}"


def _comentar_lista(wc, k_cat, k_lst):
    """Comentário (balão do Excel) avisando para não apagar a coluna oculta LISTA_CATEGORIAS.
    Vai no cabeçalho dela e no cabeçalho CATEGORIA, que fica visível."""
    from openpyxl.comments import Comment
    from openpyxl.utils import get_column_letter as letra

    l = letra(k_lst)
    textos = {
        k_lst: ("NÃO APAGUE ESTA COLUNA.\n"
                "Ela alimenta a lista suspensa da coluna CATEGORIA na aba PALAVRAS-CHAVE.\n"
                "É preenchida pelo programa (categorias da coluna A, sem repetição): não precisa editar."),
        k_cat: (f"A coluna {l} (LISTA_CATEGORIAS) fica OCULTA e NÃO deve ser apagada: ela alimenta a lista "
                "suspensa de CATEGORIA na aba PALAVRAS-CHAVE e é preenchida pelo programa.\n"
                "Para criar uma categoria, basta incluir as linhas nas colunas A (categoria) e B (subcategoria)."),
    }
    for k, t in textos.items():
        c = Comment(t, "Baixador de XML")
        c.width, c.height = 360, 130
        wc.cell(1, k).comment = c


def _salvar(wb, caminho):
    """Grava numa cópia e troca no fim: se algo falhar, a planilha original fica intacta."""
    import os

    pasta, nome = os.path.split(caminho)
    tmp = os.path.join(pasta, f".tmp_{os.getpid()}_{nome}")
    try:
        wb.save(tmp)
        os.replace(tmp, caminho)
    except PermissionError:
        raise PlanilhaAberta("Não consegui gravar: a planilha está aberta no Excel. Feche e tente de novo.") from None
    finally:
        wb.close()
        if os.path.exists(tmp):
            os.remove(tmp)


def caminho_padrao(base=None):
    return str(Path(base or Path(__file__).resolve().parent) / "categorias_despesas.xlsx")
