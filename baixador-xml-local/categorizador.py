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


def caminho_padrao(base=None):
    return str(Path(base or Path(__file__).resolve().parent) / "categorias_despesas.xlsx")
