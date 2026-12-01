"""Compara a planilha de palavras-chave com o que o departamento categorizou no SISGI.

Fluxo de cada lote:
  1. Importe as notas no SISGI (aba 2).
  2. O departamento categoriza os itens no SISGI (pode usar o relatório de uma simulação da aba 3 como guia,
     mas NÃO grave pela aba 3 nesse lote: o objetivo é medir a planilha contra a decisão das pessoas).
  3. Na aba 3, rode "Corrigir todos os itens" + mês do lote + "Apenas simular". O relatório traz, para cada item,
     a categoria que o departamento deu (CATEGORIA ATUAL) e a SITUAÇÃO NO SISGI.
  4. Rode este script com esse relatório:
        python comparar_lote.py                         (usa o relatório mais recente)
        python comparar_lote.py relatorios_categorizacao\\categorizacao_..._SIMULACAO.xlsx  [outros...]

Saídas (na pasta relatorios_categorizacao):
  - comparacao_AAAAMMDD_HHMMSS.xlsx: acerto da planilha, regras a corrigir, sugestões de novas palavras-chave
    e as divergências item a item;
  - base_treino.csv: acumula os itens conferidos pelo departamento (base para treinar o modelo).
    Itens repetidos (mesmo ID LANC) ficam com a versão mais recente.
"""
import sys
import time
from collections import Counter, defaultdict
from pathlib import Path

import pandas as pd

from categorizador import Dicionario, caminho_padrao, normalizar, palavras

BASE = Path(__file__).resolve().parent
PASTA = BASE / "relatorios_categorizacao"
TREINO = PASTA / "base_treino.csv"


def carregar_relatorios(caminhos):
    partes = []
    for c in caminhos:
        df = pd.read_excel(c, sheet_name="ITENS", dtype=str).fillna("")
        df["RELATÓRIO"] = Path(c).name
        if "SITUAÇÃO NO SISGI" not in df.columns:
            print(f"AVISO: {Path(c).name} é de uma versão antiga do programa (sem a coluna SITUAÇÃO NO SISGI). "
                  "Itens sugeridos pelo SISGI não podem ser separados com certeza; uso só os que têm categoria "
                  "e não foram marcados como 'confirmado'.")
            df["SITUAÇÃO NO SISGI"] = df.apply(
                lambda r: "Conferida" if r["CATEGORIA ATUAL"] and "confirmado" not in r["RESULTADO"]
                else ("Sugerida" if r["CATEGORIA ATUAL"] else "Sem categoria"), axis=1)
        # o relatório guarda a categoria de ANTES da gravação: itens gravados nessa execução não servem
        grav = df["RESULTADO"].str.startswith("Gravado")
        if grav.any():
            print(f"AVISO: {Path(c).name} gravou {int(grav.sum())} item(ns); eles foram ignorados (a categoria no "
                  "relatório é a de antes da gravação). Para comparar, use um relatório de SIMULAÇÃO.")
            df = df[~grav]
        partes.append(df)
    df = pd.concat(partes, ignore_index=True)
    return df.drop_duplicates("ID LANC", keep="last")


def mapa_sub_cat(caminho_planilha):
    """subcategoria normalizada -> categoria (aba CATEGORIAS da planilha)."""
    try:
        cats = pd.read_excel(caminho_planilha, sheet_name="CATEGORIAS", dtype=str).fillna("")
        return {normalizar(s): c for c, s in zip(cats["CATEGORIA"], cats["SUBCATEGORIA"]) if s}
    except Exception:  # noqa: BLE001
        return {}


def main(args):
    if args:
        caminhos = [Path(a) for a in args]
    else:
        todos = sorted(PASTA.glob("categorizacao_*.xlsx"), key=lambda p: p.stat().st_mtime)
        if not todos:
            sys.exit("Nenhum relatório em relatorios_categorizacao. Rode antes a aba 3 (Corrigir todos + Apenas simular).")
        caminhos = [todos[-1]]
    for c in caminhos:
        if not c.exists():
            sys.exit(f"Arquivo não encontrado: {c}")
    print("Relatório(s):", ", ".join(c.name for c in caminhos))

    plan = Path(caminho_padrao(BASE))
    dic = Dicionario.carregar(plan)
    sub_cat = mapa_sub_cat(plan)
    df = carregar_relatorios(caminhos)
    lidos = len(df)
    conf = df[(df["SITUAÇÃO NO SISGI"] == "Conferida") & (df["SUBCATEGORIA ATUAL"] != "")].copy()
    print(f"{lidos} itens lidos; {len(conf)} conferidos com subcategoria (os demais são ignorados).")
    if conf.empty:
        sys.exit("Nenhum item conferido. O departamento já categorizou esse lote no SISGI?")

    # planilha ATUAL (assim, depois de corrigir a planilha, rodar de novo mostra a melhora)
    sug_sub, sug_cat, chave, linha = [], [], [], []
    for d in conf["DESCRIÇÃO DO PRODUTO"]:
        r = dic.classificar(d)
        s = (r.subcategoria or "") if r else ""
        sug_sub.append(s)
        sug_cat.append(((r.categoria or "") or sub_cat.get(normalizar(s), "")) if r else "")
        chave.append(r.texto if r else "")
        linha.append(r.linha if r else None)
    conf["PLANILHA: PALAVRA-CHAVE"] = chave
    conf["PLANILHA: LINHA"] = linha
    conf["PLANILHA: CATEGORIA"] = sug_cat
    conf["PLANILHA: SUBCATEGORIA"] = sug_sub
    n = lambda s: s.map(normalizar)
    tem = conf["PLANILHA: SUBCATEGORIA"] != ""
    ok_sub = n(conf["PLANILHA: SUBCATEGORIA"]) == n(conf["SUBCATEGORIA ATUAL"])
    ok_cat = n(conf["PLANILHA: CATEGORIA"]) == n(conf["CATEGORIA ATUAL"])
    conf["RESULTADO DA PLANILHA"] = ["Sem regra" if not t else ("Acertou" if s else ("Errou só a subcategoria" if c else "Errou a categoria"))
                                     for t, s, c in zip(tem, ok_sub, ok_cat)]

    tot = len(conf); cob = int(tem.sum())
    pc = lambda a, b: f"{100 * a / b:.1f}%" if b else "-"
    resumo = pd.DataFrame([
        ("Itens lidos nos relatórios", lidos),
        ("Itens conferidos pelo departamento (usados na comparação)", tot),
        ("Planilha reconhece (cobertura)", f"{cob} ({pc(cob, tot)})"),
        ("Acerto da categoria, onde a planilha reconhece", pc(int((tem & ok_cat).sum()), cob)),
        ("Acerto da subcategoria, onde a planilha reconhece", pc(int((tem & ok_sub).sum()), cob)),
        ("Acerto da subcategoria no total (sem regra conta como erro)", pc(int((tem & ok_sub).sum()), tot)),
        ("Planilha usada", f"{plan.name} ({len(dic.regras)} palavras-chave ativas)"),
        ("Gerado em", time.strftime("%d/%m/%Y %H:%M")),
    ], columns=["INDICADOR", "VALOR"])

    # acerto por subcategoria (decisão do departamento)
    por_sub = (conf.assign(_tem=tem, _ok=tem & ok_sub)
               .groupby(["CATEGORIA ATUAL", "SUBCATEGORIA ATUAL"])
               .agg(ITENS=("ID LANC", "size"), PLANILHA_RECONHECE=("_tem", "sum"), PLANILHA_ACERTA=("_ok", "sum"))
               .reset_index())
    por_sub["% ACERTO"] = (100 * por_sub["PLANILHA_ACERTA"] / por_sub["ITENS"]).round(1)
    por_sub = por_sub.sort_values(["% ACERTO", "ITENS"], ascending=[True, False])

    # regras a corrigir
    div = conf[tem & ~ok_sub]
    regras = []
    for (pal, lin), g in div.groupby(["PLANILHA: PALAVRA-CHAVE", "PLANILHA: LINHA"]):
        todos = conf[conf["PLANILHA: LINHA"] == lin]
        dec = Counter(g["SUBCATEGORIA ATUAL"])
        regras.append({
            "PALAVRA-CHAVE": pal, "LINHA NA PLANILHA": int(lin),
            "PLANILHA DIZ": g["PLANILHA: SUBCATEGORIA"].iloc[0],
            "DEPARTAMENTO DECIDIU (mais comum)": dec.most_common(1)[0][0],
            "ITENS DIVERGENTES": len(g), "ITENS DA REGRA NO LOTE": len(todos),
            "% ACERTO DA REGRA": round(100 * (1 - len(g) / len(todos)), 1),
            "O QUE FAZER": ("Trocar a subcategoria da regra" if len(g) / len(todos) >= 0.8
                            else "Regra ambígua: criar palavras-chave mais específicas (ex.: com 2 palavras)"),
            "EXEMPLOS": " | ".join(g["DESCRIÇÃO DO PRODUTO"].value_counts().index[:4]),
        })
    regras = pd.DataFrame(regras, columns=["PALAVRA-CHAVE", "LINHA NA PLANILHA", "PLANILHA DIZ",
                                           "DEPARTAMENTO DECIDIU (mais comum)", "ITENS DIVERGENTES",
                                           "ITENS DA REGRA NO LOTE", "% ACERTO DA REGRA", "O QUE FAZER", "EXEMPLOS"])
    regras = regras.sort_values("ITENS DIVERGENTES", ascending=False)

    # sugestões de novas palavras-chave (itens sem regra), pela 1ª palavra e pelas 2 primeiras
    sem = conf[~tem]
    cand = defaultdict(Counter); exem = defaultdict(list)
    for d, c, s in zip(sem["DESCRIÇÃO DO PRODUTO"], sem["CATEGORIA ATUAL"], sem["SUBCATEGORIA ATUAL"]):
        p = palavras(d)
        for k in {" ".join(p[:1]), " ".join(p[:2])} - {""}:
            cand[k][(c, s)] += 1
            if len(exem[k]) < 4 and d not in exem[k]:
                exem[k].append(d)
    novas = []
    for k, c in cand.items():
        (cat, sub), top = c.most_common(1)[0]
        t = sum(c.values())
        if t >= 2 and top / t >= 0.9 and len(k) >= 2 and not any(ch.isdigit() for ch in k):
            novas.append({"PALAVRA-CHAVE SUGERIDA": k, "CATEGORIA": cat, "SUBCATEGORIA": sub, "ITENS": t,
                          "PUREZA": f"{100 * top / t:.0f}%", "EXEMPLOS": " | ".join(exem[k])})
    novas = pd.DataFrame(novas, columns=["PALAVRA-CHAVE SUGERIDA", "CATEGORIA", "SUBCATEGORIA", "ITENS", "PUREZA", "EXEMPLOS"])
    if not novas.empty:  # se a de 1 palavra já resolve, a de 2 palavras é redundante
        um = {r["PALAVRA-CHAVE SUGERIDA"]: r["SUBCATEGORIA"] for _, r in novas.iterrows() if " " not in r["PALAVRA-CHAVE SUGERIDA"]}
        novas = novas[[not (" " in k and um.get(k.split()[0]) == s)
                       for k, s in zip(novas["PALAVRA-CHAVE SUGERIDA"], novas["SUBCATEGORIA"])]]
        novas = novas.sort_values("ITENS", ascending=False)
    sem_resto = (sem.groupby(["DESCRIÇÃO DO PRODUTO", "CATEGORIA ATUAL", "SUBCATEGORIA ATUAL"]).size()
                 .rename("ITENS").reset_index().sort_values("ITENS", ascending=False))

    cols_item = ["ID LANC", "ESCOLA", "NOTA", "EMISSÃO", "DESCRIÇÃO DO PRODUTO", "CATEGORIA ATUAL", "SUBCATEGORIA ATUAL",
                 "PLANILHA: PALAVRA-CHAVE", "PLANILHA: LINHA", "PLANILHA: CATEGORIA", "PLANILHA: SUBCATEGORIA",
                 "RESULTADO DA PLANILHA", "RELATÓRIO"]
    divergencias = conf[tem & ~ok_sub][cols_item].rename(columns={"CATEGORIA ATUAL": "DEPARTAMENTO: CATEGORIA",
                                                                 "SUBCATEGORIA ATUAL": "DEPARTAMENTO: SUBCATEGORIA"})

    PASTA.mkdir(exist_ok=True)
    saida = PASTA / f"comparacao_{time.strftime('%Y%m%d_%H%M%S')}.xlsx"
    with pd.ExcelWriter(saida, engine="openpyxl") as xw:
        resumo.to_excel(xw, sheet_name="RESUMO", index=False)
        regras.to_excel(xw, sheet_name="REGRAS A CORRIGIR", index=False)
        novas.to_excel(xw, sheet_name="NOVAS PALAVRAS-CHAVE", index=False)
        sem_resto.to_excel(xw, sheet_name="SEM REGRA", index=False)
        divergencias.to_excel(xw, sheet_name="DIVERGÊNCIAS", index=False)
        por_sub.to_excel(xw, sheet_name="ACERTO POR SUBCATEGORIA", index=False)
        for ws in xw.book.worksheets:
            ws.freeze_panes = "A2"
            for col in ws.columns:
                larg = max(len(str(c.value or "")) for c in list(col)[:300])
                ws.column_dimensions[col[0].column_letter].width = min(max(larg + 2, 10), 70)
            if ws.max_row > 1:
                ws.auto_filter.ref = ws.dimensions

    # base de treino acumulada
    novos = conf[["ID LANC", "EMISSÃO", "ESCOLA", "DESCRIÇÃO DO PRODUTO", "CATEGORIA ATUAL", "SUBCATEGORIA ATUAL", "RELATÓRIO"]].rename(
        columns={"CATEGORIA ATUAL": "CATEGORIA", "SUBCATEGORIA ATUAL": "SUBCATEGORIA"})
    novos = novos.assign(**{"INCLUÍDO EM": time.strftime("%d/%m/%Y")})
    if TREINO.exists():
        antigos = pd.read_csv(TREINO, dtype=str, sep=";", encoding="utf-8-sig")
        novos = pd.concat([antigos, novos], ignore_index=True).drop_duplicates("ID LANC", keep="last")
    novos.to_csv(TREINO, index=False, sep=";", encoding="utf-8-sig")

    for _, r in resumo.iterrows():
        print(f"  {r['INDICADOR']}: {r['VALOR']}")
    print(f"  Regras com divergência: {len(regras)} | sugestões de novas palavras-chave: {len(novas)}")
    print(f"Comparação: {saida}")
    print(f"Base de treino: {TREINO} ({len(novos)} itens acumulados)")
    return saida


if __name__ == "__main__":
    main(sys.argv[1:])
