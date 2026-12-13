# -*- coding: utf-8 -*-
"""Gera output/index.html (página autônoma, somente tabelas) a partir dos CSVs
produzidos por PMI_SCWEAT_07_dezembro.py em ../resultados_PMI_SCWEAT_07_dezembro.
Não recalcula PMI nem SC-WEAT: apenas lê e embute os resultados.
Uso: python gerar_pagina.py
"""
from pathlib import Path
import json
import math
import pandas as pd

AQUI = Path(__file__).resolve().parent
RAIZ = AQUI.parent.parent / "resultados_PMI_SCWEAT_07_dezembro"
PASTAS = {1: "estrategia_1_todas_formas", 2: "estrategia_2_lemas"}

ARQS = ["validacao_pares_corpora.csv", "pmi/alvos_detalhe_pmi.csv", "pmi/relatorio_execucoes_pmi.csv",
        "sc_weat/relatorio_execucoes.csv", "sc_weat/normalizacao_corpus.csv", "sc_weat/parametros_scweat.csv"]
for e, pasta in PASTAS.items():
    for n in ["resumo_consolidado_categorias_todos_csvs_contexto2_limites.csv", "TODOS_CSvs_atributos_detalhe.csv",
              "TODOS_CSvs_atributos_resumo_categoria_origem.csv", "TODOS_CSvs_atributos_resumo_origem.csv"]:
        ARQS.append(f"pmi/{pasta}/todos/{n}")
    for n in ["scweat_categorias.csv", "scweat_pares.csv", "scweat_comparativo.csv",
              "atributos_detalhe.csv", "alvos_detalhe.csv"]:
        ARQS.append(f"sc_weat/{pasta}/todos/{n}")

# Colunas muito longas e sem uso na página (listas completas de alvos).
DESCARTAR = {"sc_weat/parametros_scweat.csv": ["alvos_feminino_sem_substituicao", "alvos_masculino_sem_substituicao"]}


def limpar(v):
    if v is None:
        return None
    if isinstance(v, float):
        if math.isnan(v):
            return None
        return int(v) if v.is_integer() and abs(v) < 1e15 else round(v, 10)
    if hasattr(v, "item"):
        return limpar(v.item())
    return v


def main():
    dados = {}
    for rel in ARQS:
        p = RAIZ / rel
        if not p.is_file():
            print("ausente:", rel)
            continue
        df = pd.read_csv(p, encoding="utf-8-sig", low_memory=False)
        df = df.drop(columns=[c for c in DESCARTAR.get(rel, []) if c in df])
        dados[rel] = {"cols": list(df.columns),
                      "rows": [[limpar(v) for v in r] for r in df.itertuples(index=False, name=None)]}
    js = json.dumps(dados, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
    html = (AQUI / "modelo_pagina.html").read_text(encoding="utf-8").replace("/*__DADOS__*/{}", js)
    (AQUI.parent / "index.html").write_text(html, encoding="utf-8")
    print(f"index.html gerado: {len(dados)} tabelas, {len(html)/1e6:.1f} MB")


if __name__ == "__main__":
    main()
