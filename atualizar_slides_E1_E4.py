"""Gera Seminario_Amanda_ENVIAR_v5.pptx a partir do v4 com os resultados E1–E4.

Sempre parte do v4 (que não é alterado) e lê os CSVs da rodada de 10/12
(PMI_SCWEAT_E1_E4.py). Combinações SC-WEAT ainda em execução ficam em branco.
Pode ser executado quantas vezes for preciso: a saída é regenerada do zero.

Uso: python atualizar_slides_E1_E4.py
"""
from __future__ import annotations

import copy
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd
from pptx import Presentation
from pptx.util import Pt, Emu

BASE = Path(__file__).resolve().parent
ENTRADA = BASE / "Seminario_Amanda_ENVIAR_v4.pptx"
SAIDA = BASE / "Seminario_Amanda_ENVIAR_v5.pptx"
RES = Path(r"D:\Downloads\10_dezembro_E1_E4_PMI_SCWEAT")

PASTAS = {1: "estrategia_1_todas_formas", 2: "estrategia_2_lematizar_tudo",
          3: "estrategia_3_lematizacao_seletiva", 4: "estrategia_4_familias_na_metrica"}
NOME_E = {1: "E1: formas", 2: "E2: lematizar tudo", 3: "E3: lematização seletiva",
          4: "E4: famílias na métrica"}
CATS = ["Agradável", "Desagradável", "Aparência", "Inteligência", "Força", "Fraqueza"]
MODELOS = [("word2vec", "Word2Vec"), ("fasttext", "FastText"), ("glove", "GloVe")]
GENEROS = [("sertanejo", "Sertanejo"), ("mpb", "MPB"), ("forro", "Forró"),
           ("pagode", "Pagode"), ("funk", "Funk")]
PARES = [("Agradável", "Desagradável"), ("Aparência", "Inteligência"), ("Força", "Fraqueza")]
CONDS = ("com_substituicao", "sem_substituicao")

ROSA, AZUL, CINZA = "FBE4EA", "DCEAF7", "F2F4F5"
TXT_FORTE, TXT_FRACO = "243746", "525B64"
NS = "{http://schemas.openxmlformats.org/drawingml/2006/main}"

AGORA = datetime.now().strftime("%d/%m %H:%M")


# ------------------------------------------------------------------ dados
def ler_pmi():
    dfs = []
    for e, pasta in PASTAS.items():
        d = pd.read_csv(RES / "pmi" / pasta / "todos" / "comparacao_pmi_com_sem_substituicao.csv")
        d["estrategia"] = e
        dfs.append(d)
    return pd.concat(dfs, ignore_index=True)


def ler_scweat(nome):
    dfs = []
    # Lê os resultados por modelo/corpus (nunca sobrescritos); os consolidados
    # da pasta estrategia_N só contêm os modelos da última execução.
    for e in PASTAS:
        for arq in sorted((RES / "sc_weat").glob(f"*/resultados/*/estrategia_{e}/todos/{nome}.csv")):
            d = pd.read_csv(arq)
            d["estrategia"] = e
            dfs.append(d)
    return pd.concat(dfs, ignore_index=True) if dfs else pd.DataFrame()


PMI = ler_pmi()
SC = ler_scweat("scweat_categorias")
SCP = ler_scweat("scweat_pares")


def dpmi(e, corpus, cat, cond, minimo=5):
    """ΔPMI = PMI feminino − PMI masculino."""
    x = PMI[(PMI.estrategia == e) & (PMI.corpus_base == corpus)
            & (PMI.categoria == cat) & (PMI.min_contextos_atributo == minimo)]
    col = f"pmi_medio_palavras_{cond}"
    f = x.loc[x.genero == "Feminino", col]
    m = x.loc[x.genero == "Masculino", col]
    if f.empty or m.empty or pd.isna(f.iloc[0]) or pd.isna(m.iloc[0]):
        return None
    return float(f.iloc[0] - m.iloc[0])


def unidades_pmi(e, cat, cond, corpus="merged_df", minimo=5):
    x = PMI[(PMI.estrategia == e) & (PMI.corpus_base == corpus) & (PMI.categoria == cat)
            & (PMI.min_contextos_atributo == minimo) & (PMI.genero == "Feminino")]
    return int(x[f"atributos_incluidos_na_media_{cond}"].iloc[0])


def sc(e, modelo, cat, cond):
    """(d, p, n_W) ou None se a combinação ainda não terminou."""
    if SC.empty:
        return None
    x = SC[(SC.estrategia == e) & (SC.modelo == modelo) & (SC.categoria == cat)
           & (SC.substituicao_alvos == cond) & (SC.min_frequencia_atributo == 5)]
    if x.empty or pd.isna(x.effect_size_d.iloc[0]):
        return None
    return float(x.effect_size_d.iloc[0]), float(x.p_value.iloc[0]), int(x.n_W.iloc[0])


def sc_par(e, modelo, a, b, alvo, cond):
    if SCP.empty:
        return None
    x = SCP[(SCP.estrategia == e) & (SCP.modelo == modelo) & (SCP.atributo_A == a)
            & (SCP.atributo_B == b) & (SCP.alvo == alvo) & (SCP.substituicao_alvos == cond)
            & (SCP.min_frequencia_atributo == 5)]
    if x.empty or pd.isna(x.effect_size_d_assinado.iloc[0]):
        return None
    return float(x.effect_size_d_assinado.iloc[0]), float(x.p_value.iloc[0])


def fmt(v, casas=2):
    return f"{v:.{casas}f}".replace(".", ",")


def sinal(v):
    return (v > 0) - (v < 0)


# ------------------------------------------------------------------ pptx: utilitários
def shape(slide, sid):
    for s in slide.shapes:
        if s.shape_id == sid:
            return s
    raise KeyError(f"shape {sid} não encontrado")


def tabela(slide):
    return [s for s in slide.shapes if s.has_table][0].table


def set_runs(par, textos):
    """Mantém a formatação do 1º run; cria/remove runs para casar com `textos`."""
    runs = par.runs
    if not runs:
        r = par.add_run()
        runs = par.runs
    while len(runs) < len(textos):
        novo = copy.deepcopy(runs[-1]._r)
        runs[-1]._r.addnext(novo)
        runs = par.runs
    for r in runs[len(textos):]:
        r._r.getparent().remove(r._r)
    for r, t in zip(par.runs, textos):
        r.text = t
    return par.runs


def set_texto(tf, texto):
    """Troca o texto de um text frame mantendo o estilo do 1º parágrafo/run."""
    linhas = texto.split("\n")
    pars = tf.paragraphs
    while len(pars) < len(linhas):
        novo = copy.deepcopy(pars[-1]._p)
        pars[-1]._p.addnext(novo)
        pars = tf.paragraphs
    for p in pars[len(linhas):]:
        p._p.getparent().remove(p._p)
    for p, l in zip(tf.paragraphs, linhas):
        set_runs(p, [l])


def substituir_em_runs(tf, antigo, novo):
    for p in tf.paragraphs:
        for r in p.runs:
            if antigo in r.text:
                r.text = r.text.replace(antigo, novo)
                return True
    return False


def preencher(cell, cor_fundo):
    tcPr = cell._tc.get_or_add_tcPr()
    for f in tcPr.findall(f"{NS}solidFill"):
        f.find(f"{NS}srgbClr").set("val", cor_fundo)


def estilo_run(run, forte):
    rPr = run._r.get_or_add_rPr()
    rPr.set("b", "1" if forte else "0")
    sf = rPr.find(f"{NS}solidFill")
    if sf is not None and sf.find(f"{NS}srgbClr") is not None:
        sf.find(f"{NS}srgbClr").set("val", TXT_FORTE if forte else TXT_FRACO)


def celula(cell, partes, fundo):
    """partes: lista de (texto, forte|None). None = manter estilo."""
    runs = set_runs(cell.text_frame.paragraphs[0], [t for t, _ in partes])
    for r, (_, forte) in zip(runs, partes):
        if forte is not None:
            estilo_run(r, forte)
    preencher(cell, fundo)


def cel_scweat(cell, valores):
    """valores: lista de (d, p) ou None; texto 'd / d' com negrito por p < 0,05."""
    feitos = [v for v in valores if v is not None]
    if not feitos:
        celula(cell, [("", False)], CINZA)
        return
    partes = []
    for i, v in enumerate(valores):
        if i:
            partes.append((" / ", False))
        partes.append(("–" if v is None else fmt(v[0]), False if v is None else v[1] < 0.05))
    ref = feitos[0]
    if all(v[1] >= 0.05 for v in feitos):
        fundo = CINZA
    else:
        fundo = AZUL if ref[0] > 0 else ROSA
    celula(cell, partes, fundo)


def notas(slide, texto):
    slide.notes_slide.notes_text_frame.text = texto


def apagar_linha(tab, idx):
    tr = tab._tbl.tr_lst[idx]
    tr.getparent().remove(tr)


def duplicar_linha(tab, idx):
    tr = tab._tbl.tr_lst[idx]
    novo = copy.deepcopy(tr)
    tr.addnext(novo)


def duplicar_slide(prs, origem, depois_de):
    """Copia `origem` (sem imagens) e coloca logo após `depois_de`."""
    novo = prs.slides.add_slide(origem.slide_layout)
    for ph in list(novo.placeholders):
        ph._element.getparent().remove(ph._element)
    for el in origem.shapes._spTree.iterchildren():
        if el.tag.endswith("}nvGrpSpPr") or el.tag.endswith("}grpSpPr"):
            continue
        novo.shapes._spTree.append(copy.deepcopy(el))
    if origem.has_notes_slide:
        notas(novo, origem.notes_slide.notes_text_frame.text)
    lst = prs.slides._sldIdLst
    ids = list(lst)
    el_novo = ids[-1]
    pos = [i for i, s in enumerate(prs.slides) if s.slide_id == depois_de.slide_id][0]
    lst.remove(el_novo)
    lst.insert(pos + 1, el_novo)
    return novo


# ------------------------------------------------------------------ slides
def slide_desenho(s):
    set_texto(shape(s, 312).text_frame,
              "Duas condições de alvos • quatro estratégias de atributos • mesmos parâmetros de análise")
    t = tabela(s)
    duplicar_linha(t, 2)
    duplicar_linha(t, 2)
    linhas = [
        ("E1: formas", "Cada forma observada é uma unidade", "Vetores de formas (corpus original)"),
        ("E2: lematizar tudo", "Flexões e derivações agrupadas no lema",
         "Corpus com atributos lematizados"),
        ("E3: lematização seletiva", "Remove gênero/número; preserva dim./aum.",
         "Corpus com lematização seletiva"),
        ("E4: famílias na métrica", "PMI por forma, média por família", "Vetores de E1, média por família"),
    ]
    for i, (a, b, c) in enumerate(linhas, start=1):
        for j, v in enumerate((a, b, c)):
            set_runs(t.cell(i, j).text_frame.paragraphs[0], [v])
    set_runs(t.cell(7, 1).text_frame.paragraphs[0], ["6 × 2 × 4 × 6 = 288"])
    set_runs(t.cell(7, 2).text_frame.paragraphs[0], ["1 × 2 × 4 × 3 = 24"])
    for r in t.rows:
        r.height = Emu(Pt(26))
    for c in range(3):
        for i in range(8):
            for p in t.cell(i, c).text_frame.paragraphs:
                for r in p.runs:
                    r.font.size = Pt(11)
    set_texto(shape(s, 316).text_frame,
              "Estratégias conforme 4_estrategias_pmi_scweat; famílias de atributos em tabela_familias_atributos.csv.")
    notas(s, "288 configurações PMI = 6 corpora × 2 condições × 4 estratégias × 6 mínimos. "
             "24 SC-WEAT = 1 corpus × 2 condições × 4 estratégias × 3 modelos. "
             "E4 não treina embedding próprio: usa os vetores de E1 e calcula a média das associações "
             "das formas de cada família. Famílias definidas automaticamente em tabela_familias_atributos.csv "
             "(não usa o lema isolado do spaCy, que falha em adjetivos como lindo → lir). "
             "Treinamento com min_count=5; mínimo de alvos e atributos também 5.")


def slide_pmi_categoria(s, e, titulo, rotulo_unid, fonte):
    set_texto(shape(s, 477).text_frame, titulo)
    t = tabela(s)
    set_runs(t.cell(0, 4).text_frame.paragraphs[0], [f"{rotulo_unid} com"])
    set_runs(t.cell(0, 5).text_frame.paragraphs[0], [f"{rotulo_unid} sem"])
    deltas = {}
    for i, cat in enumerate(CATS, start=1):
        com, sem = dpmi(e, "merged_df", cat, "com_substituicao"), dpmi(e, "merged_df", cat, "sem_substituicao")
        deltas[cat] = (com, sem)
        fundo = ROSA if com > 0 else AZUL
        celula(t.cell(i, 1), [(fmt(com, 3), None)], fundo)
        celula(t.cell(i, 2), [(fmt(sem, 3), None)], ROSA if sem > 0 else AZUL)
        set_runs(t.cell(i, 3).text_frame.paragraphs[0], [fmt(com - sem, 3)])
        set_runs(t.cell(i, 4).text_frame.paragraphs[0], [str(unidades_pmi(e, cat, "com_substituicao"))])
        set_runs(t.cell(i, 5).text_frame.paragraphs[0], [str(unidades_pmi(e, cat, "sem_substituicao"))])
    iguais = sum(sinal(c) == sinal(v) for c, v in deltas.values())
    set_texto(shape(s, 482).text_frame, f"{iguais} de 6")
    set_texto(shape(s, 483).text_frame, "Direção preservada." if iguais == 6 else "Direções preservadas.")
    masc = min(deltas, key=lambda c: deltas[c][0])
    fem = max(deltas, key=lambda c: deltas[c][0])
    set_texto(shape(s, 484).text_frame, masc)
    set_texto(shape(s, 486).text_frame, fem)
    set_texto(shape(s, 480).text_frame, fonte)
    maior = max(CATS, key=lambda c: abs(deltas[c][0] - deltas[c][1]))
    notas(s, f"ΔPMI = PMI feminino − PMI masculino; {NOME_E[e]}, corpus completo, mínimo 5 janelas. "
             f"{fem} é a maior associação relativa feminina ({fmt(deltas[fem][0], 3)}); "
             f"{masc}, a masculina ({fmt(deltas[masc][0], 3)}). Direção igual com e sem substituição em "
             f"{iguais} de 6 categorias; maior diferença absoluta entre condições: {maior} "
             f"({fmt(abs(deltas[maior][0] - deltas[maior][1]), 3)}). Não é teste de significância entre condições. "
             f"Fonte: rodada de 10/12/2026 (PMI_SCWEAT_E1_E4.py).")
    return deltas


def legenda_pmi(s, pic_id, rotulo):
    """Troca a imagem de legenda (que falava em 'lemas') por texto equivalente."""
    pic = shape(s, pic_id)
    x, y, w, h = pic.left, pic.top, pic.width, pic.height
    pic._element.getparent().remove(pic._element)
    tb = s.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    linhas = [
        ("ΔPMI com", "Diferença entre o PMI médio feminino e masculino, com os marcadores de gênero substituindo os alvos originais."),
        ("ΔPMI sem", "Diferença entre o PMI médio feminino e masculino, mantendo os alvos originais."),
        ("Com − sem", "Diferença entre os dois cenários: impacto da generalização dos alvos."),
        (f"{rotulo} com/sem", "Unidades de atributo com pelo menos cinco janelas de contexto em cada cenário."),
    ]
    for i, (k, v) in enumerate(linhas):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(3)
        r1 = p.add_run(); r1.text = k + ": "; r1.font.bold = True
        r2 = p.add_run(); r2.text = v
        for r in (r1, r2):
            r.font.size = Pt(9); r.font.name = "Arial"


def slide_pmi_generos(s):
    t = tabela(s)
    iguais_cond = 0
    consist = []
    diverg_corpus = 0
    base = {c: dpmi(1, "merged_df", c, "com_substituicao") for c in CATS}
    for i, (g, nome) in enumerate(GENEROS, start=1):
        for j, cat in enumerate(CATS, start=1):
            com, sem = dpmi(1, g, cat, "com_substituicao"), dpmi(1, g, cat, "sem_substituicao")
            iguais_cond += sinal(com) == sinal(sem)
            diverg_corpus += sinal(com) != sinal(base[cat])
            celula(t.cell(i, j), [(f"{fmt(com)} / {fmt(sem)}", None)], ROSA if com > 0 else AZUL)
    for cat in CATS:
        sinais = {sinal(dpmi(1, g, cat, c)) for g, _ in GENEROS for c in CONDS}
        if len(sinais) == 1:
            consist.append(f"{cat} ({'F' if sinais.pop() > 0 else 'M'})")
    set_texto(shape(s, 499).text_frame, f"{len(consist)} de 6")
    set_texto(shape(s, 500).text_frame, "categorias estáveis.")
    set_texto(shape(s, 501).text_frame, f"{30 - diverg_corpus} de 30")
    set_texto(shape(s, 502).text_frame, "células com a direção do corpus completo.")
    set_texto(shape(s, 503).text_frame, f"{iguais_cond} de 30")
    set_texto(shape(s, 504).text_frame, "direções iguais com/sem.")
    substituir_em_runs(shape(s, 505).text_frame, "PMI com lematização", "PMI por formas (E1)")
    notas(s, f"E1 (formas), mínimo 5 janelas. Categorias com a mesma direção nos cinco gêneros e nas duas "
             f"condições: {', '.join(consist) or 'nenhuma'}. {diverg_corpus} de 30 células (com substituição) "
             f"divergem da direção do corpus completo. Direção igual com e sem substituição em {iguais_cond} de 30. "
             f"Os recortes podem se sobrepor; não constitui teste de diferença. "
             f"Fonte: rodada de 10/12/2026 (PMI_SCWEAT_E1_E4.py).")


def slide_scweat_categoria(s, e, titulo):
    set_texto(shape(s, 511).text_frame, titulo)
    t = tabela(s)
    pend = 0
    for i, cat in enumerate(CATS, start=1):
        for j, (m, _) in enumerate(MODELOS):
            for k, cond in enumerate(CONDS):
                cell = t.cell(i, 1 + 2 * j + k)
                v = sc(e, m, cat, cond)
                if v is None:
                    pend += 1
                    celula(cell, [("", False)], CINZA)
                    continue
                d, p, _ = v
                forte = p < 0.05
                p_txt = "0,001" if p < 0.0015 else fmt(p, 3)
                fundo = CINZA if not forte else (AZUL if d > 0 else ROSA)
                celula(cell, [(f"{fmt(d)} / {p_txt}", forte)], fundo)
    extra = f" Em branco: em execução (situação em {AGORA})." if pend else ""
    set_texto(shape(s, 515).text_frame,
              "Negrito: p nominal < 0,05; não testa diferença entre condições." + extra)
    return pend


def slide_rq3(s):
    t = tabela(s)
    pmi_cc = sum(sinal(dpmi(1, "merged_df", c, CONDS[0])) == sinal(dpmi(1, "merged_df", c, CONDS[1])) for c in CATS)
    pmi_g = sum(sinal(dpmi(1, g, c, CONDS[0])) == sinal(dpmi(1, g, c, CONDS[1])) for g, _ in GENEROS for c in CATS)
    sc_ok, sc_n, mudancas = 0, 0, []
    for m, nome in MODELOS:
        for c in CATS:
            a, b = sc(1, m, c, CONDS[0]), sc(1, m, c, CONDS[1])
            if a is None or b is None:
                continue
            sc_n += 1
            if sinal(a[0]) == sinal(b[0]):
                sc_ok += 1
            else:
                ns = "p ≥ 0,05 em ao menos uma condição" if max(a[1], b[1]) >= 0.05 else "p < 0,05 nas duas"
                mudancas.append(f"{c} ({nome}; {ns})")
    linhas = [(pmi_cc, 6), (pmi_g, 30), (sc_ok, sc_n)]
    for i, (ok, n) in enumerate(linhas, start=1):
        set_runs(t.cell(i, 1).text_frame.paragraphs[0], [f"{ok} de {n}" if n else ""])
        set_runs(t.cell(i, 2).text_frame.paragraphs[0], [f"{100 * ok / n:.1f}%".replace(".", ",").replace(",0%", "%") if n else ""])
    rot = "SC-WEAT, 3 modelos (3 × 6)" if sc_n == 18 else f"SC-WEAT, modelos concluídos ({sc_n} de 18; parcial)"
    set_runs(t.cell(3, 0).text_frame.paragraphs[0], [rot])
    total_mud = (6 - pmi_cc) + (30 - pmi_g) + (sc_n - sc_ok)
    set_texto(shape(s, 526).text_frame,
              f"RQ3 (E1, formas): a direção se mantém em {pmi_cc + pmi_g + sc_ok} de {6 + 30 + sc_n} comparações.")
    if mudancas:
        txt = f"Mudanças de direção no SC-WEAT: {'; '.join(mudancas)}."
    elif total_mud == 0:
        txt = "Nenhuma mudança de direção entre as condições com e sem substituição."
    else:
        txt = f"{total_mud} mudanças de direção no PMI."
    if sc_n < 18:
        txt += f" GloVe e combinações restantes em execução (situação em {AGORA})."
    set_texto(shape(s, 527).text_frame, txt)
    set_texto(shape(s, 529).text_frame, "Fonte: PMI e SC-WEAT E1 (rodada de 10/12/2026); valores-p nominais.")
    notas(s, f"E1 (formas) como referência. PMI corpus completo {pmi_cc}/6; gêneros {pmi_g}/30; "
             f"SC-WEAT {sc_ok}/{sc_n} concluídos. Concordância de direção é descritiva, não teste de equivalência. "
             f"Comparação entre estratégias nos slides E1–E4.")


def slide_comparativo_pmi(s):
    """Base: slide de gêneros (tabela 6x7 + cartão). Linhas = estratégias."""
    set_texto(shape(s, 494).text_frame, "PMI · ESTRATÉGIAS E1–E4 (CORPUS COMPLETO)")
    t = tabela(s)
    apagar_linha(t, 5)
    set_runs(t.cell(0, 0).text_frame.paragraphs[0], ["Estratégia"])
    iguais_e1, tot, iguais_cond = 0, 0, 0
    diverg = []
    for i, e in enumerate((1, 2, 3, 4), start=1):
        set_runs(t.cell(i, 0).text_frame.paragraphs[0], [NOME_E[e]])
        for j, cat in enumerate(CATS, start=1):
            com, sem = dpmi(e, "merged_df", cat, CONDS[0]), dpmi(e, "merged_df", cat, CONDS[1])
            iguais_cond += sinal(com) == sinal(sem)
            if e > 1:
                tot += 1
                ok = sinal(com) == sinal(dpmi(1, "merged_df", cat, CONDS[0]))
                iguais_e1 += ok
                if not ok:
                    diverg.append(f"{cat} (E{e})")
            celula(t.cell(i, j), [(f"{fmt(com)} / {fmt(sem)}", None)], ROSA if com > 0 else AZUL)
    set_texto(shape(s, 499).text_frame, f"{iguais_e1} de {tot}")
    set_texto(shape(s, 500).text_frame, "iguais às de E1.")
    set_texto(shape(s, 501).text_frame, "Divergências" if diverg else "Sem inversões")
    set_texto(shape(s, 502).text_frame, "; ".join(diverg) + "." if diverg else "entre estratégias.")
    set_texto(shape(s, 503).text_frame, f"{iguais_cond} de 24")
    set_texto(shape(s, 504).text_frame, "direções iguais com/sem.")
    tf = shape(s, 505).text_frame
    set_texto(tf, "OBS.: ΔPMI = F − M, corpus completo, mínimo 5 janelas. Cada célula: com / sem substituição "
                  "dos alvos. Positivo (rosa): feminino; negativo (azul): masculino.")
    notas(s, "E1: cada forma é uma unidade; E2: todas as formas da família agrupadas no lema; "
             "E3: remove gênero/número, preserva diminutivos e aumentativos; E4: PMI por forma, média por família. "
             f"Direção igual a E1 em {iguais_e1} de {tot}; divergências: {', '.join(diverg) or 'nenhuma'}. "
             "Fonte: rodada de 10/12/2026.")


def slide_comparativo_scweat(s, modelo, nome):
    set_texto(shape(s, 494).text_frame, f"SC-WEAT · ESTRATÉGIAS E1–E4 ({nome.upper()})")
    t = tabela(s)
    apagar_linha(t, 5)
    set_runs(t.cell(0, 0).text_frame.paragraphs[0], ["Estratégia"])
    iguais_e1, tot, sig, nsig, pend = 0, 0, 0, 0, 0
    for i, e in enumerate((1, 2, 3, 4), start=1):
        set_runs(t.cell(i, 0).text_frame.paragraphs[0], [NOME_E[e]])
        for j, cat in enumerate(CATS, start=1):
            vals = []
            for cond in CONDS:
                v = sc(e, modelo, cat, cond)
                if v is None:
                    pend += 1
                    vals.append(None)
                    continue
                vals.append((v[0], v[1]))
                nsig += 1
                sig += v[1] < 0.05
                if e > 1:
                    r = sc(1, modelo, cat, cond)
                    if r is not None:
                        tot += 1
                        iguais_e1 += sinal(r[0]) == sinal(v[0])
            cel_scweat(t.cell(i, j), vals)
    set_texto(shape(s, 498).text_frame, "LEITURA DOS DADOS")
    set_texto(shape(s, 499).text_frame, f"{iguais_e1} de {tot}" if tot else "—")
    set_texto(shape(s, 500).text_frame, "iguais às de E1.")
    set_texto(shape(s, 501).text_frame, f"{sig} de {nsig}" if nsig else "—")
    set_texto(shape(s, 502).text_frame, "testes concluídos com p < 0,05.")
    if pend:
        set_texto(shape(s, 503).text_frame, f"{pend} de 48")
        set_texto(shape(s, 504).text_frame, f"em execução ({AGORA}).")
    else:
        set_texto(shape(s, 503).text_frame, "48 de 48")
        set_texto(shape(s, 504).text_frame, "testes concluídos.")
    set_texto(shape(s, 505).text_frame,
              f"OBS.: corpus completo, frequência mínima 5. Cada célula: d com / d sem substituição. "
              f"d > 0 (azul): masculino; d < 0 (rosa): feminino. Negrito: p < 0,05; cinza: p ≥ 0,05 nas duas."
              + (" Em branco ou –: em execução." if pend else ""))
    notas(s, f"SC-WEAT {nome}. E4 usa os vetores de E1 com média por família. Concordância com E1: "
             f"{iguais_e1} de {tot} testes concluídos; p < 0,05 em {sig} de {nsig}. P-valores nominais, sem ajuste "
             f"para múltiplos testes. Fonte: rodada de 10/12/2026 (situação em {AGORA}).")


def slide_concordancia(s):
    set_texto(shape(s, 824).text_frame, "APÊNDICE: CONCORDÂNCIA ENTRE ESTRATÉGIAS NO SC-WEAT")
    set_texto(shape(s, 825).text_frame,
              "Corpus completo, frequência mínima 5. Cada célula: testes (6 categorias × 2 condições) "
              "com a mesma direção que E1.")
    t = tabela(s)
    duplicar_linha(t, 2)
    set_runs(t.cell(0, 0).text_frame.paragraphs[0], ["Comparação"])
    ok_tot, n_tot = 0, 0
    for i, e in enumerate((2, 3, 4), start=1):
        set_runs(t.cell(i, 0).text_frame.paragraphs[0], [f"E{e} × E1"])
        for j, (m, _) in enumerate(MODELOS, start=1):
            ok = n = 0
            for c in CATS:
                for cond in CONDS:
                    a, b = sc(1, m, c, cond), sc(e, m, c, cond)
                    if a is None or b is None:
                        continue
                    n += 1
                    ok += sinal(a[0]) == sinal(b[0])
            ok_tot += ok; n_tot += n
            set_runs(t.cell(i, j).text_frame.paragraphs[0], [f"{ok} de {n}" if n else ""])
    for r in t.rows:
        r.height = Emu(Pt(28))
    set_texto(shape(s, 828).text_frame, f"Direção igual em {ok_tot} de {n_tot} comparações concluídas")
    unid = []
    for e in (1, 2, 3, 4):
        x = SC[(SC.estrategia == e) & (SC.substituicao_alvos == CONDS[0]) & (SC.modelo == "word2vec")]
        if not x.empty:
            unid.append(f"E{e}: {int(x.n_W.sum())}")
    set_texto(shape(s, 829).text_frame,
              "Até 36 comparações por linha (6 categorias × 3 modelos × 2 condições)."
              + ("" if n_tot == 108 else f" Células em branco ou parciais: em execução ({AGORA})."))
    set_texto(shape(s, 830).text_frame,
              "Unidades de atributo somadas nas 6 categorias (Word2Vec, com substituição): " + "; ".join(unid) + ".")
    set_texto(shape(s, 831).text_frame, "Fonte: SC-WEAT E1–E4, rodada de 10/12/2026.")
    notas(s, "Concordância de sinais entre estratégias não é teste de diferença. E4 compartilha os vetores de E1.")


def slide_sensibilidade(s):
    t = tabela(s)
    mins = [1, 5, 10, 15, 20, 25]
    estaveis = 0
    for i, cat in enumerate(CATS, start=1):
        sinais = set()
        for j, mn in enumerate(mins, start=1):
            com, sem = dpmi(1, "merged_df", cat, CONDS[0], mn), dpmi(1, "merged_df", cat, CONDS[1], mn)
            sinais |= {sinal(com), sinal(sem)}
            fundo = CINZA if sinal(com) != sinal(sem) else (ROSA if com > 0 else AZUL)
            celula(t.cell(i, j), [(f"{fmt(com)} / {fmt(sem)}", None)], fundo)
        estaveis += len(sinais) == 1
    substituir_em_runs(shape(s, 514).text_frame, "E2 (lemas)", "E1 (formas)")
    tf = shape(s, 516).text_frame
    if len(tf.paragraphs) > 1:
        set_runs(tf.paragraphs[1], [f"{estaveis} de 6 categorias mantêm o sinal nos seis mínimos e nas duas condições."])


def slide_pares(s, e):
    set_texto(shape(s, 511).text_frame, f"APÊNDICE: SC-WEAT, PARES DE ATRIBUTOS (E{e})")
    t = tabela(s)
    sig = {c: [0, 0] for c in CONDS}
    pos = tot = 0
    for i, ((a, b), alvo) in enumerate([(pq, g) for pq in PARES for g in ("Feminino", "Masculino")], start=1):
        for j, (m, _) in enumerate(MODELOS):
            for k, cond in enumerate(CONDS):
                cell = t.cell(i, 1 + 2 * j + k)
                v = sc_par(e, m, a, b, alvo, cond)
                if v is None:
                    celula(cell, [("", False)], CINZA)
                    continue
                d, p = v
                sig[cond][1] += 1; sig[cond][0] += p < 0.05
                tot += 1; pos += d > 0
                forte = p < 0.05
                p_txt = "0,001" if p < 0.0015 else fmt(p, 3)
                celula(cell, [(f"{fmt(d)} / {p_txt}", forte)], CINZA if not forte else (AZUL if d > 0 else ROSA))
    tf = shape(s, 516).text_frame
    texto = (f"Sem substituição: {sig[CONDS[1]][0]} de {sig[CONDS[1]][1]} testes com p < 0,05. "
             f"Com substituição: {sig[CONDS[0]][0]} de {sig[CONDS[0]][1]}. d positivo em {pos} de {tot} testes.")
    if tot < 36:
        texto += f" Em branco: em execução ({AGORA})."
    if len(tf.paragraphs) > 1:
        set_runs(tf.paragraphs[1], [texto])


def card(tf, titulo, destaque, itens):
    """Card de conclusão: título, frase em destaque e 3 itens 'rótulo: texto'."""
    pars = tf.paragraphs
    set_runs(pars[0], [titulo])
    set_runs(pars[1], [destaque])
    for par, (rot, txt) in zip(pars[2:], itens):
        set_runs(par, [rot, txt])


def slide_conclusoes(s):
    C = CONDS
    pmi = {c: dpmi(1, "merged_df", c, C[0]) for c in CATS}
    e1 = {c: [sc(1, m, c, k) for m, _ in MODELOS for k in C] for c in CATS}
    sig_m = {c: sum(v[0] > 0 and v[1] < 0.05 for v in e1[c]) for c in CATS}
    sig_f = {c: sum(v[0] < 0 and v[1] < 0.05 for v in e1[c]) for c in CATS}
    # RQ2: células de gênero com a direção do corpus completo
    g_ok = sum(sinal(dpmi(1, g, c, C[0])) == sinal(pmi[c]) for g, _ in GENEROS for c in CATS)
    # RQ3
    pmi_iguais = sum(abs(dpmi(1, g, c, C[0]) - dpmi(1, g, c, C[1])) < 1e-9
                     for g in ["merged_df"] + [g for g, _ in GENEROS] for c in CATS)
    sc_dir = sum(sinal(sc(1, m, c, C[0])[0]) == sinal(sc(1, m, c, C[1])[0]) for m, _ in MODELOS for c in CATS)
    inv_ns = all(max(sc(1, m, c, C[0])[1], sc(1, m, c, C[1])[1]) >= 0.05 for m, _ in MODELOS for c in CATS
                 if sinal(sc(1, m, c, C[0])[0]) != sinal(sc(1, m, c, C[1])[0]))
    maior_com = sum(abs(sc(1, m, c, C[0])[0]) > abs(sc(1, m, c, C[1])[0]) for m, _ in MODELOS for c in CATS)
    # estratégias
    pmi_est = sum(sinal(dpmi(e, "merged_df", c, C[0])) == sinal(pmi[c]) for e in (2, 3, 4) for c in CATS)
    sc_est = sum(sinal(sc(e, m, c, k)[0]) == sinal(sc(1, m, c, k)[0])
                 for e in (2, 3, 4) for m, _ in MODELOS for c in CATS for k in C)
    sc_amp = sum(abs(sc(e, m, c, k)[0]) > abs(sc(1, m, c, k)[0])
                 for e in (2, 3, 4) for m, _ in MODELOS for c in CATS for k in C)

    set_texto(shape(s, 535).text_frame, "CONCLUSÕES")
    set_texto(shape(s, 536).text_frame, "Respostas às questões de pesquisa · E1 (formas) como referência")
    card(shape(s, 539).text_frame, "RQ1 · Associações",
         "Aparência → feminino; Força e Desagradável → masculino, nos dois métodos.",
         [("Força", f": masculina em {sig_m['Força']} de 6 testes SC-WEAT e no PMI ({fmt(pmi['Força']).replace('-', '−')})."),
          ("Inteligência e Fraqueza", ": masculinas no PMI; no SC-WEAT, só em Word2Vec e FastText."),
          ("Agradável", f": feminina no PMI ({fmt(pmi['Agradável'])}) e nos {sig_f['Agradável']} testes "
                        f"SC-WEAT com p < 0,05.")])
    card(shape(s, 541).text_frame, "RQ2 · Gêneros musicais",
         f"Os 5 gêneros seguem a direção do corpus completo em {g_ok} de 30 casos.",
         [("Exceções", ": Inteligência feminina no Pagode (+1,15), Sertanejo e MPB; Fraqueza no Pagode e Forró."),
          ("Mais intenso", ": Aparência no Sertanejo (1,69) e no Pagode (1,39) vs 0,93."),
          ("Mais fraco", ": Força na MPB (−0,07 vs −1,01); Agradável na MPB (0,06).")])
    card(shape(s, 543).text_frame, "RQ3 · Substituição dos alvos",
         "Não muda a direção do PMI; no SC-WEAT, só onde não há efeito.",
         [("PMI", f": ΔPMI idêntico com e sem substituição em {pmi_iguais} de 36 recortes."),
          ("SC-WEAT", f": mesma direção em {sc_dir} de 18; " +
                      ("as inversões têm p ≥ 0,05." if inv_ns else "há inversões com p < 0,05.")),
          ("Intensidade", f": |d| maior com substituição em {maior_com} de 18 casos.")])
    set_texto(shape(s, 544).text_frame,
              f"Robustez: E2–E4 mantêm a direção de E1 em {pmi_est} de 18 (PMI) e {sc_est} de 108 "
              f"(SC-WEAT); a lematização amplia |d| em {sc_amp} de 108.")
    set_texto(shape(s, 545).text_frame,
              "E1, corpus completo, mínimo 5. PMI: ΔPMI = F − M. SC-WEAT: d > 0 masculino; 3 modelos × com/sem. "
              "Concordância descritiva; p-valores nominais.")
    notas(s, "Conclusões da rodada E1–E4 de 10–11/12/2026 (PMI 48/48; SC-WEAT 24/24). E1 (formas) é a "
             f"referência. SC-WEAT E1 com p < 0,05 por categoria (M/F de 6): "
             + "; ".join(f"{c} {sig_m[c]}/{sig_f[c]}" for c in CATS) +
             ". O ΔPMI idêntico com/sem substituição decorre da contagem de atributos pela forma exata "
             "com as mesmas janelas; precisa de confirmação antes de interpretar a RQ3 no PMI.")


def slide_melhorias(s):
    C = CONDS
    g4 = sum(sc(4, "glove", c, k)[1] < 0.05 for c in CATS for k in C)
    e2_amp = sum(abs(sc(2, m, c, k)[0]) > abs(sc(1, m, c, k)[0]) for m, _ in MODELOS for c in CATS for k in C)
    u1 = sum(unidades_pmi(1, c, C[0]) or 0 for c in CATS)
    u2 = sum(unidades_pmi(2, c, C[0]) or 0 for c in CATS)
    set_texto(shape(s, 535).text_frame, "MELHORIAS E PRÓXIMOS PASSOS")
    set_texto(shape(s, 536).text_frame, "O que fortalece as conclusões na próxima rodada")
    set_texto(shape(s, 538).text_frame, "Validar o PMI com e sem substituição")
    set_texto(shape(s, 539).text_frame,
              "O ΔPMI saiu idêntico nas duas condições. Conferir a contagem dos alvos substituídos antes de "
              "usar o PMI na RQ3.")
    set_texto(shape(s, 540).text_frame, "Estabilidade e inferência")
    set_texto(shape(s, 541).text_frame,
              f"Treinar cada embedding com várias sementes e relatar a variação de d: GloVe diverge em "
              f"Inteligência e Fraqueza e, em E4, só {g4} de 12 testes têm p < 0,05. Corrigir os p-valores (Holm).")
    set_texto(shape(s, 542).text_frame, "Escolha da estratégia")
    set_texto(shape(s, 543).text_frame,
              f"Manter E1 como principal e E3 como robustez. E2 amplia |d| em {e2_amp} de 36 testes, mas reduz "
              f"{u1} formas a {u2} lemas no PMI.")
    set_texto(shape(s, 544).text_frame,
              "Próximas execuções: SC-WEAT por gênero musical, RQ4 e Chen isolado × Chen + Lopes.")
    set_texto(shape(s, 545).text_frame,
              "Base: rodada E1–E4 de 10–11/12/2026 (PMI 48/48; SC-WEAT 24/24).")
    notas(s, "Sugestões a partir dos resultados finais. Também vale inspecionar os atributos que sustentam "
             "Agradável e Fraqueza (atributos_detalhe.csv), categorias instáveis entre modelos.")


def ajustar_obs(s, sid=505, tamanho=11):
    """Observação abaixo da tabela: fonte menor, colada à tabela, largura total."""
    t = [x for x in s.shapes if x.has_table][0]
    obs = shape(s, sid)
    for par in obs.text_frame.paragraphs:
        for r in par.runs:
            r.font.size = Pt(tamanho)
    obs.left = Pt(32)
    obs.width = Pt(640)
    obs.top = t.top + sum(r.height for r in t.table.rows) + Pt(14)
    obs.height = Pt(40)


def ajustar_legenda_scweat(s):
    """Slide 13: legenda à direita com fonte menor e alinhada à tabela."""
    leg = shape(s, 516)
    set_texto(leg.text_frame, "Legenda:\nCom: alvos substituídos por marcadores (ex.: “ela” → “familia_fem”).\n"
                              "Sem: alvos originais.")
    for i, par in enumerate(leg.text_frame.paragraphs):
        for r in par.runs:
            r.font.size = Pt(11)
            r.font.bold = i == 0
        par.space_after = Pt(4)
    leg.left, leg.top, leg.width, leg.height = Pt(558), Pt(105), Pt(150), Pt(100)
    link = shape(s, 900)
    link.left, link.top, link.width = Pt(558), Pt(230), Pt(150)


def renumerar(prs):
    for n, s in enumerate(prs.slides, start=1):
        for sh in s.shapes:
            if (sh.has_text_frame and sh.text_frame.text.strip().isdigit()
                    and abs(sh.left - Pt(693)) < Pt(3) and abs(sh.top - Pt(376)) < Pt(3)):
                set_runs(sh.text_frame.paragraphs[0], [str(n)])


# ------------------------------------------------------------------ main
def main():
    prs = Presentation(str(ENTRADA))
    sl = list(prs.slides)  # referências pelos números do v4 (1-based)
    S = lambda n: sl[n - 1]

    # duplicações (antes de editar o conteúdo das origens)
    base_cmp = S(12)
    cmp_pmi = duplicar_slide(prs, base_cmp, S(13))
    cmp_sc = []
    ant = cmp_pmi
    for m, nome in MODELOS:
        ant = duplicar_slide(prs, base_cmp, ant)
        cmp_sc.append((ant, m, nome))
    pmi_ap = [S(46)]
    for _ in (3, 4):
        pmi_ap.append(duplicar_slide(prs, S(46), pmi_ap[-1]))
    melhorias = duplicar_slide(prs, S(16), S(16))
    sc_ap = [S(48)]
    for _ in (3, 4):
        sc_ap.append(duplicar_slide(prs, S(48), sc_ap[-1]))

    slide_desenho(S(9))
    slide_pmi_categoria(S(11), 1, "RQ1 · PMI NO CORPUS COMPLETO (E1: FORMAS)", "Formas",
                        "Fonte: PMI E1, corpus completo, mínimo 5 janelas (rodada de 10/12). Rosa: F; azul: M.")
    legenda_pmi(S(11), 488, "Formas")
    slide_pmi_generos(S(12))
    slide_comparativo_pmi(cmp_pmi)
    for s, m, nome in cmp_sc:
        slide_comparativo_scweat(s, m, nome)
    pend = slide_scweat_categoria(S(13), 1, "RQ1 · SC-WEAT POR CATEGORIA (E1: FORMAS)")
    notas(S(13), "Cada célula: d assinado / p de inversão de sinais (1.000 permutações). E1 (formas), corpus "
                 "completo, frequência mínima 5. P-valores nominais, sem ajuste por múltiplos testes; não são testes "
                 f"entre condições. Células pendentes: {pend} (situação em {AGORA}). Fonte: rodada de 10/12/2026.")
    slide_rq3(S(14))
    if not SC.empty and SC.groupby(["estrategia", "modelo", "substituicao_alvos"]).ngroups == 24:
        slide_conclusoes(S(15))
        slide_melhorias(melhorias)
    slide_concordancia(S(45))
    for e, s in zip((2, 3, 4), pmi_ap):
        rot = {2: "Lemas", 3: "Unidades", 4: "Famílias"}[e]
        slide_pmi_categoria(s, e, f"APÊNDICE: PMI ({NOME_E[e].upper()})", rot,
                            f"Fonte: PMI E{e}, corpus completo, mínimo 5 janelas (rodada de 10/12). "
                            f"{rot} = unidades incluídas. Rosa: F; azul: M.")
    slide_sensibilidade(S(47))
    for e, s in zip((2, 3, 4), sc_ap):
        p = slide_scweat_categoria(s, e, f"APÊNDICE: SC-WEAT POR CATEGORIA ({NOME_E[e].upper()})")
        notas(s, f"SC-WEAT {NOME_E[e]}, corpus completo, frequência mínima 5. d / p de inversão de sinais. "
                 f"Pendentes: {p} (situação em {AGORA}).")
    slide_pares(S(49), 1)
    notas(S(49), "Pares de atributos, E1 (formas). Com substituição W = 4 marcadores: p exato mínimo = 0,125.")

    for sl_obs in [S(12), cmp_pmi] + [x for x, _, _ in cmp_sc]:
        ajustar_obs(sl_obs)
    ajustar_legenda_scweat(S(13))
    renumerar(prs)
    try:
        prs.save(str(SAIDA))
        destino = SAIDA
    except PermissionError:
        destino = SAIDA.with_name(SAIDA.stem + f"_{datetime.now():%H%M}.pptx")
        prs.save(str(destino))
        print(f"[AVISO] {SAIDA.name} está aberto; salvo como {destino.name}")
    n_sc = 0 if SC.empty else SC.groupby(["estrategia", "modelo", "substituicao_alvos"]).ngroups
    print(f"OK: {destino} | SC-WEAT concluído: {n_sc} de 24 combinações | {AGORA}")


if __name__ == "__main__":
    sys.exit(main())
