# -*- coding: utf-8 -*-
"""Coleta, no MusicBrainz, o tipo/gênero dos intérpretes e o ano de lançamento das músicas.

Para cada artista do corpus limpo (111.910 músicas, 3.448 artistas):
  1. Busca o artista no MusicBrainz e aceita o resultado quando o nome (ou um alias)
     coincide com o do corpus após normalização, ou quando o escore da busca é 100.
  2. Pessoa: usa o gênero informado (masculino/feminino).
     Grupo: consulta os integrantes ("member of band") e o gênero de cada um.
  3. Lista todas as gravações do artista (100 por página) com a data do primeiro
     lançamento e associa cada música do corpus pelo título normalizado; o ano da música
     é o menor ano entre as gravações com o mesmo título (evita reedições e coletâneas).

Política de uso do MusicBrainz: no máximo 1 requisição por segundo e User-Agent identificado.
O progresso é salvo a cada artista (retomável): basta executar de novo.

Entrada: D:\\Downloads\\preprocessamento_unificado\\merged_df_pmi.csv
Saídas (pasta metadados_musicbrainz/):
  artistas_musicbrainz.jsonl   respostas brutas por artista (checkpoint)
  artistas_musicbrainz.csv     um registro por artista
  anos_musicas.csv             um registro por música do corpus com o ano encontrado
"""
import json
import re
import sys
import time
import unicodedata
from pathlib import Path
from urllib.error import HTTPError, URLError
from urllib.parse import quote
from urllib.request import Request, urlopen

import pandas as pd

PASTA = Path(__file__).resolve().parent
CORPUS = Path(r"D:\Downloads\preprocessamento_unificado\merged_df_pmi.csv")
SAIDA = PASTA / "metadados_musicbrainz"
SAIDA.mkdir(exist_ok=True)
CHECKPOINT = SAIDA / "artistas_musicbrainz.jsonl"
API = "https://musicbrainz.org/ws/2/"
UA = "vies-genero-letras-brasileiras/1.0 (pesquisa academica PPGC/UFRGS)"
INTERVALO = 1.1          # segundos entre requisições
MAX_PAGINAS = 20         # até 2.000 gravações por artista
_ultima = [0.0]


def norm(t):
    t = unicodedata.normalize("NFD", str(t).lower().replace("&", " e "))
    t = "".join(c for c in t if unicodedata.category(c) != "Mn")
    return re.sub(r"[^a-z0-9]+", " ", t).strip()


def norm_titulo(t):
    t = re.sub(r"\([^)]*\)|\[[^]]*\]", " ", str(t))          # (ao vivo), [remix]
    t = re.split(r"\s+-\s+", t)[0]                             # "Título - Ao Vivo"
    return norm(t)


def get(caminho, tentativas=8):
    for k in range(tentativas):
        espera = INTERVALO - (time.time() - _ultima[0])
        if espera > 0:
            time.sleep(espera)
        _ultima[0] = time.time()
        try:
            with urlopen(Request(API + caminho, headers={"User-Agent": UA, "Accept": "application/json"}), timeout=60) as r:
                return json.load(r)
        except HTTPError as e:
            if e.code == 404:
                return None
            time.sleep(min(60, 3 * 2 ** k))                     # 503 = limite de taxa
        except (URLError, TimeoutError, ConnectionError, json.JSONDecodeError):
            time.sleep(min(60, 3 * 2 ** k))
    return None


def buscar_artista(nome):
    """Tenta o nome como está e, em duplas, com "&" no lugar de " e "."""
    alvo = norm(nome)
    variantes = [nome] + ([re.sub(r"\s+e\s+", " & ", nome)] if re.search(r"\s+e\s+", nome) else [])
    melhor = None
    for v in variantes:
        for campo in ("artist", "alias"):
            consulta = quote(campo + ':"' + v + '"')
            d = get(f"artist/?query={consulta}&fmt=json&limit=5")
            for a in (d or {}).get("artists", []):
                nomes = [a.get("name", "")] + [x.get("name", "") for x in a.get("aliases", []) or []]
                if alvo in {norm(n) for n in nomes}:
                    return a
                if melhor is None and a.get("score", 0) >= 100:
                    melhor = a
    return melhor


def integrantes(mbid):
    d = get(f"artist/{mbid}?inc=artist-rels&fmt=json")
    if not d:
        return []
    membros = {}
    for r in d.get("relations", []):
        if r.get("type") == "member of band" and r.get("direction") == "backward":
            membros[r["artist"]["id"]] = r["artist"]["name"]
    saida = []
    for mid, nome in membros.items():
        m = get(f"artist/{mid}?fmt=json")
        saida.append({"nome": nome, "tipo": (m or {}).get("type"), "genero": (m or {}).get("gender")})
    return saida


def gravacoes(mbid):
    anos, offset, total = {}, 0, None
    for _ in range(MAX_PAGINAS):
        d = get(f"recording?artist={mbid}&fmt=json&limit=100&offset={offset}")
        if not d:
            break
        total = d.get("recording-count", 0)
        for r in d.get("recordings", []):
            data = r.get("first-release-date") or ""
            if re.match(r"^\d{4}", data):
                t = norm_titulo(r.get("title", ""))
                ano = int(data[:4])
                if t and 1900 <= ano <= 2026:
                    anos[t] = min(ano, anos.get(t, 9999))
        offset += 100
        if offset >= total:
            break
    return anos, total


def main():
    df = pd.read_csv(CORPUS, usecols=["Nome da Música", "Artista", "Gênero Musical"], dtype=str).fillna("")
    artistas = df["Artista"].value_counts().index.tolist()     # mais frequentes primeiro
    feitos = set()
    if CHECKPOINT.exists():
        for linha in CHECKPOINT.read_text(encoding="utf-8").splitlines():
            feitos.add(json.loads(linha)["artista_corpus"])
    print(f"{len(artistas)} artistas; {len(feitos)} já coletados.", flush=True)
    inicio = time.time()
    with CHECKPOINT.open("a", encoding="utf-8") as f:
        for i, nome in enumerate(artistas, 1):
            if nome in feitos or not nome.strip():
                continue
            a = buscar_artista(nome)
            reg = {"artista_corpus": nome, "encontrado": bool(a)}
            if a:
                reg.update({"mbid": a["id"], "nome_mb": a.get("name"), "tipo": a.get("type"),
                            "genero": a.get("gender"), "pais": a.get("country"), "score": a.get("score"),
                            "inicio": (a.get("life-span") or {}).get("begin")})
                if a.get("type") in ("Group", "Orchestra", "Choir"):
                    reg["integrantes"] = integrantes(a["id"])
                anos, total = gravacoes(a["id"])
                reg["gravacoes_total"] = total
                reg["anos_por_titulo"] = anos
            f.write(json.dumps(reg, ensure_ascii=False) + "\n")
            f.flush()
            if i % 25 == 0:
                h = (time.time() - inicio) / 3600
                print(f"{i}/{len(artistas)} artistas ({h:.2f} h)", flush=True)
    consolidar(df)


def consolidar(df=None):
    if df is None:
        df = pd.read_csv(CORPUS, usecols=["Nome da Música", "Artista", "Gênero Musical"], dtype=str).fillna("")
    regs = [json.loads(l) for l in CHECKPOINT.read_text(encoding="utf-8").splitlines()]
    linhas, anos = [], {}
    for r in regs:
        anos[r["artista_corpus"]] = r.get("anos_por_titulo", {})
        integ = r.get("integrantes") or []
        linhas.append({
            "artista_corpus": r["artista_corpus"], "encontrado": r["encontrado"], "mbid": r.get("mbid"),
            "nome_mb": r.get("nome_mb"), "tipo": r.get("tipo"), "genero": r.get("genero"), "pais": r.get("pais"),
            "score": r.get("score"), "inicio_carreira": r.get("inicio"),
            "n_integrantes": len(integ),
            "integrantes_masc": sum(1 for m in integ if (m.get("genero") or "").lower() == "male"),
            "integrantes_fem": sum(1 for m in integ if (m.get("genero") or "").lower() == "female"),
            "integrantes": "; ".join(f"{m['nome']} ({m.get('genero') or '?'})" for m in integ),
            "gravacoes_total": r.get("gravacoes_total"),
        })
    pd.DataFrame(linhas).to_csv(SAIDA / "artistas_musicbrainz.csv", index=False, encoding="utf-8-sig")
    df = df.copy()
    df["titulo_norm"] = df["Nome da Música"].map(norm_titulo)
    df["ano"] = [anos.get(a, {}).get(t) for a, t in zip(df["Artista"], df["titulo_norm"])]
    df[["Nome da Música", "Artista", "Gênero Musical", "ano"]].to_csv(
        SAIDA / "anos_musicas.csv", index=False, encoding="utf-8-sig")
    print(f"Artistas: {len(linhas)}; encontrados: {sum(l['encontrado'] for l in linhas)}; "
          f"músicas com ano: {df['ano'].notna().sum()} de {len(df)}", flush=True)


if __name__ == "__main__":
    if len(sys.argv) > 1 and sys.argv[1] == "--consolidar":
        consolidar()
    else:
        main()
