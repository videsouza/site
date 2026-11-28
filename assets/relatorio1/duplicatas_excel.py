#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Localiza POSSÍVEIS registros duplicados numa planilha Excel e grava o resultado
em um novo arquivo, em abas separadas. A planilha original NÃO é alterada.

Critérios principais
  1) SN idêntico
  2) DESC idêntica ou muito parecida (similaridade >= LIMIAR)

Colunas de reforço (COD_SETOR, DATA, BOX, COD, ...): quando coincidem entre dois
registros, aumentam a pontuação (SCORE); quando divergem, diminuem. Célula vazia
em um dos lados é ignorada (não conta a favor nem contra).

Uso
    py -m pip install pandas openpyxl rapidfuzz        (opcional, mais rápido: py -m pip install scipy)
    1) Edite o bloco CONFIGURAÇÃO abaixo (ARQUIVO, ABA, LIMIAR, SCORE_MIN, ...)
       e rode simplesmente:   py duplicatas_excel.py
    2) Ou sobrescreva na linha de comando, sem editar o código:
       py duplicatas_excel.py outra.xlsx --aba "Plan1" --limiar 92 --score-min 70

Sem o rapidfuzz o script ainda roda, mas só encontra DESC idêntica (não parecida).
"""
import argparse
import re
import sys
import time
import unicodedata
from collections import defaultdict
from pathlib import Path

import numpy as np
import pandas as pd

try:
    from rapidfuzz import fuzz, process
    TEM_RAPIDFUZZ = True
except ImportError:  # modo reduzido: só correspondência exata
    TEM_RAPIDFUZZ = False

# --------------------------------------------------------------------------
# CONFIGURAÇÃO (ajuste aqui; os mesmos itens podem ser sobrescritos na linha
# de comando, por exemplo:  py duplicatas_excel.py outra.xlsx --limiar 95)
# --------------------------------------------------------------------------
ARQUIVO = "base_unificada.xlsx"        # planilha a analisar (.xlsx, .xls ou .csv)
ABA = None                   # nome da aba; None = primeira aba
SAIDA = None                 # arquivo de saída; None = <nome>_duplicatas.xlsx ao lado da planilha

LIMIAR = 90                  # similaridade mínima da DESC (0-100) para ser "parecida"
SCORE_MIN = 60               # SCORE mínimo (0-100) para listar o par; suba (ex.: 70) para reduzir ruído
NUMEROS_PODEM_DIFERIR = False  # False = DESC parecida só vale se os números forem iguais
MAX_GRUPO = 100              # tamanho máximo de grupo comparado par a par
MAX_BLOCO = 4000             # tamanho máximo de bloco na comparação aproximada (afeta só desempenho)
SN_POR_SETOR = False         # True = o mesmo SN só vale dentro do mesmo COD_SETOR (use se a numeração se repete entre setores)
DESC_NAO_ANALISADOS = True   # False = a aba Nao_analisados não mostra o texto da DESC (privacidade)

# Só a CÓPIA EXATA chega a SCORE 100. Cópia exata = DESC idêntica (após normalizar)
# + todas as colunas de reforço comparáveis iguais (REFORCO 100%) + SN igual.
# Os demais pares ficam limitados a este valor (ex.: 99); None = sem limite.
SCORE_MAX_NAO_EXATA = 99
# SN automático (ex.: S/N009648): identificador que o sistema gera a cada cadastro (antes, o operador
# o digitava). O mesmo documento cadastrado duas vezes recebe números diferentes, então SN automático
# diferente entre dois registros NÃO impede a cópia exata.
# Expressão regular aplicada ao SN; None = todo SN diferente impede a cópia exata.
SN_AUTOMATICO = r"^S/?N"

# Reparo de caracteres perdidos na DESC (só para comparar; a planilha não é alterada).
# Sistemas antigos trocam letras acentuadas por "?": SOLICITAC?O (SOLICITAÇÃO),
# ORIENTAC?ES (ORIENTAÇÕES), N? (Nº). Sem reparo, o "?" viraria espaço e partiria a
# palavra ("solicitac o"), e a mesma descrição com e sem erro não ficaria idêntica.
# Cada item é (expressão regular, substituição), aplicado em texto já em minúsculas
# e sem acento, na ordem. Acrescente regras conforme os erros que aparecerem.
REPARAR_CODIFICACAO = True
REPAROS_CODIFICACAO = [
    (r"(?<=[a-z])\?es\b", "oes"),     # ORIENTAC?ES -> orientacoes (ÕES)
    (r"(?<=[a-z])\?o\b", "ao"),       # SOLICITAC?O -> solicitacao; N?O -> nao (ÃO)
    (r"\bn\?(?=\W|$)", "no"),         # N? -> no (Nº)
    (r"(?<=\d)\?", "o"),              # 1? -> 1o (1º)
]
# "?" que sobrar no meio de uma palavra (ex.: POL?CIA) é descartado: polcia ~ policia

COL_SN = "SN"
COL_DESC = "DESC"

# Colunas de reforço e seus multiplicadores de peso.
# O peso base de cada coluna é calculado automaticamente pela variedade de
# valores (em bits: log2 de quantos valores distintos ela tem). Assim, coincidir
# em BOX ou DATA vale muito mais do que coincidir em PERM (S/N), que bate por
# acaso. O multiplicador (1.0 = padrão) permite dar mais/menos importância
# a uma coluna; 0 desliga a coluna.
REFORCOS = {
    "COD_SETOR": 1.0, "COD": 1.0, "DATA": 1.0, "BOX": 1.0,
    "TIPO": 1.0, "DATA_PREV_ELIM": 1.0, "NUM_PLAN": 1.0,
    "DATA_ELIM": 1.0, "NUM_BOLETIM": 1.0,
    "STATUS": 1.0,
    "IMPORT": 0,   # 0 = fora da análise (nem pontua nem conta para a cópia exata)
    "PERM": 0,     # 0 = fora da análise (nem pontua nem conta para a cópia exata)
}

# Grupos muito grandes (ex.: a mesma DESC genérica em milhares de linhas) são
# subdivididos por estas colunas, na ordem; o que continuar grande demais não é
# comparado par a par e vai para a aba "Nao_analisados".
SUBDIVIDIR_POR = ["COD_SETOR", "DATA", "BOX"]

# Pontuação do par (0-100)
#   por DESC: 0,6 * similaridade + 40 * reforço
#   por SN  : 70 + 30 * reforço        (e +10 se SN e DESC coincidem)
#   limite  : só cópia exata chega a 100 (veja SCORE_MAX_NAO_EXATA)
NIVEL_ALTO, NIVEL_MEDIO = 85, 70
LIMITE_LINHAS_EXCEL = 1_048_575


def log(msg):
    print(f"[{time.strftime('%H:%M:%S')}] {msg}", flush=True)


# --------------------------------------------------------------------------
# Normalização
# --------------------------------------------------------------------------
_RE_NAO_ALNUM = re.compile(r"[^0-9a-z]+")


_REPAROS = [(re.compile(p), t) for p, t in REPAROS_CODIFICACAO]
_RE_INTERROGACAO_INTERNA = re.compile(r"(?<=[a-z])\?(?=[a-z])")


def normalizar_texto(s: str) -> str:
    """minúsculas, sem acento, reparo de "?" no lugar de letras, pontuação vira espaço, espaços colapsados."""
    s = unicodedata.normalize("NFKD", s.lower())
    s = "".join(c for c in s if not unicodedata.combining(c))
    if REPARAR_CODIFICACAO:
        s = s.replace("\ufffd", "?")                # caractere de substituição (U+FFFD) também conta
        for padrao, troca in _REPAROS:
            s = padrao.sub(troca, s)
        s = _RE_INTERROGACAO_INTERNA.sub("", s)       # "?" restante dentro de palavra some
    return _RE_NAO_ALNUM.sub(" ", s).strip()


def normalizar_valor(serie: pd.Series) -> pd.Series:
    """Padroniza valores de colunas de código/data para comparação exata."""
    s = serie.fillna("").astype(str).str.strip()
    s = s.str.replace(r"\.0+$", "", regex=True)
    s = s.str.replace(r"\s+00:00:00$", "", regex=True)
    s = s.str.replace(r"\s+", " ", regex=True).str.upper()
    return s


def codificar(serie_norm: pd.Series) -> np.ndarray:
    """Valores -> inteiros; vazio -> -1."""
    s = serie_norm.where(serie_norm != "", None)
    return pd.factorize(s)[0].astype(np.int64)


def achar_coluna(df: pd.DataFrame, nome: str):
    chave = lambda x: re.sub(r"[^a-z0-9_]", "", str(x).lower())
    for c in df.columns:
        if chave(c) == chave(nome):
            return c
    return None


# --------------------------------------------------------------------------
# Componentes conexos
# --------------------------------------------------------------------------
def componentes(n: int, a: np.ndarray, b: np.ndarray) -> np.ndarray:
    if n == 0:
        return np.zeros(0, dtype=np.int64)
    try:
        from scipy.sparse import coo_matrix
        from scipy.sparse.csgraph import connected_components
        g = coo_matrix((np.ones(len(a), dtype=np.int8), (a, b)), shape=(n, n))
        return connected_components(g, directed=False)[1].astype(np.int64)
    except ImportError:
        pai = list(range(n))

        def achar(x):
            while pai[x] != x:
                pai[x] = pai[pai[x]]
                x = pai[x]
            return x

        for x, y in zip(a.tolist(), b.tolist()):
            rx, ry = achar(x), achar(y)
            if rx != ry:
                pai[rx] = ry
        return np.array([achar(i) for i in range(n)], dtype=np.int64)


# --------------------------------------------------------------------------
# Comparação aproximada de descrições (únicas) com bloqueio
# --------------------------------------------------------------------------
def _blocos(textos, particoes, chave, max_bloco, k0=6, passo=6, kmax=36):
    """Agrupa textos por chave (prefixo/sufixo/tokens); refina blocos grandes.
    `particoes`: listas de ids que só podem ser comparados entre si."""
    finais, grandes = [], []
    pendentes = [(p, k0) for p in particoes]
    while pendentes:
        ids, k = pendentes.pop()
        grupos = defaultdict(list)
        for i in ids:
            grupos[chave(textos[i], k)].append(i)
        for lst in grupos.values():
            if len(lst) < 2:
                continue
            if len(lst) <= max_bloco:
                finais.append(lst)
            elif k < kmax:
                pendentes.append((lst, k + passo))
            else:
                grandes.append(lst)
    return finais, grandes


def _cdist_pares(textos_a, textos_b, limiar):
    return process.cdist(textos_a, textos_b, scorer=fuzz.ratio,
                         score_cutoff=limiar, dtype=np.uint8, workers=-1)


_RE_NUM = re.compile(r"\d+")


def arestas_fuzzy(textos, limiar, numeros_iguais=True):
    """Pares (a, b, score) de descrições únicas com similaridade >= limiar.
    Com numeros_iguais=True, só compara descrições com os MESMOS números
    (evita juntar 'Processo 123/2010' com 'Processo 124/2010')."""
    n = len(textos)
    if numeros_iguais:
        por_assinatura = defaultdict(list)
        for i, t in enumerate(textos):
            por_assinatura[" ".join(_RE_NUM.findall(t))].append(i)
        particoes = [p for p in por_assinatura.values() if len(p) > 1]
    else:
        particoes = [list(range(n))]
    chaves = (
        ("prefixo", lambda t, k: t[:k]),
        ("sufixo", lambda t, k: t[-k:]),
        ("palavras ordenadas", lambda t, k: " ".join(sorted(t.split()))[:k]),
    )
    A, B, S = [], [], []
    for nome, chave in chaves:
        blocos, grandes = _blocos(textos, particoes, chave, MAX_BLOCO)
        log(f"   passada '{nome}': {len(blocos):,} blocos"
            + (f", {len(grandes)} grandes (janela deslizante)" if grandes else ""))
        for lst in blocos:
            ids = np.asarray(lst)
            sc = _cdist_pares([textos[i] for i in lst], [textos[i] for i in lst], limiar)
            r, c = np.nonzero(np.triu(sc, 1))
            if len(r):
                A.append(ids[r]); B.append(ids[c]); S.append(sc[r, c])
        for lst in grandes:  # bloco que não coube: vizinhança ordenada
            lst = sorted(lst, key=lambda i: textos[i])
            ids = np.asarray(lst)
            ts = [textos[i] for i in lst]
            CH, JAN = 1000, 150
            for ini in range(0, len(ts), CH):
                sub = ts[ini: ini + CH + JAN]
                sc = _cdist_pares(sub[:CH], sub, limiar)
                r, c = np.nonzero(np.triu(sc, 1))
                if len(r):
                    A.append(ids[ini + r]); B.append(ids[ini + c]); S.append(sc[r, c])
    if not A:
        z = np.zeros(0, dtype=np.int64)
        return z, z, np.zeros(0, dtype=np.uint8)
    A, B, S = np.concatenate(A), np.concatenate(B), np.concatenate(S)
    a, b = np.minimum(A, B), np.maximum(A, B)
    chave = a.astype(np.int64) * n + b
    _, idx = np.unique(chave, return_index=True)
    return a[idx], b[idx], S[idx]


# --------------------------------------------------------------------------
# Geração de pares dentro de grupos (com subdivisão de grupos enormes)
# --------------------------------------------------------------------------
def pares_dos_grupos(grupo: np.ndarray, cods: dict, max_grupo: int):
    """
    grupo: array (um valor por registro; -1 = sem grupo).
    Retorna (I, J, nao_analisados) com I<J; nao_analisados = posições de
    registros em grupos que continuaram maiores que max_grupo.
    """
    n = len(grupo)
    pos = np.nonzero(grupo >= 0)[0]
    df = pd.DataFrame({"pos": pos, "g": grupo[pos]})
    df["t"] = df.groupby("g")["pos"].transform("size")
    df = df[df.t > 1].copy()

    for col in SUBDIVIDIR_POR:
        if col not in cods or not (df.t > max_grupo).any():
            continue
        grande = (df.t > max_grupo).to_numpy()
        sub = cods[col][df.pos.to_numpy()] + 1
        M = int(sub.max()) + 2
        chave = df.g.to_numpy().astype(np.int64) * M + np.where(grande, sub, 0)
        df["g"] = pd.factorize(chave)[0]
        df["t"] = df.groupby("g")["pos"].transform("size")
        df = df[df.t > 1].copy()

    nao = df.loc[df.t > max_grupo, "pos"].to_numpy()
    df = df[df.t <= max_grupo].sort_values(["g", "pos"])
    tam = df.t.to_numpy()
    p = df.pos.to_numpy()
    I, J = [], []
    for s in np.unique(tam):
        mat = p[tam == s].reshape(-1, s)
        a, b = np.triu_indices(s, 1)
        I.append(mat[:, a].ravel()); J.append(mat[:, b].ravel())
    if not I:
        z = np.zeros(0, dtype=np.int64)
        return z, z, nao
    return np.concatenate(I), np.concatenate(J), nao


# --------------------------------------------------------------------------
# Programa principal
# --------------------------------------------------------------------------
def ler_planilha(caminho: Path, aba):
    log(f"Lendo {caminho.name} (pode levar alguns minutos em bases grandes)...")
    if caminho.suffix.lower() == ".csv":
        df = pd.read_csv(caminho, dtype=str, sep=None, engine="python")
    else:
        df = pd.read_excel(caminho, sheet_name=aba if aba is not None else 0, dtype=str)
    df.columns = [str(c).strip() for c in df.columns]
    return df.reset_index(drop=True)


def main():
    ap = argparse.ArgumentParser(description="Localiza possíveis registros duplicados em Excel.")
    ap.add_argument("arquivo", nargs="?", default=ARQUIVO, help=f"planilha .xlsx/.xls/.csv (padrão do código: {ARQUIVO})")
    ap.add_argument("--aba", default=ABA, help="nome da aba (padrão do código: %(default)s)")
    ap.add_argument("--limiar", type=float, default=LIMIAR, help="similaridade mínima da DESC, 0-100 (padrão do código: %(default)s)")
    ap.add_argument("--score-min", type=float, default=SCORE_MIN, help="SCORE mínimo para listar o par (padrão do código: %(default)s)")
    ap.add_argument("--numeros-podem-diferir", action=argparse.BooleanOptionalAction, default=NUMEROS_PODEM_DIFERIR,
                    help="aceita DESC parecidas mesmo com números diferentes (mais falsos positivos); "
                         "use --no-numeros-podem-diferir para desligar (padrão do código: %(default)s)")
    ap.add_argument("--sn-por-setor", action=argparse.BooleanOptionalAction, default=SN_POR_SETOR,
                    help="o mesmo SN só vale dentro do mesmo COD_SETOR (padrão do código: %(default)s)")
    ap.add_argument("--max-grupo", type=int, default=MAX_GRUPO, help="tamanho máx. de grupo comparado par a par (padrão do código: %(default)s)")
    ap.add_argument("--saida", default=SAIDA, help="arquivo de saída (padrão: <nome>_duplicatas.xlsx)")
    args = ap.parse_args()

    t0 = time.time()
    caminho = Path(args.arquivo)
    if not caminho.exists():
        sys.exit(f"Arquivo não encontrado: {caminho}\nAjuste ARQUIVO no início do script ou passe o caminho na linha de comando.")
    df = ler_planilha(caminho, args.aba)
    n = len(df)
    log(f"{n:,} registros, {len(df.columns)} colunas")

    c_sn, c_desc = achar_coluna(df, COL_SN), achar_coluna(df, COL_DESC)
    if c_sn is None or c_desc is None:
        sys.exit(f"Não achei as colunas {COL_SN}/{COL_DESC}. Colunas encontradas: {list(df.columns)}")

    # ---- códigos numéricos das colunas ----
    sn_norm = normalizar_valor(df[c_sn])
    if args.sn_por_setor:   # o mesmo SN em setores diferentes deixa de ser "SN idêntico"
        c_setor = achar_coluna(df, "COD_SETOR")
        if c_setor is None:
            log("   aviso: coluna COD_SETOR não encontrada; SN_POR_SETOR ignorado")
        else:
            sn_norm = sn_norm.where(sn_norm == "", sn_norm + "|" + normalizar_valor(df[c_setor]))
            log("SN por setor: o SN só coincide dentro do mesmo COD_SETOR")
    sn_code = codificar(sn_norm)
    if SN_AUTOMATICO:   # SN do tipo "S/N009648": gerado pelo sistema a cada cadastro
        sn_auto = (df[c_sn].fillna("").astype(str).str.strip().str.upper()
                   .str.match(SN_AUTOMATICO).to_numpy())
    else:
        sn_auto = np.zeros(n, dtype=bool)
    reforcos, cods = {}, {}
    for nome, peso in REFORCOS.items():
        c = achar_coluna(df, nome)
        if c is None:
            log(f"   aviso: coluna de reforço '{nome}' não encontrada; ignorada")
            continue
        cods[nome] = codificar(normalizar_valor(df[c]))
        distintos = int(cods[nome].max()) + 1 if (cods[nome] >= 0).any() else 0
        reforcos[nome] = peso * np.log2(max(distintos, 1))   # peso = multiplicador x bits
    reforcos = {k: v for k, v in reforcos.items() if v > 0}
    log("Reforços (peso automático): " + ", ".join(f"{k}={v:.1f}" for k, v in reforcos.items()))

    # ---- descrições normalizadas ----
    log("Normalizando descrições...")
    desc_norm = [normalizar_texto(x) if isinstance(x, str) else "" for x in df[c_desc].tolist()]
    desc_id, uniq = pd.factorize(pd.Series(desc_norm).where(lambda s: s != "", None))
    desc_id = desc_id.astype(np.int64)
    uniq = list(uniq)
    log(f"{len(uniq):,} descrições distintas")

    # ---- famílias de descrição (idênticas ou parecidas) ----
    if TEM_RAPIDFUZZ and uniq:
        log(f"Comparando descrições parecidas (limiar {args.limiar:.0f}%)...")
        ea, eb, es = arestas_fuzzy(uniq, args.limiar, not args.numeros_podem_diferir)
        log(f"   {len(ea):,} pares de descrições parecidas")
        fam_u = componentes(len(uniq), ea, eb)
    else:
        if not TEM_RAPIDFUZZ:
            log("AVISO: rapidfuzz não instalado -> só DESC idêntica. (py -m pip install rapidfuzz)")
        ea = eb = np.zeros(0, dtype=np.int64); es = np.zeros(0, dtype=np.uint8)
        fam_u = np.arange(len(uniq))
    fam_rec = np.where(desc_id >= 0, fam_u[np.maximum(desc_id, 0)] if len(uniq) else -1, -1)

    # ---- pares candidatos ----
    log("Gerando pares candidatos (SN e DESC)...")
    I1, J1, nao_sn = pares_dos_grupos(sn_code, cods, args.max_grupo)
    I2, J2, nao_desc = pares_dos_grupos(fam_rec, cods, args.max_grupo)
    I, J = np.concatenate([I1, I2]), np.concatenate([J1, J2])
    chave = I.astype(np.int64) * n + J
    _, idx = np.unique(chave, return_index=True)
    I, J = I[idx], J[idx]
    diferentes = I != J          # salvaguarda: nunca comparar um registro com ele mesmo
    I, J = I[diferentes], J[diferentes]
    log(f"   {len(I):,} pares a pontuar")

    # ---- similaridade da DESC por par ----
    di, dj = desc_id[I], desc_id[J]
    sim = np.zeros(len(I), dtype=np.float32)
    sim[(di >= 0) & (di == dj)] = 100
    resto = np.nonzero((di >= 0) & (dj >= 0) & (di != dj))[0]
    if len(resto):
        a, b = np.minimum(di[resto], dj[resto]), np.maximum(di[resto], dj[resto])
        k = a * len(uniq) + b
        if len(ea):
            ek = ea.astype(np.int64) * len(uniq) + eb
            o = np.argsort(ek)
            ek, esc = ek[o], es[o]
            p = np.searchsorted(ek, k)
            p = np.minimum(p, len(ek) - 1)
            achou = ek[p] == k
            sim[resto[achou]] = esc[p[achou]]
            resto, a, b, k = resto[~achou], a[~achou], b[~achou], k[~achou]
        if len(resto) and TEM_RAPIDFUZZ:  # pares ligados só por "corrente"
            pares_u, inv = np.unique(k, return_inverse=True)
            ua, ub = pares_u // len(uniq), pares_u % len(uniq)
            sc = np.array([fuzz.ratio(uniq[x], uniq[y]) for x, y in zip(ua.tolist(), ub.tolist())],
                          dtype=np.float32)
            sim[resto] = sc[inv]
    ident = (di >= 0) & (di == dj)   # mesma descrição normalizada
    # o cdist (uint8) arredonda: 99,67 vira 100. Quem não é idêntico mas veio 100 é recalculado.
    quase = np.nonzero(~ident & (sim >= 100))[0]
    if len(quase) and TEM_RAPIDFUZZ:
        for q in quase.tolist():
            sim[q] = fuzz.ratio(uniq[di[q]], uniq[dj[q]])
    desc_ok = sim >= args.limiar

    # ---- reforço e pontuação ----
    num = np.zeros(len(I)); den = np.zeros(len(I))
    for nome, peso in reforcos.items():
        ci, cj = cods[nome][I], cods[nome][J]
        comp = (ci >= 0) & (cj >= 0)
        den += peso * comp
        num += peso * (comp & (ci == cj))
    reforco = np.divide(num, den, out=np.zeros_like(num), where=den > 0)
    sn_eq = (sn_code[I] >= 0) & (sn_code[I] == sn_code[J])
    s_desc = np.where(desc_ok, 0.6 * sim + 40 * reforco, 0)
    s_sn = np.where(sn_eq, 70 + 30 * reforco, 0)
    score = np.minimum(np.maximum(s_desc, s_sn) + np.where(desc_ok & sn_eq, 10, 0), 100)

    # cópia exata: DESC idêntica + todas as colunas comparáveis iguais + SN igual
    # (ou vazio, ou ambos automáticos). Só ela chega a 100.
    ref_total = (den > 0) & np.isclose(num, den)
    sn_ok = sn_eq | (sn_code[I] < 0) | (sn_code[J] < 0) | (sn_auto[I] & sn_auto[J])
    exata = ident & ref_total & sn_ok
    if SCORE_MAX_NAO_EXATA is not None:
        score = np.where(exata, 100.0, np.minimum(score, float(SCORE_MAX_NAO_EXATA)))

    manter = (sn_eq | desc_ok) & (score >= args.score_min)
    I, J, sim, reforco, score = I[manter], J[manter], sim[manter], reforco[manter], score[manter]
    sn_eq, desc_ok, ident = sn_eq[manter], desc_ok[manter], ident[manter]
    log(f"{len(I):,} pares de possíveis duplicatas (SCORE >= {args.score_min:.0f})")

    # ---- grupos e tabela de detalhe ----
    if len(I) == 0:
        log("Nenhuma possível duplicata encontrada com esses parâmetros.")
        detalhe = pd.DataFrame()
    else:
        comp = componentes(n, I, J)
        pares = pd.DataFrame({
            "pos": np.concatenate([I, J]), "par": np.concatenate([J, I]),
            "score": np.concatenate([score, score]), "sim": np.concatenate([sim, sim]),
            "reforco": np.concatenate([reforco, reforco]),
            "f_sn": np.concatenate([sn_eq, sn_eq]),
            "f_ex": np.concatenate([desc_ok & ident] * 2),
            "f_ap": np.concatenate([desc_ok & ~ident] * 2),
        })
        flags = pares.groupby("pos")[["f_sn", "f_ex", "f_ap"]].max()
        melhor = (pares.sort_values(["score", "sim"], ascending=False)
                       .drop_duplicates("pos").set_index("pos"))
        pos = melhor.index.to_numpy()
        det = df.iloc[pos].copy()
        for c in det.columns:   # datas lidas como texto: tira o "00:00:00"
            det[c] = det[c].str.replace(r"\s00:00:00$", "", regex=True)
        det.insert(0, "LINHA_EXCEL", pos + 2)
        g = comp[pos]
        det["_g"] = g
        det["QTD_NO_GRUPO"] = pd.Series(g).map(pd.Series(g).value_counts()).to_numpy()
        det["SCORE"] = melhor["score"].round(1).to_numpy()
        nivel = lambda s: np.where(s >= NIVEL_ALTO, "Alto", np.where(s >= NIVEL_MEDIO, "Médio", "Baixo"))
        det["NIVEL"] = nivel(det.SCORE)
        det["NIVEL_GRUPO"] = nivel(det.groupby("_g")["SCORE"].transform("max"))

        def motivo(r):
            m = []
            if r.f_sn: m.append("SN idêntico")
            if r.f_ex: m.append("DESC idêntica")
            if r.f_ap: m.append("DESC parecida")
            return " + ".join(m)

        fl = flags.loc[pos]
        det["MOTIVO"] = [motivo(r) for r in fl.itertuples()]
        det["SIM_DESC_%"] = melhor["sim"].astype(float).round(1).to_numpy()
        det["REFORCO_%"] = (melhor["reforco"] * 100).round(0).to_numpy()
        det["LINHA_PAR_MAIS_PROXIMO"] = melhor["par"].to_numpy() + 2
        # numeração dos grupos: do mais provável para o menos provável
        ordem = det.groupby("_g")["SCORE"].max().sort_values(ascending=False, kind="stable")
        num_g = {g_: f"G{k:05d}" for k, g_ in enumerate(ordem.index, 1)}
        det.insert(1, "ID_GRUPO", det["_g"].map(num_g))
        det["_ord"] = det["_g"].map({g_: k for k, g_ in enumerate(ordem.index)})
        det = det.sort_values(["_ord", "LINHA_EXCEL"]).drop(columns=["_g", "_ord"])
        # colunas de análise logo após ID_GRUPO
        analise = ["QTD_NO_GRUPO", "NIVEL_GRUPO", "SCORE", "NIVEL", "MOTIVO", "SIM_DESC_%", "REFORCO_%",
                   "LINHA_PAR_MAIS_PROXIMO"]
        det = det[["LINHA_EXCEL", "ID_GRUPO"] + analise + [c for c in df.columns]]
        detalhe = det.reset_index(drop=True)

    # ---- registros em grupos grandes demais ----
    nao_rows = []
    for tipo, posi, col in (("SN repetido", nao_sn, c_sn), ("DESC repetida", nao_desc, c_desc)):
        if len(posi) == 0:
            continue
        valores = df.iloc[posi][col].fillna("").astype(str)
        ch = sn_code[posi] if tipo.startswith("SN") else fam_rec[posi]
        for g_, sub in pd.DataFrame({"pos": posi, "v": valores.to_numpy(), "g": ch}).groupby("g"):
            exemplo = sub.v.iloc[0][:120] if (tipo.startswith("SN") or DESC_NAO_ANALISADOS) else "(oculto)"
            nao_rows.append({"CRITERIO": tipo, "VALOR_EXEMPLO": exemplo,
                             "QTD_REGISTROS": len(sub),
                             "PRIMEIRAS_LINHAS_EXCEL": ", ".join(str(x + 2) for x in sub.pos.iloc[:8])})
    nao_df = pd.DataFrame(nao_rows)

    gravar(df, detalhe, nao_df, args, caminho, n, time.time() - t0)


# --------------------------------------------------------------------------
# Saída
# --------------------------------------------------------------------------
def gravar(df, detalhe, nao_df, args, caminho, n, segundos):
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    saida = Path(args.saida) if args.saida else caminho.with_name(caminho.stem + "_duplicatas.xlsx")
    log(f"Gravando {saida.name}...")
    azul = PatternFill("solid", fgColor="1F3864")
    branco = Font(bold=True, color="FFFFFF")

    with pd.ExcelWriter(saida, engine="openpyxl") as w:
        wb = w.book
        # ---------- abas de detalhe ----------
        nomes_det = []
        if len(detalhe):
            # divide por grupos se passar do limite de linhas do Excel
            partes, atual, cont = [], [], 0
            for _, bloco in detalhe.groupby("ID_GRUPO", sort=False):
                if cont + len(bloco) > LIMITE_LINHAS_EXCEL and atual:
                    partes.append(pd.concat(atual)); atual, cont = [], 0
                atual.append(bloco); cont += len(bloco)
            partes.append(pd.concat(atual))
            for k, parte in enumerate(partes, 1):
                nome = "Possiveis_Duplicatas" + ("" if k == 1 else f"_{k}")
                nomes_det.append(nome)
                parte.to_excel(w, sheet_name=nome, index=False)
                ws = w.sheets[nome]
                ncol, nlin = parte.shape[1], len(parte) + 1
                for c in ws[1]:
                    c.fill, c.font = azul, branco
                    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                ws.freeze_panes = "C2"
                ws.auto_filter.ref = f"A1:{get_column_letter(ncol)}{nlin}"
                for i, col in enumerate(parte.columns, 1):
                    larg = 14
                    if col == "MOTIVO": larg = 30
                    if col.upper().startswith("DESC") and col != "DESC_SETOR" and "%" not in col: larg = 60
                    if col == "DESC_SETOR": larg = 28
                    ws.column_dimensions[get_column_letter(i)].width = larg
                rng = f"A2:{get_column_letter(ncol)}{nlin}"
                colN = get_column_letter(list(parte.columns).index("NIVEL") + 1)
                for i, col in enumerate(parte.columns[:10], 1):   # colunas de análise
                    for (cel,) in ws.iter_rows(min_row=2, max_row=nlin, min_col=i, max_col=i):
                        cel.alignment = Alignment(horizontal="center")
                for txt, cor in (("Alto", "F8CBAD"), ("Médio", "FFE699"), ("Baixo", "E2EFDA")):
                    ws.conditional_formatting.add(
                        rng, FormulaRule(formula=[f'${colN}2="{txt}"'], fill=PatternFill("solid", bgColor=cor)))
                ws.conditional_formatting.add(
                    rng, FormulaRule(formula=["$B2<>$B1"], border=Border(top=Side(style="medium"))))

        # ---------- aba de não analisados ----------
        if len(nao_df):
            nao_df.sort_values("QTD_REGISTROS", ascending=False).to_excel(w, sheet_name="Nao_analisados", index=False)
            ws = w.sheets["Nao_analisados"]
            for c in ws[1]:
                c.fill, c.font = azul, branco
            for letra, larg in zip("ABCD", (16, 60, 16, 50)):
                ws.column_dimensions[letra].width = larg

        # ---------- aba de resumo (primeira) ----------
        ws = wb.create_sheet("Resumo", 0)
        ws.sheet_view.showGridLines = False
        n_grupos = detalhe["ID_GRUPO"].nunique() if len(detalhe) else 0
        n_reg = len(detalhe)
        n_alto = int((detalhe["NIVEL_GRUPO"] == "Alto").sum()) if len(detalhe) else 0
        ws["A1"] = "Possíveis registros duplicados"
        ws["A1"].font = Font(size=16, bold=True, color="1F3864")
        ws["A2"] = (f"Arquivo: {caminho.name}   |   limiar DESC: {args.limiar:.0f}%   |   "
                    f"score mínimo: {args.score_min:.0f}   |   tempo: {segundos/60:.1f} min")
        ws["A2"].font = Font(italic=True, color="595959")

        cartoes = [("Registros analisados", n), ("Grupos suspeitos", n_grupos),
                   ("Registros envolvidos", n_reg), ("Nível Alto (registros)", n_alto)]
        for k, (rot, val) in enumerate(cartoes):
            col = 1 + 2 * k
            L1, L2 = get_column_letter(col), get_column_letter(col + 1)
            ws.merge_cells(f"{L1}4:{L2}4"); ws.merge_cells(f"{L1}5:{L2}5")
            ws[f"{L1}4"], ws[f"{L1}5"] = rot, val
            ws[f"{L1}4"].font = Font(size=9, color="FFFFFF")
            ws[f"{L1}5"].font = Font(size=20, bold=True, color="FFFFFF")
            ws[f"{L1}5"].number_format = "#,##0"
            for lin in (4, 5):
                for cc in (L1, L2):
                    ws[f"{cc}{lin}"].fill = PatternFill("solid", fgColor="C00000" if k == 3 else "1F3864")
                ws[f"{L1}{lin}"].alignment = Alignment(horizontal="center", vertical="center")
            ws.row_dimensions[5].height = 34

        lin = 8
        ws.cell(lin, 1, "Detalhamento por nível do grupo (maior SCORE do grupo)").font = Font(bold=True, size=12)
        lin += 1
        for j, h in enumerate(("Nível", "Grupos", "Registros", "% dos registros analisados"), 1):
            c = ws.cell(lin, j, h); c.fill, c.font = azul, branco
        ini = lin + 1
        for nivel in ("Alto", "Médio", "Baixo"):
            lin += 1
            if len(detalhe):
                sub = detalhe[detalhe["NIVEL_GRUPO"] == nivel]
                gr, rg = sub["ID_GRUPO"].nunique(), len(sub)
            else:
                gr = rg = 0
            ws.cell(lin, 1, nivel); ws.cell(lin, 2, gr); ws.cell(lin, 3, rg)
            ws.cell(lin, 4, f"=C{lin}/{n}").number_format = "0.00%"
        lin += 1
        ws.cell(lin, 1, "TOTAL")
        ws.cell(lin, 2, f"=SUM(B{ini}:B{lin-1})"); ws.cell(lin, 3, f"=SUM(C{ini}:C{lin-1})")
        ws.cell(lin, 4, f"=C{lin}/{n}").number_format = "0.00%"
        for j in range(1, 5):
            ws.cell(lin, j).font = Font(bold=True)
            ws.cell(lin, j).border = Border(top=Side(style="thin"))
        for r in range(ini, lin + 1):
            for cc in (2, 3):
                ws.cell(r, cc).number_format = "#,##0"
        ws.conditional_formatting.add(f"A{ini}:D{ini}", FormulaRule(formula=["TRUE"], fill=PatternFill("solid", bgColor="F8CBAD")))

        lin += 2
        ws.cell(lin, 1, "Registros por motivo (um registro pode ter mais de um)").font = Font(bold=True, size=12)
        lin += 1
        for j, h in enumerate(("Motivo", "Registros"), 1):
            c = ws.cell(lin, j, h); c.fill, c.font = azul, branco
        for rot in ("SN idêntico", "DESC idêntica", "DESC parecida"):
            lin += 1
            ws.cell(lin, 1, rot)
            ws.cell(lin, 2, int(detalhe["MOTIVO"].str.contains(rot).sum()) if len(detalhe) else 0).number_format = "#,##0"

        lin += 2
        if len(nao_df):
            ws.cell(lin, 1, f"Atenção: {int(nao_df.QTD_REGISTROS.sum()):,} registros estão em {len(nao_df)} grupo(s) "
                            f"grande(s) demais (SN ou DESC muito repetidos) e não foram comparados par a par. "
                            f"Veja a aba 'Nao_analisados'.").font = Font(bold=True, color="C00000")
            lin += 2
        notas = [
            "Como ler: SCORE (0-100) combina a similaridade da DESC, o SN e a coincidência das colunas de reforço. "
            "É um índice heurístico para priorizar a revisão, não a probabilidade de o par ser duplicado.",
            f"Alto >= {NIVEL_ALTO} | Médio >= {NIVEL_MEDIO} | Baixo < {NIVEL_MEDIO}. Registros do mesmo ID_GRUPO são suspeitos entre si.",
            "SCORE/NIVEL (e as cores) = melhor par do registro; NIVEL_GRUPO = melhor par de todo o grupo (usado neste resumo).",
            ("DESC parecida só vale se os números da descrição forem iguais (ex.: 'nº 123/2010' não casa com 'nº 124/2010')."
             if not args.numeros_podem_diferir else
             "DESC parecida vale mesmo com números diferentes (--numeros-podem-diferir): mais falsos positivos."),
            "LINHA_EXCEL e LINHA_PAR_MAIS_PROXIMO apontam a linha na planilha original (com cabeçalho na linha 1).",
            "Nada foi apagado nem alterado na planilha original: confira cada grupo antes de eliminar qualquer registro.",
        ]
        if args.sn_por_setor:
            notas.insert(3, "SN idêntico vale só dentro do mesmo COD_SETOR (SN_POR_SETOR ligado).")
        for t in notas:
            ws.cell(lin, 1, t).font = Font(color="595959"); lin += 1
        for letra, larg in zip("ABCDEFGH", (34, 14, 14, 26, 14, 14, 14, 14)):
            ws.column_dimensions[letra].width = larg

    log(f"Pronto: {saida}  ({n_reg:,} registros em {n_grupos:,} grupos)")


if __name__ == "__main__":
    main()
