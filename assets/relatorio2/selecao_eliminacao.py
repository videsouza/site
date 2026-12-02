# -*- coding: utf-8 -*-
"""
SELEÇÃO ÓTIMA DE BOXES PARA A PLANILHA OFICIAL DE ELIMINAÇÃO  (arquivo único, versão 1.1)
==============================================================================
Entrada (exatamente como saem do sistema):  AP.xls, TOTAL.xls e Temporalidade.xlsx
Saída: UM arquivo Excel com 3 abas
    1-Resumo            resultado, parâmetros, boxes que ficaram de fora, legenda de cores e auditoria
    2-Boxes elegíveis   todos os registros (documentos) dos boxes escolhidos, já distribuídos em
                        folhas/linhas da planilha oficial; cada registro indica se o box é 100% correto
                        ou se possui algum erro (as células com problema são coloridas)
    3-Boxes mistos      boxes mistos (AP < TOTAL) que não entraram na planilha

Como funciona
  1. Higieniza os registros: data do documento, prazo (data + N anos + 1 dia, N vindo da Temporalidade
     pelo CÓDIGO), guarda permanente pelo CÓDIGO, prazo do sistema x recalculado, código/tipo sem prazo.
  2. Define os boxes candidatos: todo box 100% correto + os boxes com erro dos tipos marcados como SIM.
     Boxes mistos só entram se INCLUIR_MISTOS = True.
  3. Escolhe, entre os candidatos, o MAIOR número de boxes completos que cabe em MAX_FOLHAS folhas de
     MAX_LINHAS_POR_FOLHA linhas (modelo de programação inteira resolvido com CP-SAT; em caso de empate,
     o conjunto com mais registros).  Uma linha = (grupo, setor); cada folha só tem um grupo; um grupo é o
     CÓDIGO (para códigos que a Temporalidade divide em tipos, cada tipo é um grupo).
  4. Grava o Excel e faz uma auditoria independente (recontagem a partir dos registros e leitura do arquivo).

Requisitos:  python -m pip install pandas openpyxl xlrd ortools
Uso:         ajuste a CONFIGURAÇÃO abaixo e execute:  python selecao_eliminacao.py
"""

# =====================================================================================
# CONFIGURAÇÃO  (edite apenas esta seção)
# =====================================================================================
ARQUIVO_AP            = r"AP.xls"
ARQUIVO_TOTAL         = r"TOTAL.xls"
ARQUIVO_TEMPORALIDADE = r"Temporalidade.xlsx"
ARQUIVO_SAIDA         = r"Planilha_eliminacao.xlsx"

# --- limites da planilha oficial -----------------------------------------------------
MAX_FOLHAS            = 30     # nº máximo de folhas
MAX_LINHAS_POR_FOLHA  = 12     # nº máximo de linhas por folha

# --- o que pode entrar na planilha ------------------------------------------------------
# Boxes 100% corretos sempre entram na disputa. Cada opção abaixo libera boxes que tenham ao menos
# um documento com aquele tipo de problema (o registro fica colorido na planilha).
INCLUIR_COM_ERRO_DATA          = True    # data do documento inválida
INCLUIR_COM_GUARDA_PERMANENTE  = True    # código de guarda permanente
INCLUIR_COM_OUTROS_ERROS       = True    # prazo do sistema errado, prazo ainda não vencido, código ausente /
                                         # com observação / tipo sem correspondência na Temporalidade
INCLUIR_MISTOS                 = False   # boxes com documentos não aptos (AP < TOTAL)

# --- solver ---------------------------------------------------------------------------
TEMPO_POR_FASE_S      = 300    # limite de tempo do solver em cada uma das 2 fases (segundos)
THREADS               = 8      # processos de busca (use o nº de núcleos do computador)
SEMENTE               = 0

# --- regras de dados (normalmente não precisam mudar) -------------------------------------
DATA_REFERENCIA       = None   # None = "impresso em" da AP; ou "dd/mm/aaaa"
ANO_MINIMO_DOCUMENTO  = 1900   # data anterior a este ano, ilegível ou posterior à referência = inválida
COMPARACAO_PRAZO      = "ano"  # "ano": erro se o ANO do prazo do sistema difere do recalculado; ou "data"
PERMANENTE_S_BLOQUEIA = False  # True: "Permanente: S" com código não permanente conta como "outros erros"
TEXTO_DIARIO_CLASSE   = "DIARIO DE CLASSE"   # diários de classe: sem temporalidade calculada
CODIGOS_COM_TIPO      = None   # None = automático (códigos que a Temporalidade divide em tipos)
MAPA_TIPOS = {         # tipo da AP -> tipo da Temporalidade (início do nome, sem acento/maiúscula)
    "2.0.10.00.01": {
        "MEMORANDO": "Memorando", "CIRCULAR": "Circular", "COMUNICADO": "Comunicado",
        "CONVITES": "Comunicado", "CONVOCATORIAS": "Comunicado", "TELEGRAMA": "Telegrama",
        "FOLHA DE EXPEDIENTE": "Folha", "EXPEDIENTE": "Folha",
    },
}
# =====================================================================================
# FIM DA CONFIGURAÇÃO
# =====================================================================================

import hashlib
import math
import platform
import re
import sys
import time
import unicodedata
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

BASE = Path(__file__).resolve().parent if "__file__" in globals() else Path.cwd()


def caminho(p):
    p = Path(p)
    return p if p.is_absolute() else BASE / p


def log(*a):
    print(time.strftime("%H:%M:%S"), *a, flush=True)


def sha256_arquivo(p):
    """SHA-256 de um arquivo (lido em blocos), para registrar exatamente quais entradas geraram a planilha."""
    h = hashlib.sha256()
    with open(p, "rb") as f:
        for bloco in iter(lambda: f.read(1 << 20), b""):
            h.update(bloco)
    return h.hexdigest()


def versao_pacote(nome):
    try:
        from importlib.metadata import version
        return version(nome)
    except Exception:
        return "n/d"


def norm(x):
    s = unicodedata.normalize("NFD", str(x))
    s = "".join(c for c in s if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", s).strip().upper()


def txt(x):
    return "" if x is None or (isinstance(x, float) and np.isnan(x)) else str(x).strip()


# =====================================================================================
# 1. LEITURA
# =====================================================================================
def linhas_planilha(arq):
    if str(arq).lower().endswith(".xls"):
        import xlrd
        wb = xlrd.open_workbook(arq, on_demand=True)
        for sh in wb.sheets():
            for i in range(sh.nrows):
                yield sh.name, i + 1, sh.row_values(i)
            wb.unload_sheet(sh.name)
    else:
        wb = load_workbook(arq, read_only=True, data_only=True)
        for ws in wb.worksheets:
            for i, r in enumerate(ws.iter_rows(values_only=True), 1):
                yield ws.title, i, list(r)


def ler_ap(arq):
    rotulos = {"Setor Port.:": "setor", "Data:": "data", "Box:": "box", "Importado:": "importado",
               "Permanente:": "perm", "Cod.TT:": "cod", "Tipo Doc:": "tipo", "Dt.Prev.Elim:": "prev"}
    docs, ref = [], None
    for aba, nlin, r in linhas_planilha(arq):
        if r and txt(r[0]) == "Doc.:":
            reg = {"doc": txt(r[1]) if len(r) > 1 else "", "linha_ap": f"{aba}!B{nlin}"}
            for j, c in enumerate(r):
                k = rotulos.get(txt(c))
                if k and j + 1 < len(r):
                    if k == "setor":
                        reg["setor_cod"] = txt(r[j + 1]); reg["setor"] = txt(r[j + 2]) if j + 2 < len(r) else ""
                    else:
                        reg[k] = txt(r[j + 1])
            docs.append(reg)
        else:
            m = re.search(r"impresso em\s+(\d\d/\d\d/\d{4})", " ".join(map(str, r)))
            if m:
                ref = pd.to_datetime(m.group(1), format="%d/%m/%Y")
    if not docs:
        sys.exit("ERRO: nenhum documento ('Doc.:') encontrado na AP. Confira o arquivo e o formato.")
    d = pd.DataFrame(docs)
    for c in ["setor", "data", "box", "importado", "perm", "cod", "tipo", "prev"]:
        if c not in d.columns:
            sys.exit(f"ERRO: campo '{c}' não encontrado na AP.")
    d["cod"] = d.cod.str.replace(" ", "", regex=False)
    d["box"] = d.box.str.replace(r"\.0$", "", regex=True)
    return d, ref


def ler_total(arq):
    linhas = [r for _, _, r in linhas_planilha(arq)]
    cab = next((r for r in linhas if any(norm(c) == "AGUARDANDO PLANILHA" for c in r)), None)
    if cab is None:
        sys.exit("ERRO: cabeçalho 'AGUARDANDO PLANILHA' não encontrado na TOTAL.")
    nomes = [norm(c) for c in cab]
    ia = nomes.index("AGUARDANDO PLANILHA")
    it = max(i for i, n in enumerate(nomes) if n == "TOTAL")
    gp = [i for i, n in enumerate(nomes) if n.startswith("GUARDA PERMANENTE")]
    reg = []
    for r in linhas:
        if r and re.fullmatch(r"\d+(\.0)?", txt(r[0])):
            reg.append((re.sub(r"\.0$", "", txt(r[0])), float(r[ia] or 0), float(r[it] or 0),
                        sum(float(r[i] or 0) for i in gp)))
    T = pd.DataFrame(reg, columns=["box", "AP", "TOTAL", "GP"])
    T[["AP", "TOTAL", "GP"]] = T[["AP", "TOTAL", "GP"]].astype(int)
    return T


def ler_temporalidade(arq):
    t = pd.read_excel(arq, dtype=object)
    falta = [c for c in ["COD", "TIPO", "ELIM"] if c not in t.columns]
    if falta:
        sys.exit(f"ERRO: colunas {falta} não encontradas na Temporalidade (colunas lidas: {list(t.columns)}).")
    t["COD"] = t.COD.astype(str).str.replace(" ", "", regex=False).str.strip()
    t["TIPO"] = t.TIPO.map(txt)
    t["N"] = pd.to_numeric(t.ELIM, errors="coerce")
    t["TXT"] = t.ELIM.map(lambda s: "" if pd.isna(s) else str(s).strip())
    return t


# =====================================================================================
# 2. REGRAS DE DADOS
# =====================================================================================
def prazos(d, tt):
    por_cod = {c: g for c, g in tt.groupby("COD")}
    mapa = {c: [(norm(k), norm(v)) for k, v in m.items()] for c, m in MAPA_TIPOS.items()}
    res = {}
    for cod, tipo in d[["cod", "tipo"]].drop_duplicates().itertuples(index=False):
        g = por_cod.get(cod)
        if g is None:
            res[(cod, tipo)] = (np.nan, "COD_AUSENTE"); continue
        if len(g.drop_duplicates(["TIPO", "ELIM"])) > 1:           # o prazo depende do tipo
            alvo = next((v for k, v in mapa.get(cod, []) if norm(tipo).startswith(k)), None)
            g = g[g.TIPO.map(norm) == alvo] if alvo else g.iloc[0:0]
            if g.empty:
                res[(cod, tipo)] = (np.nan, "TIPO_NAO_MAPEADO"); continue
        r = g.iloc[0]
        if not np.isnan(r.N):
            res[(cod, tipo)] = (float(r.N), "")
        elif r.TXT == "":
            res[(cod, tipo)] = (np.nan, "TT_VAZIO")
        elif norm(r.TXT).startswith("PERMANENTE"):
            res[(cod, tipo)] = (np.nan, "TT_PERMANENTE")
        elif TEXTO_DIARIO_CLASSE in norm(r.TXT):
            res[(cod, tipo)] = (np.nan, "DIARIO_CLASSE")
        else:
            res[(cod, tipo)] = (np.nan, "TT_OBSERVACAO")
    return res


def higienizar(d, tt, ref):
    d = d.copy()
    d["dt"] = pd.to_datetime(d.data, format="%d/%m/%Y", errors="coerce")
    d["prev_sis"] = pd.to_datetime(d.prev, format="%d/%m/%Y", errors="coerce")
    pz = prazos(d, tt)
    d["N"] = [pz[k][0] for k in zip(d.cod, d.tipo)]
    d["pend"] = [pz[k][1] for k in zip(d.cod, d.tipo)]
    d["f_diario"] = d.pend == "DIARIO_CLASSE"
    d["f_data_invalida"] = d.dt.isna() | (d.dt.dt.year < ANO_MINIMO_DOCUMENTO) | (d.dt > ref)
    d["prev_calc"] = pd.NaT
    ok = ~d.f_data_invalida & d.N.notna()
    for n, idx in d[ok].groupby("N").groups.items():                # data + N anos + 1 dia
        d.loc[idx, "prev_calc"] = d.loc[idx, "dt"] + pd.DateOffset(years=int(n)) + pd.Timedelta(days=1)
    d["prev_calc"] = pd.to_datetime(d.prev_calc)
    d["f_perm_codigo"] = d.pend == "TT_PERMANENTE"
    d["f_perm_S"] = d.perm.str.upper() == "S"
    d["f_manual"] = d.pend.isin(["TT_OBSERVACAO", "TT_VAZIO", "COD_AUSENTE", "TIPO_NAO_MAPEADO"])
    d["f_manual_cod"] = d.pend.isin(["COD_AUSENTE", "TT_OBSERVACAO", "TT_VAZIO"])
    d["f_manual_tipo"] = d.pend == "TIPO_NAO_MAPEADO"
    d["f_nao_vencido"] = d.prev_calc.notna() & ~(d.prev_calc < ref)
    comp = d.prev_calc.notna() & d.prev_sis.notna() & d.prev_sis.dt.year.between(1900, 2200)
    dif = (d.prev_calc != d.prev_sis) if COMPARACAO_PRAZO == "data" else (d.prev_calc.dt.year != d.prev_sis.dt.year)
    d["f_prazo_errado"] = (comp & dif) | (d.prev_calc.notna() & d.prev_sis.isna())
    d["f_sem_box"] = d.box == ""
    # três famílias de erro, usadas nas opções INCLUIR_COM_...
    d["e_data"] = d.f_data_invalida
    d["e_perm"] = d.f_perm_codigo
    d["e_outros"] = (d.f_prazo_errado | d.f_nao_vencido | d.f_manual | (d.f_perm_S & PERMANENTE_S_BLOQUEIA))
    return d


def preparar():
    d, ref_ap = ler_ap(caminho(ARQUIVO_AP))
    T = ler_total(caminho(ARQUIVO_TOTAL))
    tt = ler_temporalidade(caminho(ARQUIVO_TEMPORALIDADE))
    ref = pd.to_datetime(DATA_REFERENCIA, format="%d/%m/%Y") if DATA_REFERENCIA else ref_ap
    if ref is None:
        sys.exit("ERRO: data de referência não encontrada na AP; preencha DATA_REFERENCIA.")
    d = higienizar(d, tt, ref).reset_index(drop=True)
    d["_ob"] = pd.to_numeric(d.box, errors="coerce").fillna(10 ** 9)
    d["_idx"] = np.arange(len(d))
    # grupo = código; códigos que a Temporalidade divide em tipos: código + tipo (tipos equivalentes unidos)
    if CODIGOS_COM_TIPO is None:
        n_tipos = tt[tt.TIPO != ""].groupby("COD").TIPO.nunique()
        com_tipo = set(n_tipos[n_tipos > 1].index)
    else:
        com_tipo = set(CODIGOS_COM_TIPO)
    mapa = {c: [(norm(k), norm(v)) for k, v in m.items()] for c, m in MAPA_TIPOS.items()}
    def tipo_canonico(cod, tipo):
        t = norm(tipo)
        return next((v for k, v in mapa.get(cod, []) if t.startswith(k)), t)
    canon = [tipo_canonico(c, t) for c, t in zip(d.cod, d.tipo)]
    d["gnorm"] = np.where(d.cod.isin(com_tipo), d.cod + " | " + pd.Series(canon, index=d.index), d.cod)
    d["snorm"] = d.setor.map(norm)
    d["ano_doc"] = d.dt.dt.year.astype("Int64")
    d["ano_elim"] = d.prev_calc.dt.year.astype("Int64")
    return d, T, ref, sorted(com_tipo)


# =====================================================================================
# 3. SITUAÇÃO DOS BOXES
# =====================================================================================
def situacao_boxes(d, T):
    """Uma linha por box da AP: contagens, flags e categoria (candidato / misto / impedido / fora_total)."""
    com = d[~d.f_sem_box]
    bx = com.groupby("box").agg(n_ap=("doc", "size"), n_data=("e_data", "sum"), n_perm=("e_perm", "sum"),
                                n_prazo=("f_prazo_errado", "sum"), n_nv=("f_nao_vencido", "sum"),
                                n_man=("f_manual", "sum"), n_outros=("e_outros", "sum"),
                                n_permS=("f_perm_S", "sum")).reset_index()
    bx = bx.merge(T, on="box", how="left")
    bx["fora_total"] = bx.TOTAL.isna()
    bx["misto"] = bx.AP.notna() & (bx.AP < bx.TOTAL)
    bx["bloq_data"] = (bx.n_data > 0) & (not INCLUIR_COM_ERRO_DATA)
    bx["bloq_perm"] = (bx.n_perm > 0) & (not INCLUIR_COM_GUARDA_PERMANENTE)
    bx["bloq_outros"] = (bx.n_outros > 0) & (not INCLUIR_COM_OUTROS_ERROS)
    bx["bloqueado"] = bx.bloq_data | bx.bloq_perm | bx.bloq_outros
    bx["perfeito"] = (bx.n_data + bx.n_perm + bx.n_outros) == 0
    cat = np.where(bx.fora_total, "fora_total",
          np.where(bx.misto & (not INCLUIR_MISTOS), "misto",
          np.where(bx.bloqueado, "impedido", "candidato")))
    bx["categoria"] = cat
    bx["_o"] = bx.box.astype(int)
    return bx.sort_values("_o").reset_index(drop=True)


# =====================================================================================
# 4. OTIMIZAÇÃO (CP-SAT)
# =====================================================================================
def resolver(d, candidatos, C, F):
    """Escolhe o maior nº de boxes que cabe em F folhas de C linhas; desempata por registros."""
    from ortools.sat.python import cp_model
    sub = d[d.box.isin(candidatos)]
    pares_box = sub[["box", "gnorm", "snorm"]].drop_duplicates()
    A = {b: set(zip(g.gnorm, g.snorm)) for b, g in pares_box.groupby("box")}
    boxes = sorted(A, key=int)
    r = sub.groupby("box").size().to_dict()
    pares = sorted(set().union(*A.values()))
    grupos = sorted({g for g, _ in pares})
    Pg = {g: [p for p in pares if p[0] == g] for g in grupos}

    def modelo():
        m = cp_model.CpModel()
        x = {b: m.NewBoolVar(f"x{b}") for b in boxes}
        y = {p: m.NewBoolVar(f"y{i}") for i, p in enumerate(pares)}
        z = {g: m.NewIntVar(0, math.ceil(len(ps) / C), f"z{i}") for i, (g, ps) in enumerate(Pg.items())}
        for b in boxes:
            for p in A[b]:
                m.AddImplication(x[b], y[p])                    # y_p >= x_b
        for g, ps in Pg.items():
            m.Add(sum(y[p] for p in ps) <= C * z[g])            # linhas do grupo <= C * folhas do grupo
        m.Add(sum(z.values()) <= F)                             # folhas totais <= F
        return m, x, y, z

    def rodar(m, obj):
        m.Maximize(obj)
        s = cp_model.CpSolver()
        s.parameters.max_time_in_seconds = TEMPO_POR_FASE_S
        s.parameters.num_workers = THREADS
        s.parameters.random_seed = SEMENTE
        st = s.Solve(m)
        if st not in (cp_model.OPTIMAL, cp_model.FEASIBLE):
            sys.exit(f"ERRO: o solver não encontrou solução (status {s.StatusName(st)}).")
        return s, st

    t0 = time.time()
    m, x, y, z = modelo()
    s1, st1 = rodar(m, sum(x.values()))                          # fase 1: maximizar nº de boxes
    K = int(round(s1.ObjectiveValue()))
    m, x2, y2, z2 = modelo()                                     # fase 2: fixar K e maximizar registros
    for v1, v2 in [(x, x2), (y, y2), (z, z2)]:
        for k in v1:
            m.AddHint(v2[k], s1.Value(v1[k]))
    m.Add(sum(x2.values()) == K)
    s2, st2 = rodar(m, sum(r[b] * x2[b] for b in boxes))
    escolhidos = [b for b in boxes if s2.Value(x2[b])]
    return dict(escolhidos=escolhidos, K=K, status1=s1.StatusName(st1), status2=s2.StatusName(st2),
                limite=int(s1.BestObjectiveBound()), tempo=time.time() - t0, A=A, boxes=boxes, grupos=grupos)


def folhas_de(A, escolhidos, C):
    linhas = {}
    for b in escolhidos:
        for g, s in A[b]:
            linhas.setdefault(g, set()).add(s)
    return sum(math.ceil(len(v) / C) for v in linhas.values())


# =====================================================================================
# 5. PLANILHA OFICIAL (folhas e linhas) E TEXTOS
# =====================================================================================
COR = {
    "data_invalida": ("FF9999", "Data do documento inválida", "Data do doc."),
    "perm_codigo":   ("C9A0DC", "Código de guarda permanente", "Código"),
    "prazo_errado":  ("FFD966", "Prazo de eliminação do sistema difere da Temporalidade", "Prev. elim. (sistema)"),
    "nao_vencido":   ("9DC3E6", "Prazo recalculado ainda não vencido", "Prev. elim. (recalculada)"),
    "manual_codigo": ("F4B183", "Código ausente na Temporalidade ou com observação (análise manual)", "Código"),
    "manual_tipo":   ("F4B183", "Tipo sem correspondência na Temporalidade (análise manual)", "Tipo"),
    "perm_S":        ("B4E5E0", "Marcado 'Permanente: S' no sistema, mas o código não é permanente (alerta)", "Permanente"),
    "diario":        ("E2EFDA", "Diário de classe: temporalidade não calculada (informativo)", "Código"),
    "box_ok":        ("C6EFCE", "Box 100% correto", "Situação do box"),
    "box_erro":      ("FFEB9C", "Box com algum documento com erro (permitido pelos parâmetros)", "Situação do box"),
    "box_misto":     ("E6B8B7", "Box misto (há documentos não aptos no box)", "Situação do box"),
}


def montar_oficial(d, boxes):
    """Distribui os registros dos boxes escolhidos em folhas e linhas (recontagem independente do solver)."""
    C = MAX_LINHAS_POR_FOLHA
    r = d[d.box.isin(boxes)].copy()
    r["_ad"] = r.ano_doc.where(~r.f_data_invalida).astype("float")
    r["_ae"] = r.ano_elim.astype("float")
    ag = r.groupby(["gnorm", "snorm"]).agg(ad_min=("_ad", "min"), ad_max=("_ad", "max"),
                                           ae_min=("_ae", "min"), ae_max=("_ae", "max")).reset_index()
    ag["_k"] = ag.gnorm.map(lambda g: (tuple(int(x) if x.isdigit() else 0 for x in g.split(" | ")[0].split(".")), g))
    ag = ag.sort_values(["_k", "snorm"]).drop(columns="_k").reset_index(drop=True)
    folha, linha, fno = [], [], 0
    for _, grp in ag.groupby("gnorm", sort=False):
        for j in range(len(grp)):
            if j % C == 0:
                fno += 1
            folha.append(fno); linha.append(j % C + 1)
    ag["folha"] = folha; ag["linha"] = linha
    faixa = lambda a, b, v: v if pd.isna(a) else (str(int(a)) if int(a) == int(b) else f"{int(a)}–{int(b)}")
    ag["anos_doc"] = [faixa(a, b, "inválida") for a, b in zip(ag.ad_min, ag.ad_max)]
    ag["anos_elim"] = [faixa(a, b, "—") for a, b in zip(ag.ae_min, ag.ae_max)]
    r = r.merge(ag[["gnorm", "snorm", "folha", "linha", "anos_doc", "anos_elim"]], on=["gnorm", "snorm"], how="left")
    r = r.sort_values(["folha", "linha", "_ob", "_idx"]).reset_index(drop=True)
    return r, ag, fno


def txt_erros(r):
    pe = r.pend.map({"COD_AUSENTE": "código não consta na Temporalidade", "TIPO_NAO_MAPEADO": "tipo sem correspondência na Temporalidade",
                     "TT_OBSERVACAO": "código com observação na Temporalidade", "TT_VAZIO": "código sem prazo na Temporalidade"}).fillna("")
    mot = np.where(r.dt.isna(), "data ilegível", "data fora do intervalo válido")
    pecas = [np.where(r.f_perm_codigo, "guarda permanente (código)", ""),
             np.where(r.f_data_invalida, "data inválida (" + pd.Series(mot, index=r.index) + ")", ""),
             np.where(r.f_prazo_errado, "prazo de eliminação errado", ""),
             np.where(r.f_nao_vencido, "prazo ainda não vencido", ""),
             np.where(r.f_manual, pe, ""),
             np.where(r.f_perm_S, "Permanente=S no sistema" + ("" if PERMANENTE_S_BLOQUEIA else " (alerta)"), "")]
    return ["; ".join(p for p in l if p) for l in zip(*pecas)]


def cor_col(n, *pares):
    out = [""] * n
    for mask, cor in pares:
        for i in np.flatnonzero(np.asarray(mask)):
            out[i] = cor
    return out


# =====================================================================================
# 6. EXCEL
# =====================================================================================
_FILL = {}


def fill(h):
    if h not in _FILL:
        _FILL[h] = PatternFill("solid", fgColor=h)
    return _FILL[h]


def escrever(wb, nome, df, cores=None, larguras=None):
    ws = wb.create_sheet(nome[:31])
    cols = list(df.columns)
    for i, c in enumerate(cols, 1):
        larg = (larguras or {}).get(c) or min(max([len(str(c))] + [len(str(v)) for v in df[c].head(300)]) + 2, 60)
        ws.column_dimensions[get_column_letter(i)].width = larg
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{max(len(df), 1) + 1}"
    cab = []
    for c in cols:
        x = WriteOnlyCell(ws, value=c); x.font = Font(bold=True, color="FFFFFF"); x.fill = fill("1F3A5F")
        x.alignment = Alignment(wrap_text=True, vertical="center"); cab.append(x)
    ws.append(cab)
    dados = {c: df[c].tolist() for c in cols}
    cores = cores or {}
    for i in range(len(df)):
        linha = []
        for c in cols:
            v = dados[c][i]
            if v is pd.NA or v is pd.NaT or (isinstance(v, float) and np.isnan(v)):
                v = None
            elif hasattr(v, "item"):
                v = v.item()
            cor = cores[c][i] if c in cores else ""
            if cor:
                x = WriteOnlyCell(ws, value=v); x.fill = fill(cor); linha.append(x)
            else:
                linha.append(v)
        ws.append(linha)
    return ws


def escrever_resumo(wb, blocos):
    """blocos: lista de (titulo, cabecalho(list), linhas(list de listas), cores_por_linha(list ou None), negrito_ultima)."""
    ws = wb.create_sheet("1-Resumo")
    for col, w in zip("ABCDE", (78, 22, 18, 18, 40)):
        ws.column_dimensions[col].width = w
    cel = lambda v, bold=False, cor=None, branco=False: _cel(ws, v, bold, cor, branco)
    def _cel(ws, v, bold=False, cor=None, branco=False):
        x = WriteOnlyCell(ws, value=v)
        if bold or branco:
            x.font = Font(bold=bold, color="FFFFFF" if branco else None)
        if cor:
            x.fill = fill(cor)
        x.alignment = Alignment(wrap_text=True, vertical="top")
        return x
    for titulo, cab, linhas, cores, total in blocos:
        if titulo:
            ws.append([cel(titulo, True)])
        if cab:
            ws.append([cel(h, True, "1F3A5F", True) for h in cab])
        for i, ln in enumerate(linhas):
            ultima = total and i == len(linhas) - 1
            cor = (cores[i] if cores else None)
            if ultima:
                ws.append([cel(v, True, "DDE6F0") for v in ln])
            elif cor:
                ws.append([cel(ln[0], False, cor)] + list(ln[1:]))
            else:
                ws.append(list(ln))
        ws.append([])
    return ws


# =====================================================================================
# 7. AUDITORIA
# =====================================================================================
def auditar(d, T, bx, escolhidos, sol, r, ag, nfolhas, arq, ref):
    C, F = MAX_LINHAS_POR_FOLHA, MAX_FOLHAS
    R = []
    def add(nome, ok, det="", aviso=False):
        R.append((nome, "OK" if ok else ("AVISO" if aviso else "FALHA"), det))
    S = set(escolhidos)
    cat = bx.set_index("box").categoria
    # --- seleção
    add("Todo box escolhido é candidato pelos parâmetros (não misto/impedido/fora da TOTAL)", all(cat[b] == "candidato" for b in S), f"{len(S)} boxes")
    ap_b = set(d.box[~d.f_sem_box])
    add("Boxes escolhidos + demais boxes da AP = todos os boxes da AP (sem repetição)",
        S | set(bx.box[bx.categoria != "candidato"]) | set(bx.box[(bx.categoria == "candidato") & ~bx.box.isin(S)]) == ap_b,
        f"{len(ap_b)} boxes na AP")
    mistos_calc = set(T[(T.AP < T.TOTAL) & T.box.isin(ap_b)].box)
    add("Boxes mistos recalculados da TOTAL (AP < TOTAL) coincidem com a classificação", mistos_calc == set(bx.box[bx.misto]), f"{len(mistos_calc)} boxes mistos")
    if not INCLUIR_MISTOS:
        add("Nenhum box misto na planilha oficial", not (S & mistos_calc))
    # --- integridade dos boxes escolhidos
    cnt = d[~d.f_sem_box].groupby("box").size()
    tot = T.set_index("box")
    comp = all(r[r.box == b].shape[0] == cnt[b] == tot.loc[b, "AP"] for b in S)
    add("Todo box escolhido entra com todos os seus registros aptos (registros = AP)", comp)
    perfeitos_ok = all((tot.loc[b, "AP"] == tot.loc[b, "TOTAL"]) or INCLUIR_MISTOS for b in S)
    add("Box 100% apto (AP = TOTAL), salvo mistos permitidos", perfeitos_ok)
    # --- parâmetros de erro
    rr = r
    add("Nenhum registro com erro de data na planilha, se a opção for NÃO", INCLUIR_COM_ERRO_DATA or int(rr.e_data.sum()) == 0, f"{int(rr.e_data.sum())} registros")
    add("Nenhum registro de guarda permanente na planilha, se a opção for NÃO", INCLUIR_COM_GUARDA_PERMANENTE or int(rr.e_perm.sum()) == 0, f"{int(rr.e_perm.sum())} registros")
    add("Nenhum registro com outros erros na planilha, se a opção for NÃO", INCLUIR_COM_OUTROS_ERROS or int(rr.e_outros.sum()) == 0, f"{int(rr.e_outros.sum())} registros")
    # --- registros: partição
    n_off = len(d) - len(r)
    n_sb = int(d.f_sem_box.sum())
    n_outros_box = int(d[~d.f_sem_box & ~d.box.isin(S)].shape[0])
    add("Registros: planilha + demais boxes + sem box = total da AP", len(r) + n_outros_box + n_sb == len(d),
        f"{len(r)} + {n_outros_box} + {n_sb} = {len(r) + n_outros_box + n_sb} (AP: {len(d)})")
    # --- folhas e linhas, recontados dos registros
    linhas = r.groupby(["gnorm", "snorm"]).size().reset_index()
    folhas = int(sum(math.ceil(x / C) for x in linhas.groupby("gnorm").size()))
    add("Folhas recontadas a partir dos registros ≤ limite", folhas <= F and folhas == nfolhas, f"{folhas} folhas, {len(linhas)} linhas (limite {F} folhas × {C} linhas)")
    add("Folhas calculadas pelo modelo = recontagem", folhas_de(sol["A"], S, C) == folhas, f"{folhas_de(sol['A'], S, C)}")
    # --- arquivo gravado
    wb = load_workbook(arq, read_only=True)
    nome2 = next(n for n in wb.sheetnames if n.startswith("2"))
    rows = list(wb[nome2].iter_rows(values_only=True)); h = list(rows[0]); rows = rows[1:]
    ix = {k: h.index(k) for k in ["Folha", "Linha", "Box", "Setor", "Código", "Situação do box", "Erros do registro"]}
    por_folha = {}
    for x in rows:
        por_folha.setdefault(x[ix["Folha"]], []).append(x)
    folhas_arq = sorted(por_folha)
    add("Arquivo: folhas numeradas em sequência e dentro do limite", folhas_arq == list(range(1, len(folhas_arq) + 1)) and len(folhas_arq) <= F, f"{len(folhas_arq)} folhas")
    linhas_folha_ok = all(len({y[ix["Linha"]] for y in v}) <= C and {y[ix["Linha"]] for y in v} == set(range(1, len({y[ix["Linha"]] for y in v}) + 1)) for v in por_folha.values())
    add("Arquivo: no máximo C linhas por folha, numeradas em sequência", linhas_folha_ok)
    add("Arquivo: cada folha tem registros de um único código", all(len({y[ix["Código"]] for y in v}) == 1 for v in por_folha.values()))
    ls = {}
    for x in rows:
        ls.setdefault((x[ix["Folha"]], x[ix["Linha"]]), set()).add(norm(x[ix["Setor"]]))
    add("Arquivo: cada linha tem um único setor", all(len(v) == 1 for v in ls.values()), f"{len(ls)} linhas")
    add("Arquivo: nº de registros e boxes = esperado", len(rows) == len(r) and {x[ix["Box"]] for x in rows} == S, f"{len(rows)} registros, {len({x[ix['Box']] for x in rows})} boxes")
    ok100b = all(not (str(x[ix["Situação do box"]]).startswith("100%") and (x[ix["Erros do registro"]] or "").replace("Permanente=S no sistema (alerta)", "").replace("Permanente=S no sistema", "").strip("; ") != "") for x in rows)
    add("Arquivo: nenhum registro com erro em box marcado '100% correto'", ok100b)
    # --- cores
    if len(r) <= 60000:
        ws = load_workbook(arq, read_only=False)[nome2]
        hdr = [c.value for c in ws[1]]
        esperado = {"Data do doc.": int(rr.f_data_invalida.sum()), "Prev. elim. (sistema)": int(rr.f_prazo_errado.sum()),
                    "Prev. elim. (recalculada)": int(rr.f_nao_vencido.sum()), "Permanente": int(rr.f_perm_S.sum())}
        obtido = {k: sum(1 for row in ws.iter_rows(min_row=2) if row[hdr.index(k)].fill.fill_type) for k in esperado}
        cod_perm = sum(1 for row in ws.iter_rows(min_row=2) if row[hdr.index("Código")].fill.fill_type
                       and row[hdr.index("Código")].fill.fgColor.rgb.endswith(COR["perm_codigo"][0]))
        add("Arquivo: células coloridas = registros com erro (data, prazo, não vencido, Permanente=S, guarda permanente)",
            obtido == esperado and cod_perm == int(rr.f_perm_codigo.sum()), f"{obtido}; guarda permanente {cod_perm}")
    else:
        add("Arquivo: conferência das cores", False, "pulada (mais de 60.000 registros)", aviso=True)
    # --- solver
    add("Solver: ótimo provado para o nº de boxes", sol["status1"] == "OPTIMAL" and sol["limite"] == sol["K"],
        f"fase 1 {sol['status1']}; limite superior {sol['limite']}; K = {sol['K']}", aviso=True)
    add("Solver: desempate por registros ótimo", sol["status2"] == "OPTIMAL", f"fase 2 {sol['status2']}", aviso=True)
    sobra = [b for b in sol["boxes"] if b not in S]
    cabem = [b for b in sobra if folhas_de(sol["A"], S | {b}, C) <= F]
    add("Nenhum candidato não escolhido cabe sozinho na planilha (condição necessária de otimalidade)", not cabem,
        f"{len(sobra)} candidatos não escolhidos; cabem: {cabem[:5]}")
    return pd.DataFrame(R, columns=["Verificação", "Resultado", "Detalhe"])


# =====================================================================================
# 8. PRINCIPAL
# =====================================================================================
def main():
    C, F = MAX_LINHAS_POR_FOLHA, MAX_FOLHAS
    log("lendo planilhas…")
    d, T, ref, com_tipo = preparar()
    bx = situacao_boxes(d, T)
    cand = bx.box[bx.categoria == "candidato"].tolist()
    log(f"referência {ref:%d/%m/%Y} | registros {len(d)} | boxes na AP {len(bx)} | candidatos {len(cand)} | "
        f"mistos {int(bx.misto.sum())} | impedidos {int((bx.categoria == 'impedido').sum())} | "
        f"códigos com tipos distintos: {com_tipo}")
    if not cand:
        sys.exit("Nenhum box candidato com os parâmetros atuais.")
    log(f"otimizando ({F} folhas × {C} linhas; até {TEMPO_POR_FASE_S}s por fase)…")
    sol = resolver(d, cand, C, F)
    escolhidos = sol["escolhidos"]
    if not escolhidos:
        sys.exit("Nenhum box candidato cabe sozinho dentro dos limites informados.")
    log(f"{sol['K']} boxes de {len(cand)} candidatos | {sol['status1']}/{sol['status2']} | {sol['tempo']:.0f}s")

    r, ag, nfolhas = montar_oficial(d, escolhidos)
    bxi = bx.set_index("box")

    # ---------- aba 2: registros dos boxes escolhidos ----------
    def situacao(b):
        x = bxi.loc[b]
        partes = []
        if x.n_perm: partes.append(f"{int(x.n_perm)} doc(s) guarda permanente")
        if x.n_data: partes.append(f"{int(x.n_data)} doc(s) data inválida")
        if x.n_prazo: partes.append(f"{int(x.n_prazo)} doc(s) prazo errado")
        if x.n_nv: partes.append(f"{int(x.n_nv)} doc(s) prazo não vencido")
        if x.n_man: partes.append(f"{int(x.n_man)} doc(s) código/tipo p/ análise manual")
        if PERMANENTE_S_BLOQUEIA and x.n_permS: partes.append(f"{int(x.n_permS)} doc(s) Permanente=S")
        if x.misto:
            return f"Box misto ({int(x.AP)} de {int(x.TOTAL)} aptos); " + ("documentos aptos sem erro" if x.perfeito else "com erro: " + "; ".join(partes))
        return "100% correto" if x.perfeito else "Com erro: " + "; ".join(partes)
    sit = {b: situacao(b) for b in escolhidos}
    r["_sit"] = r.box.map(sit)
    r["_pc"] = r.prev_calc.dt.strftime("%d/%m/%Y").fillna("")
    r["_erros"] = txt_erros(r)
    n2 = len(r)
    mis_r = r.box.map(bxi.misto).astype(bool).values; perf_r = r.box.map(bxi.perfeito).astype(bool).values
    aba2 = pd.DataFrame({
        "Folha": r.folha, "Linha": r.linha, "Box": r.box, "Situação do box": r._sit, "SN": r.doc, "Linha na AP": r.linha_ap,
        "Setor": r.setor, "Código": r.cod, "Tipo": r.tipo, "Data do doc.": r.data, "Ano do documento": r.ano_doc,
        "Ano da eliminação provável": r.ano_elim, "Anos do documento (linha)": r.anos_doc, "Eliminação provável (linha)": r.anos_elim,
        "Permanente": r.perm, "Prev. elim. (sistema)": r.prev, "Prev. elim. (recalculada)": r._pc, "Erros do registro": r._erros})
    cores2 = {
        "Situação do box": cor_col(n2, (perf_r, COR["box_ok"][0]), (~perf_r, COR["box_erro"][0]), (mis_r, COR["box_misto"][0])),
        "Data do doc.": cor_col(n2, (r.f_data_invalida, COR["data_invalida"][0])),
        "Código": cor_col(n2, (r.f_diario, COR["diario"][0]), (r.f_manual_cod, COR["manual_codigo"][0]), (r.f_perm_codigo, COR["perm_codigo"][0])),
        "Tipo": cor_col(n2, (r.f_manual_tipo, COR["manual_tipo"][0])),
        "Permanente": cor_col(n2, (r.f_perm_S, COR["perm_S"][0])),
        "Prev. elim. (sistema)": cor_col(n2, (r.f_prazo_errado, COR["prazo_errado"][0])),
        "Prev. elim. (recalculada)": cor_col(n2, (r.f_nao_vencido, COR["nao_vencido"][0]))}

    # ---------- aba 3: boxes mistos fora da planilha ----------
    mi = bx[bx.misto & ~bx.box.isin(escolhidos)].copy()
    stp = d[d.box.isin(mi.box)].groupby("box").setor.agg(lambda s: "; ".join(sorted(set(s))[:3]))
    mot = np.where(mi.categoria == "misto", "Box misto (excluído pelo parâmetro INCLUIR_MISTOS = NÃO)",
          np.where(mi.categoria == "impedido", "Box misto com erro de tipo não permitido pelos parâmetros", "Box misto fora da TOTAL"))
    mot = np.where(mi.categoria == "candidato", "Box misto candidato que não coube na planilha", mot)
    aba3 = pd.DataFrame({"Box": mi.box, "Docs aptos (AP)": mi.AP.astype("Int64"), "Total de docs (TOTAL)": mi.TOTAL.astype("Int64"),
                         "Docs não aptos": (mi.TOTAL - mi.AP).astype("Int64"), "% apto": (mi.AP / mi.TOTAL).round(4),
                         "Guarda permanente (TOTAL)": mi.GP.astype("Int64"), "Setor(es) dos aptos": mi.box.map(stp).values,
                         "Motivo": mot})

    # ---------- resumo ----------
    n_perf = sum(1 for b in escolhidos if bxi.loc[b, "perfeito"]); n_err = len(escolhidos) - n_perf
    flags = [("Guarda permanente (código)", "f_perm_codigo", "perm_codigo"), ("Data inválida", "f_data_invalida", "data_invalida"),
             ("Prazo de eliminação do sistema errado", "f_prazo_errado", "prazo_errado"), ("Prazo ainda não vencido", "f_nao_vencido", "nao_vencido"),
             ("Código/tipo para análise manual", "f_manual", "manual_codigo"), ("Permanente=S no sistema (alerta)", "f_perm_S", "perm_S")]
    sim = lambda v: "SIM" if v else "NÃO"
    fora = [("Boxes mistos (AP < TOTAL)" + ("" if not INCLUIR_MISTOS else " que não couberam/impedidos"), bx[bx.misto & ~bx.box.isin(escolhidos)]),
            ("Boxes impedidos por tipo de erro não permitido (não mistos)", bx[(bx.categoria == "impedido") & ~bx.misto]),
            ("Boxes candidatos que não couberam na planilha (não mistos)", bx[(bx.categoria == "candidato") & ~bx.misto & ~bx.box.isin(escolhidos)]),
            ("Boxes da AP que não constam na TOTAL", bx[bx.categoria == "fora_total"])]
    nreg = d[~d.f_sem_box].groupby("box").size()
    linhas_fora = [[n, len(b), int(nreg.reindex(b.box).sum())] for n, b in fora]
    linhas_fora.append(["Documentos sem box", 0, int(d.f_sem_box.sum())])
    linhas_fora.append(["Boxes na planilha oficial", len(escolhidos), len(r)])
    linhas_fora.append(["TOTAL (AP)", len(bx), len(d)])
    # soma já conferida na auditoria; aqui só apresentamos
    AMARELO = "FFF2CC"
    aviso = [
        "Esta planilha é o resultado de uma otimização matemática: ela indica o maior número de boxes que cabe nos limites informados.",
        "Ela NÃO autoriza a eliminação. Documentos com erro (prazo do sistema divergente, prazo não vencido, guarda permanente,",
        "análise manual) devem ser conferidos e corrigidos, e a eliminação depende da aprovação do processo administrativo da instituição.",
        "O resultado vale para os dados, os parâmetros e as regras desta execução, e não para futuras extrações."]
    repro = [["Data e hora da execução", time.strftime("%d/%m/%Y %H:%M:%S")],
             [f"Entrada AP: {Path(ARQUIVO_AP).name} (SHA-256)", sha256_arquivo(caminho(ARQUIVO_AP))],
             [f"Entrada TOTAL: {Path(ARQUIVO_TOTAL).name} (SHA-256)", sha256_arquivo(caminho(ARQUIVO_TOTAL))],
             [f"Entrada Temporalidade: {Path(ARQUIVO_TEMPORALIDADE).name} (SHA-256)", sha256_arquivo(caminho(ARQUIVO_TEMPORALIDADE))]]
    if "__file__" in globals():
        repro.append([f"Script: {Path(__file__).name} (SHA-256)", sha256_arquivo(Path(__file__).resolve())])
    repro += [["Python", platform.python_version()],
              ["OR-Tools", versao_pacote("ortools")], ["pandas", versao_pacote("pandas")],
              ["numpy", versao_pacote("numpy")], ["openpyxl", versao_pacote("openpyxl")], ["xlrd", versao_pacote("xlrd")],
              ["Solver", f"CP-SAT; {THREADS} workers; semente {SEMENTE}; limite de {TEMPO_POR_FASE_S} s por fase"],
              ["Observação", "Com vários workers, a mesma semente não garante o mesmo conjunto de boxes; o que se reproduz é o número de boxes quando o status é OPTIMAL."]]
    blocos_pre = [
        ("AVISO", None, [[t] for t in aviso], [AMARELO] * len(aviso), False),
        ("PLANILHA OFICIAL DE ELIMINAÇÃO — RESUMO", ["Resultado", "Valor", "", "", ""], [
            ["Data de referência (extração da AP)", f"{ref:%d/%m/%Y}"],
            ["Boxes escolhidos (de " + str(len(cand)) + " candidatos)", len(escolhidos)],
            ["   boxes 100% corretos", n_perf], ["   boxes com algum erro (permitido pelos parâmetros)", n_err],
            ["Registros (documentos) na planilha", len(r)],
            ["Folhas usadas / máximo", f"{nfolhas} / {F}"], ["Linhas (grupo + setor)", len(ag)],
            ["Solver (fase 1 / fase 2)", f"{sol['status1']} / {sol['status2']}"]], None, False),
        ("Registros da planilha com cada problema (um registro pode ter mais de um)", ["Problema", "Registros", "Boxes afetados", "", ""],
         [[n, int(r[c].sum()), int(r[r[c]].box.nunique())] for n, c, _ in flags], [COR[k][0] for _, _, k in flags], False),
        ("Parâmetros utilizados", ["Parâmetro", "Valor", "", "", ""], [
            ["Nº máximo de folhas", F], ["Nº máximo de linhas por folha", C],
            ["Incluir boxes com erro de data", sim(INCLUIR_COM_ERRO_DATA)],
            ["Incluir boxes com código de guarda permanente", sim(INCLUIR_COM_GUARDA_PERMANENTE)],
            ["Incluir boxes com outros erros (prazo errado / não vencido / análise manual)", sim(INCLUIR_COM_OUTROS_ERROS)],
            ["Incluir boxes mistos", sim(INCLUIR_MISTOS)],
            ["Regra do prazo", "data do documento + N anos + 1 dia (N pelo código na Temporalidade)"],
            ["Comparação do prazo do sistema", COMPARACAO_PRAZO],
            ["Códigos com tipos distintos (cada tipo = um grupo)", ", ".join(com_tipo) or "nenhum"]], None, False),
        ("Reprodutibilidade (entradas, versões e solver)", ["Item", "Valor", "", "", ""], repro, None, False),
        ("Destino de todos os boxes e registros da AP", ["Situação", "Boxes", "Registros", "", ""], linhas_fora, None, True),
        ("Legenda das cores (aba 2)", ["Significado", "Coluna colorida", "", "", ""],
         [[desc, col] for _, (_, desc, col) in COR.items()], [c[0] for c in COR.values()], False)]

    # ---------- grava (1ª vez, para auditar o arquivo) e depois a versão final com a auditoria ----------
    saida = caminho(ARQUIVO_SAIDA)
    def gravar(audit=None):
        wb = Workbook(write_only=True)
        blocos = list(blocos_pre)
        if audit is not None:
            ok = (audit.Resultado == "OK").sum(); av = (audit.Resultado == "AVISO").sum(); fa = (audit.Resultado == "FALHA").sum()
            blocos.append((f"Auditoria — {ok} OK, {av} aviso(s), {fa} falha(s)", ["Verificação", "Resultado", "Detalhe", "", ""],
                           [[a, b, c] for a, b, c in audit.itertuples(index=False)],
                           [None] * len(audit), False))
        escrever_resumo(wb, blocos)
        escrever(wb, "2-Boxes elegíveis", aba2, cores2)
        escrever(wb, "3-Boxes mistos", aba3)
        wb.save(saida)
    log("gravando e auditando…")
    gravar()
    aud = auditar(d, T, bx, escolhidos, sol, r, ag, nfolhas, saida, ref)
    gravar(aud)
    aud2 = auditar(d, T, bx, escolhidos, sol, r, ag, nfolhas, saida, ref)        # confere o arquivo final
    log("pronto.")
    print()
    print(f"Boxes escolhidos: {len(escolhidos)} ({n_perf} 100% corretos; {n_err} com erro) | registros: {len(r)} | "
          f"folhas: {nfolhas}/{F} | linhas: {len(ag)}")
    print(f"Boxes mistos fora da planilha (aba 3): {len(aba3)}")
    print("\nAUDITORIA")
    print(aud2.to_string(index=False, max_colwidth=100))
    falhas = (aud2.Resultado == "FALHA").sum()
    print(f"\n{'ATENÇÃO: ' + str(falhas) + ' verificação(ões) com FALHA' if falhas else 'Nenhuma falha na auditoria.'}")
    print(f"Arquivo gerado: {saida}")


if __name__ == "__main__":
    main()
