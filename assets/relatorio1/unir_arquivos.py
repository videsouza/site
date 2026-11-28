#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Junta vários arquivos Excel/CSV (cada um com uma ou mais abas) em UMA planilha.

O que faz
  - percorre a PASTA (e subpastas, se quiser) e lê todas as abas de cada arquivo;
  - acha a linha de cabeçalho de cada aba (mesmo que não seja a primeira);
  - reconhece colunas pelo nome, mesmo com variações ("Cod Setor", "cod_setor",
    "Desc." ...) e alinha tudo na mesma ordem;
  - ignora abas que não parecem dados (anotações, resumos) e diz o motivo;
  - remove linhas totalmente vazias e cabeçalhos repetidos no meio dos dados;
  - acrescenta ARQUIVO_ORIGEM, ABA_ORIGEM e LINHA_ORIGEM para você saber de onde
    veio cada linha;
  - NÃO apaga duplicatas (a menos que você ligue REMOVER_LINHAS_IDENTICAS):
    use depois o duplicatas_excel.py para analisá-las.

Uso
    py -m pip install pandas openpyxl        (para .xls antigo: py -m pip install xlrd)
    1) Edite o bloco CONFIGURAÇÃO abaixo (PASTA, SAIDA, ...) e rode:
           py unir_arquivos.py
    2) Ou sobrescreva na linha de comando:
           py unir_arquivos.py "C:\\meus\\arquivos" --saida base_unificada.xlsx
"""
import argparse
import fnmatch
import hashlib
import re
import sys
import time
from pathlib import Path

import pandas as pd

# --------------------------------------------------------------------------
# CONFIGURAÇÃO (ajuste aqui; a linha de comando, se usada, tem prioridade)
# --------------------------------------------------------------------------
PASTA = "arquivos"                 # pasta com os arquivos a juntar
SUBPASTAS = True                   # True = também lê as subpastas
SAIDA = "base_unificada.xlsx"      # arquivo de saída (criado dentro da PASTA se for só um nome)
EXTENSOES = (".xlsx", ".xlsm", ".xls", ".csv")
ARQUIVOS_IGNORAR = []              # padrões de nome a pular, ex.: ["*backup*", "AP.xls"]
ABAS_IGNORAR = []                  # nomes de abas a pular, ex.: ["Resumo", "Notas"]

# Colunas padrão da sua base (define o nome final e a ordem das colunas).
COLUNAS_PADRAO = [
    "SN", "COD_SETOR", "DESC_SETOR", "DATA", "STATUS", "BOX", "IMPORT", "PERM", "COD",
    "TIPO", "DATA_PREV_ELIM", "NUM_PLAN", "DATA_ELIM", "NUM_BOLETIM", "DESC",
]
MIN_COLUNAS_RECONHECIDAS = 3       # uma aba só é aceita se tiver ao menos N colunas padrão
LINHAS_PROCURAR_CABECALHO = 20     # procura o cabeçalho nas primeiras N linhas de cada aba

REMOVER_CABECALHO_REPETIDO = True  # remove linhas de cabeçalho repetidas no meio dos dados
REMOVER_LINHAS_IDENTICAS = False   # True = mantém só a 1ª de linhas 100% idênticas (colunas padrão + extras)
LIMPAR_HORA_ZERADA = True          # "2015-03-04 00:00:00" -> "2015-03-04"
IGNORAR_CONTEUDO_IDENTICO = True   # pula arquivo/aba cujo conteúdo é IDÊNTICO ao de outro já lido (cópia) e avisa qual
RELER_ARQUIVO_GERADO = True        # após gravar, relê o arquivo e confere a contagem por arquivo de origem (leva ~30 s em bases grandes)
CODIFICACOES_CSV = ("utf-8-sig", "cp1252", "latin-1")

COL_ARQUIVO, COL_ABA, COL_LINHA = "ARQUIVO_ORIGEM", "ABA_ORIGEM", "LINHA_ORIGEM"
LIMITE_LINHAS_EXCEL = 1_048_575


def log(msg):
    print(f"[{time.strftime('%H:%M:%S')}] {msg}", flush=True)


def chave(txt) -> str:
    """Forma comparável de um nome de coluna: minúsculas, só letras e números."""
    return re.sub(r"[^a-z0-9]", "", str(txt).lower())


MAPA_PADRAO = {chave(c): c for c in COLUNAS_PADRAO}


# --------------------------------------------------------------------------
# Leitura
# --------------------------------------------------------------------------
def listar_arquivos(pasta: Path, saida: Path):
    achados = pasta.rglob("*") if SUBPASTAS else pasta.glob("*")
    res = []
    for p in achados:
        if not p.is_file() or p.suffix.lower() not in EXTENSOES or p.name.startswith("~$"):
            continue
        if p.resolve() == saida.resolve():
            continue
        if any(fnmatch.fnmatch(p.name.lower(), pad.lower()) for pad in ARQUIVOS_IGNORAR):
            continue
        res.append(p)
    # ordem: pasta principal antes das subpastas, nomes curtos antes de "... - Cópia" (o original vence a cópia)
    return sorted(res, key=lambda p: (len(p.relative_to(pasta).parts), len(p.name), p.name.lower()))


def ler_csv(caminho: Path) -> pd.DataFrame:
    ultimo = None
    for enc in CODIFICACOES_CSV:
        try:
            with open(caminho, encoding=enc) as f:
                amostra = f.read(20000)
            sep = max(";,\t|", key=amostra.count)
            try:
                return pd.read_csv(caminho, header=None, dtype=str, sep=sep, encoding=enc,
                                   keep_default_na=False)
            except pd.errors.ParserError:   # linhas com nº de campos diferente
                return pd.read_csv(caminho, header=None, dtype=str, sep=sep, encoding=enc,
                                   keep_default_na=False, engine="python", on_bad_lines="skip")
        except UnicodeDecodeError as e:
            ultimo = e
    raise ultimo


def ler_abas(caminho: Path):
    """Gera (nome_da_aba, DataFrame bruto sem cabeçalho, tudo como texto)."""
    if caminho.suffix.lower() == ".csv":
        yield "(csv)", ler_csv(caminho)
        return
    xl = pd.ExcelFile(caminho)
    for nome in xl.sheet_names:
        yield nome, xl.parse(nome, header=None, dtype=str)


# --------------------------------------------------------------------------
# Tratamento de cada aba
# --------------------------------------------------------------------------
def achar_cabecalho(bruto: pd.DataFrame):
    for i in range(min(len(bruto), LINHAS_PROCURAR_CABECALHO)):
        reconhecidas = {chave(v) for v in bruto.iloc[i].tolist() if isinstance(v, str)} & set(MAPA_PADRAO)
        if len(reconhecidas) >= MIN_COLUNAS_RECONHECIDAS:
            return i
    return None


def nomear_colunas(valores):
    """Nomes finais: padrão quando reconhecido; senão o texto original em maiúsculas."""
    nomes, usados = [], {}
    for j, v in enumerate(valores):
        txt = v.strip() if isinstance(v, str) else ""
        nome = MAPA_PADRAO.get(chave(txt)) or (re.sub(r"\s+", " ", txt).upper() if txt else f"SEM_NOME_{j + 1}")
        usados[nome] = usados.get(nome, 0) + 1
        nomes.append(nome if usados[nome] == 1 else f"{nome}_{usados[nome]}")
    return nomes


def contar_nao_vazias(df: pd.DataFrame) -> int:
    """Quantas linhas têm pelo menos uma célula com conteúdo (espaços não contam).
    Contagem independente do tratamento, usada na verificação."""
    if df is None or df.empty:
        return 0
    return int((df.fillna("").astype(str).apply(lambda s: s.str.strip()) != "").any(axis=1).sum())


def assinatura(df: pd.DataFrame) -> tuple:
    """Impressão digital do CONTEÚDO de uma aba (colunas, nº de linhas e valores, em ordem),
    sem as colunas de origem. Duas abas com a mesma assinatura são cópias uma da outra."""
    dados = df.drop(columns=[COL_LINHA, COL_ARQUIVO, COL_ABA])
    h = pd.util.hash_pandas_object(dados.astype(str), index=False).to_numpy()
    return (tuple(dados.columns), len(dados), hashlib.md5(h.tobytes()).hexdigest())


def novo_info(arquivo: str, aba: str, situacao: str = "", ignorados: int = 0) -> dict:
    return {"ARQUIVO": arquivo, "ABA": aba, "SITUACAO": situacao, "CABECALHO_NA_LINHA": "", "LINHAS_LIDAS": 0,
            "REMOVIDAS": 0, "INCLUIDAS": 0, "COLUNAS_NAO_RECONHECIDAS": "", "COLUNAS_PADRAO_AUSENTES": "",
            "REGISTROS_ORIGEM": 0, "CAB_REPETIDO": 0, "REGISTROS_IGNORADOS": ignorados}


def tratar_aba(bruto: pd.DataFrame, arquivo: str, aba: str):
    """Retorna (DataFrame tratado ou None, dicionário de informações para o resumo)."""
    info = novo_info(arquivo, aba)
    if bruto is None or bruto.dropna(how="all").empty:
        info["SITUACAO"] = "Ignorada: aba vazia"
        return None, info
    h = achar_cabecalho(bruto)
    if h is None:
        info["SITUACAO"] = f"Ignorada: cabeçalho não reconhecido (< {MIN_COLUNAS_RECONHECIDAS} colunas padrão)"
        info["REGISTROS_IGNORADOS"] = contar_nao_vazias(bruto)
        return None, info
    if {chave(COL_ARQUIVO), chave(COL_LINHA)} & {chave(v) for v in bruto.iloc[h].tolist() if isinstance(v, str)}:
        # saída de uma execução anterior desta rotina: ler de novo duplicaria tudo
        info["SITUACAO"] = "Ignorada: aba gerada por esta rotina (tem ARQUIVO_ORIGEM/LINHA_ORIGEM)"
        info["REGISTROS_IGNORADOS"] = contar_nao_vazias(bruto.iloc[h + 1:])
        return None, info
    info["REGISTROS_ORIGEM"] = contar_nao_vazias(bruto.iloc[h + 1:])   # "total do arquivo" (contagem independente)

    nomes = nomear_colunas(bruto.iloc[h].tolist())
    corpo = bruto.iloc[h + 1:].copy()
    corpo.columns = nomes
    corpo.insert(0, COL_LINHA, corpo.index + 1)      # nº da linha na planilha de origem
    corpo = corpo.fillna("")
    dados = [c for c in nomes]
    for c in dados:
        corpo[c] = corpo[c].astype(str).str.strip()
        if LIMPAR_HORA_ZERADA:
            corpo[c] = corpo[c].str.replace(r"\s00:00:00$", "", regex=True)
    info["CABECALHO_NA_LINHA"] = h + 1
    info["LINHAS_LIDAS"] = len(corpo)

    # colunas sem nome e totalmente vazias: descarta
    vazias = [c for c in dados if c.startswith("SEM_NOME_") and (corpo[c] == "").all()]
    corpo = corpo.drop(columns=vazias)
    dados = [c for c in dados if c not in vazias]

    # linhas totalmente vazias
    nao_vazia = (corpo[dados] != "").any(axis=1)
    # cabeçalhos repetidos no meio dos dados
    rep = pd.Series(False, index=corpo.index)
    if REMOVER_CABECALHO_REPETIDO:
        padrao = [c for c in dados if c in COLUNAS_PADRAO]
        iguais = sum(
            (corpo[c].str.lower().str.replace(r"[^a-z0-9]", "", regex=True) == chave(c)).astype(int)
            for c in padrao
        )
        rep = iguais >= max(2, len(padrao) // 2)
    info["CAB_REPETIDO"] = int((nao_vazia & rep).sum())
    corpo = corpo[nao_vazia & ~rep].copy()
    info["REMOVIDAS"] = info["LINHAS_LIDAS"] - len(corpo)

    corpo[COL_ARQUIVO], corpo[COL_ABA] = arquivo, aba
    info["INCLUIDAS"] = len(corpo)
    info["SITUACAO"] = "Incluída"
    info["COLUNAS_NAO_RECONHECIDAS"] = ", ".join(c for c in dados if c not in COLUNAS_PADRAO)
    info["COLUNAS_PADRAO_AUSENTES"] = ", ".join(c for c in COLUNAS_PADRAO if c not in dados)
    return corpo, info


# --------------------------------------------------------------------------
# Saída
# --------------------------------------------------------------------------
def montar_verificacao(resumo: pd.DataFrame, base: pd.DataFrame, identicas_por_arquivo) -> pd.DataFrame:
    """Confere, arquivo a arquivo: registros na origem - cabeçalhos repetidos - idênticas removidas
    deve ser igual ao que está na base unificada."""
    encontrado = base[COL_ARQUIVO].value_counts()
    linhas = []
    for arq, g in resumo.groupby("ARQUIVO", sort=False):
        inc = g[g.SITUACAO == "Incluída"]
        erro = g.SITUACAO.str.contains("erro ao abrir").any()
        origem, cab = int(inc.REGISTROS_ORIGEM.sum()), int(inc.CAB_REPETIDO.sum())
        ident = int(identicas_por_arquivo.get(arq, 0))
        esperado, enc = origem - cab - ident, int(encontrado.get(arq, 0))
        linhas.append({"ARQUIVO": arq, "ABAS_INCLUIDAS": len(inc), "REGISTROS_ORIGEM": origem,
                       "CAB_REPETIDO": cab, "IDENTICAS_REMOVIDAS": ident, "ESPERADO": esperado,
                       "ENCONTRADO": enc, "DIFERENCA": enc - esperado,
                       "SITUACAO": "Erro ao abrir" if erro else ("OK" if enc == esperado else "DIVERGE"),
                       "REGISTROS_IGNORADOS": int(g[g.SITUACAO != "Incluída"].REGISTROS_IGNORADOS.sum())})
    return pd.DataFrame(linhas)


def reler_e_conferir(saida: Path, verif: pd.DataFrame, total_base: int) -> bool:
    """Relê o ARQUIVO GERADO (não a memória) e confere a contagem por arquivo de origem."""
    from collections import Counter
    from openpyxl import load_workbook

    log("Verificando: relendo o arquivo gerado...")
    wb = load_workbook(saida, read_only=True)
    cont = Counter()
    for nome in wb.sheetnames:
        if nome != "Dados" and not re.fullmatch(r"Dados_\d+", nome):
            continue
        linhas = wb[nome].iter_rows(values_only=True)
        cab = list(next(linhas))
        i = cab.index(COL_ARQUIVO)
        for row in linhas:
            cont[row[i]] += 1
    wb.close()
    ok = sum(cont.values()) == total_base
    for r in verif.itertuples():
        if cont.get(r.ARQUIVO, 0) != r.ESPERADO:
            ok = False
            log(f"   DIVERGE no arquivo gravado: {r.ARQUIVO} (esperado {r.ESPERADO:,}, encontrado {cont.get(r.ARQUIVO, 0):,})")
    log(("VERIFICAÇÃO FINAL OK" if ok else "ATENÇÃO: VERIFICAÇÃO FINAL COM DIVERGÊNCIA")
        + f": o arquivo gerado tem {sum(cont.values()):,} linhas de dados (esperado {total_base:,})")
    return ok


def gravar(base: pd.DataFrame, resumo: pd.DataFrame, verif: pd.DataFrame, ok_geral: bool,
           saida: Path, segundos: float, n_arquivos: int):
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    azul = PatternFill("solid", fgColor="1F3864")
    branco = Font(bold=True, color="FFFFFF")
    log(f"Gravando {saida.name} ({len(base):,} linhas)...")
    with pd.ExcelWriter(saida, engine="openpyxl") as w:
        # ---- dados (divide em várias abas se passar do limite do Excel) ----
        partes = [base.iloc[i:i + LIMITE_LINHAS_EXCEL] for i in range(0, len(base), LIMITE_LINHAS_EXCEL)]
        for k, parte in enumerate(partes, 1):
            nome = "Dados" if k == 1 else f"Dados_{k}"
            parte.to_excel(w, sheet_name=nome, index=False)
            ws = w.sheets[nome]
            for c in ws[1]:
                c.fill, c.font = azul, branco
                c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = f"A1:{get_column_letter(parte.shape[1])}{len(parte) + 1}"
            for i, col in enumerate(parte.columns, 1):
                ws.column_dimensions[get_column_letter(i)].width = (
                    60 if col == "DESC" else 28 if col in ("DESC_SETOR", COL_ARQUIVO, COL_ABA) else 14)

        # ---- resumo ----
        wb = w.book
        # "Dados" continua sendo a 1ª aba (o duplicatas_excel.py lê a 1ª aba por padrão);
        # o arquivo apenas abre já posicionado no Resumo.
        ws = wb.create_sheet("Resumo_juncao")
        for outra in wb.worksheets:
            outra.sheet_view.tabSelected = False
        wb.active = wb.index(ws)
        ws.sheet_view.tabSelected = True
        ws.sheet_view.showGridLines = False
        incl = resumo[resumo.SITUACAO == "Incluída"]
        ign = resumo[resumo.SITUACAO != "Incluída"]
        ws["A1"] = "Junção de arquivos e abas"
        ws["A1"].font = Font(size=16, bold=True, color="1F3864")
        ws["A2"] = f"Saída: {saida.name}   |   tempo: {segundos / 60:.1f} min"
        ws["A2"].font = Font(italic=True, color="595959")
        cartoes = [("Arquivos lidos", n_arquivos), ("Abas incluídas", len(incl)),
                   ("Linhas na base unificada", len(base)), ("Abas ignoradas", len(ign))]
        for k, (rot, val) in enumerate(cartoes):
            col = 1 + 2 * k
            L1, L2 = get_column_letter(col), get_column_letter(col + 1)
            ws.merge_cells(f"{L1}4:{L2}4"); ws.merge_cells(f"{L1}5:{L2}5")
            ws[f"{L1}4"], ws[f"{L1}5"] = rot, val
            ws[f"{L1}4"].font = Font(size=9, color="FFFFFF")
            ws[f"{L1}5"].font = Font(size=20, bold=True, color="FFFFFF")
            ws[f"{L1}5"].number_format = "#,##0"
            cor = "C00000" if (k == 3 and val) else "1F3864"
            for lin in (4, 5):
                for cc in (L1, L2):
                    ws[f"{cc}{lin}"].fill = PatternFill("solid", fgColor=cor)
                ws[f"{L1}{lin}"].alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[5].height = 34
        banner = ("Verificação OK: a soma dos registros de cada arquivo confere com o total da base unificada."
                  if ok_geral else
                  "ATENÇÃO: a soma dos registros dos arquivos NÃO confere com a base unificada. Veja a aba Verificacao.")
        ws["A6"] = banner
        ws["A6"].font = Font(bold=True, color="2E7D32" if ok_geral else "C00000")

        cab = ["Arquivo", "Aba", "Situação", "Cabeçalho na linha", "Linhas lidas",
               "Removidas (vazias/cab. repetido)", "Linhas incluídas", "Colunas não reconhecidas",
               "Colunas padrão ausentes"]
        lin = 8
        ws.cell(lin, 1, "Detalhamento por arquivo e aba").font = Font(bold=True, size=12)
        lin += 1
        for j, h in enumerate(cab, 1):
            c = ws.cell(lin, j, h)
            c.fill, c.font = azul, branco
            c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        ini = lin + 1
        for r in resumo.itertuples():
            lin += 1
            vals = [r.ARQUIVO, r.ABA, r.SITUACAO, r.CABECALHO_NA_LINHA, r.LINHAS_LIDAS, r.REMOVIDAS,
                    r.INCLUIDAS, r.COLUNAS_NAO_RECONHECIDAS, r.COLUNAS_PADRAO_AUSENTES]
            for j, v in enumerate(vals, 1):
                c = ws.cell(lin, j, v)
                if j in (5, 6, 7):
                    c.number_format = "#,##0"
            if r.SITUACAO != "Incluída":
                for j in range(1, 10):
                    ws.cell(lin, j).fill = PatternFill("solid", fgColor="F8CBAD")
        lin += 1
        ws.cell(lin, 1, "TOTAL")
        for j in (5, 6, 7):
            L = get_column_letter(j)
            ws.cell(lin, j, f"=SUM({L}{ini}:{L}{lin - 1})").number_format = "#,##0"
        for j in range(1, 10):
            ws.cell(lin, j).font = Font(bold=True)
            ws.cell(lin, j).border = Border(top=Side(style="thin"))
        lin += 2
        for t in ("Cada linha da aba Dados traz ARQUIVO_ORIGEM, ABA_ORIGEM e LINHA_ORIGEM (linha na planilha de origem).",
                  "Nenhuma duplicata foi removida (salvo se REMOVER_LINHAS_IDENTICAS = True); analise-as com o duplicatas_excel.py.",
                  "Abas ignoradas aparecem em vermelho com o motivo; confira se alguma deveria ter entrado."):
            ws.cell(lin, 1, t).font = Font(color="595959")
            lin += 1
        for letra, larg in zip("ABCDEFGHI", (34, 20, 40, 14, 14, 18, 14, 34, 34)):
            ws.column_dimensions[letra].width = larg
        ws.row_dimensions[9].height = 32

        # ---------- aba de verificação ----------
        wv = wb.create_sheet("Verificacao")
        wv.sheet_view.showGridLines = False
        wv["A1"] = "Verificação: soma dos registros por arquivo x total da base unificada"
        wv["A1"].font = Font(size=14, bold=True, color="1F3864")
        wv["A2"] = ("Esperado = registros na origem - cabeçalhos repetidos - linhas idênticas removidas. "
                    "Encontrado = linhas dessa origem na aba Dados.")
        wv["A2"].font = Font(italic=True, color="595959")
        wv["A3"] = banner
        wv["A3"].font = Font(bold=True, size=12, color="2E7D32" if ok_geral else "C00000")
        cabv = ["Arquivo", "Abas incluídas", "Registros na origem", "(-) Cabeçalhos repetidos",
                "(-) Idênticas removidas", "Esperado na base", "Encontrado na base", "Diferença",
                "Situação", "Em abas ignoradas (fora da conta)"]
        for j, h in enumerate(cabv, 1):
            c = wv.cell(5, j, h)
            c.fill, c.font = azul, branco
            c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        wv.row_dimensions[5].height = 34
        ini_v = 6
        for k, r in enumerate(verif.itertuples()):
            L = ini_v + k
            wv.cell(L, 1, r.ARQUIVO); wv.cell(L, 2, r.ABAS_INCLUIDAS); wv.cell(L, 3, r.REGISTROS_ORIGEM)
            wv.cell(L, 4, r.CAB_REPETIDO); wv.cell(L, 5, r.IDENTICAS_REMOVIDAS)
            wv.cell(L, 6, f"=C{L}-D{L}-E{L}"); wv.cell(L, 7, r.ENCONTRADO)
            wv.cell(L, 8, f"=G{L}-F{L}")
            wv.cell(L, 9, r.SITUACAO if r.SITUACAO == "Erro ao abrir" else f'=IF(H{L}=0,"OK","DIVERGE")')
            wv.cell(L, 10, r.REGISTROS_IGNORADOS)
            for j in (2, 3, 4, 5, 6, 7, 8, 10):
                wv.cell(L, j).number_format = "#,##0"
            wv.cell(L, 9).alignment = Alignment(horizontal="center")
        fim_v = ini_v + len(verif) - 1
        tot = fim_v + 1
        wv.cell(tot, 1, "TOTAL")
        for j in (2, 3, 4, 5, 6, 7, 8, 10):
            Lc = get_column_letter(j)
            wv.cell(tot, j, f"=SUM({Lc}{ini_v}:{Lc}{fim_v})").number_format = "#,##0"
        wv.cell(tot, 9, f'=IF(AND(H{tot}=0,COUNTIF(I{ini_v}:I{fim_v},"OK")=ROWS(I{ini_v}:I{fim_v})),"OK","DIVERGE")')
        wv.cell(tot, 9).alignment = Alignment(horizontal="center")
        for j in range(1, 11):
            wv.cell(tot, j).font = Font(bold=True)
            wv.cell(tot, j).border = Border(top=Side(style="thin"))
        wv.cell(tot + 2, 1, "Total de linhas de dados gravadas na base unificada (aba Dados)")
        wv.cell(tot + 2, 7, len(base)).number_format = "#,##0"
        wv.cell(tot + 3, 1, "A soma por arquivo confere com o total da base?")
        wv.cell(tot + 3, 7, f'=IF(G{tot}=G{tot + 2},"SIM","NÃO")')
        for L in (tot + 2, tot + 3):
            wv.cell(L, 1).font = Font(bold=True)
            wv.cell(L, 7).font = Font(bold=True)
            wv.cell(L, 7).alignment = Alignment(horizontal="center")
        wv.cell(tot + 5, 1, "Abas ignoradas ficam fora da conta; veja a coluna J e o motivo na aba Resumo_juncao.").font = Font(color="595959")
        rng = f"A{ini_v}:J{tot}"
        wv.conditional_formatting.add(rng, FormulaRule(formula=[f'OR($I{ini_v}="DIVERGE",$I{ini_v}="Erro ao abrir")'],
                                                       fill=PatternFill("solid", bgColor="F8CBAD")))
        for letra, larg in zip("ABCDEFGHIJ", (36, 12, 16, 16, 16, 16, 16, 12, 16, 22)):
            wv.column_dimensions[letra].width = larg
        for outra in wb.worksheets:
            outra.sheet_view.tabSelected = (outra.title == "Resumo_juncao")
    log(f"Pronto: {saida}")


# --------------------------------------------------------------------------
def main():
    global SUBPASTAS
    ap = argparse.ArgumentParser(description="Junta vários arquivos Excel/CSV (todas as abas) em uma planilha.")
    ap.add_argument("pasta", nargs="?", default=PASTA, help="pasta com os arquivos (padrão do código: %(default)s)")
    ap.add_argument("--saida", default=SAIDA, help="arquivo de saída (padrão do código: %(default)s)")
    ap.add_argument("--subpastas", action=argparse.BooleanOptionalAction, default=SUBPASTAS,
                    help="ler subpastas (padrão do código: %(default)s)")
    ap.add_argument("--remover-identicas", action=argparse.BooleanOptionalAction, default=REMOVER_LINHAS_IDENTICAS,
                    help="remover linhas 100%% idênticas (padrão do código: %(default)s)")
    args = ap.parse_args()

    SUBPASTAS = args.subpastas
    pasta = Path(args.pasta)
    if not pasta.is_dir():
        sys.exit(f"Pasta não encontrada: {pasta}\nAjuste PASTA no início do script ou passe o caminho na linha de comando.")
    saida = Path(args.saida)
    if not saida.is_absolute() and saida.parent == Path("."):
        saida = pasta / saida.name

    t0 = time.time()
    arquivos = listar_arquivos(pasta, saida)
    if not arquivos:
        sys.exit(f"Nenhum arquivo {EXTENSOES} encontrado em {pasta}")
    log(f"{len(arquivos)} arquivo(s) encontrado(s)")

    quadros, resumo, vistas = [], [], {}
    for caminho in arquivos:
        rel = str(caminho.relative_to(pasta)) if caminho.is_relative_to(pasta) else caminho.name
        try:
            for aba, bruto in ler_abas(caminho):
                if aba.lower() in (x.lower() for x in ABAS_IGNORAR):
                    resumo.append(novo_info(rel, aba, "Ignorada: aba na lista ABAS_IGNORAR",
                                            ignorados=contar_nao_vazias(bruto)))
                    continue
                df, info = tratar_aba(bruto, rel, aba)
                if df is not None and IGNORAR_CONTEUDO_IDENTICO:
                    sig = assinatura(df)
                    if sig in vistas:      # cópia exata de outra aba/arquivo já lido
                        info.update(SITUACAO=f"Ignorada: conteúdo idêntico a {vistas[sig]} (cópia)",
                                    REGISTROS_IGNORADOS=len(df), REGISTROS_ORIGEM=0, CAB_REPETIDO=0,
                                    INCLUIDAS=0, REMOVIDAS=0)
                        df = None
                    else:
                        vistas[sig] = f"{rel} [{aba}]"
                resumo.append(info)
                if df is not None:
                    quadros.append(df)
                log(f"   {rel} [{aba}]: {info['SITUACAO']}" + (f" ({info['INCLUIDAS']:,} linhas)" if df is not None else ""))
        except Exception as e:   # arquivo corrompido, protegido por senha, falta de xlrd etc.
            msg = f"{type(e).__name__}: {e}"
            if "xlrd" in msg:
                msg += "  -> instale com: py -m pip install xlrd"
            resumo.append(novo_info(rel, "", f"Ignorada: erro ao abrir ({msg[:150]})"))
            log(f"   {rel}: ERRO - {msg}")

    if not quadros:
        sys.exit("Nenhuma aba com dados reconhecidos. Veja COLUNAS_PADRAO e MIN_COLUNAS_RECONHECIDAS no início do script.")

    log("Unindo...")
    base = pd.concat(quadros, ignore_index=True, sort=False).fillna("")
    extras = [c for c in base.columns if c not in COLUNAS_PADRAO and c not in (COL_LINHA, COL_ARQUIVO, COL_ABA)]
    ordem = [c for c in COLUNAS_PADRAO if c in base.columns] + extras + [COL_ARQUIVO, COL_ABA, COL_LINHA]
    base = base[ordem]

    # texto começando com "=" viraria fórmula no Excel (ex.: linha separadora "=====");
    # um espaço na frente evita isso sem perder o conteúdo
    n_formula = 0
    for c in base.columns:
        if c == COL_LINHA:
            continue
        m = base[c].astype(str).str.startswith("=")
        if m.any():
            base.loc[m, c] = " " + base.loc[m, c].astype(str)
            n_formula += int(m.sum())
    if n_formula:
        log(f"   aviso: {n_formula:,} células começavam com '=' e receberam um espaço na frente para não virarem fórmula")

    antes_por_arquivo = base[COL_ARQUIVO].value_counts()
    if args.remover_identicas:
        antes = len(base)
        base = base.drop_duplicates(subset=[c for c in ordem if c not in (COL_ARQUIVO, COL_ABA, COL_LINHA)], keep="first")
        log(f"   {antes - len(base):,} linhas 100% idênticas removidas")
    identicas_por_arquivo = (antes_por_arquivo - base[COL_ARQUIVO].value_counts()).fillna(antes_por_arquivo)

    resumo = pd.DataFrame(resumo)
    verif = montar_verificacao(resumo, base, identicas_por_arquivo)
    ok_geral = bool((verif.SITUACAO == "OK").all()) and int(verif.ENCONTRADO.sum()) == len(base)
    log(("VERIFICAÇÃO OK" if ok_geral else "ATENÇÃO: VERIFICAÇÃO COM DIVERGÊNCIA")
        + f": soma dos arquivos = {int(verif.ESPERADO.sum()):,} | base unificada = {len(base):,}")
    for r in verif[verif.SITUACAO != "OK"].itertuples():
        log(f"   {r.SITUACAO}: {r.ARQUIVO} (esperado {r.ESPERADO:,}, encontrado {r.ENCONTRADO:,})")
    gravar(base, resumo, verif, ok_geral, saida, time.time() - t0, len(arquivos))

    if RELER_ARQUIVO_GERADO:
        ok_final = reler_e_conferir(saida, verif, len(base))
        ok_geral = ok_geral and ok_final
    if not ok_geral:
        sys.exit(1)


if __name__ == "__main__":
    main()
