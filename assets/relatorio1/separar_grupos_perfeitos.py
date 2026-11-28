#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Separa, da planilha gerada por duplicatas_excel.py, os grupos em que TODOS os
registros têm SCORE perfeito (100 = cópia exata). Grava um arquivo novo; a
planilha de resultados não é alterada.

Uso:  py separar_grupos_perfeitos.py
   ou py separar_grupos_perfeitos.py outro_arquivo.xlsx
(instalação, se faltar:  py -m pip install pandas openpyxl)
"""
import sys
from pathlib import Path

import pandas as pd

# --------------------------------------------------------------------------
# CONFIGURAÇÃO
# --------------------------------------------------------------------------
ARQUIVO = "base_unificada_duplicatas.xlsx"   # resultado do duplicatas_excel.py
ABA = "Possiveis_Duplicatas"                  # aba com os registros e os grupos
SAIDA = None                                  # None = <nome>_grupos_perfeitos.xlsx ao lado do arquivo
SCORE_PERFEITO = 100                          # SCORE que conta como perfeito
SN_AUTOMATICO = r"^S/?N"                      # SN automático, gerado pelo sistema (só para o resumo); None desliga
# --------------------------------------------------------------------------


def main():
    caminho = Path(sys.argv[1] if len(sys.argv) > 1 else ARQUIVO)
    if not caminho.exists():
        sys.exit(f"Arquivo não encontrado: {caminho}\nAjuste ARQUIVO no início do script.")
    print(f"Lendo {caminho.name}...", flush=True)
    d = pd.read_excel(caminho, sheet_name=ABA, dtype=str)
    for c in ("ID_GRUPO", "SCORE", "LINHA_EXCEL"):
        if c not in d.columns:
            sys.exit(f"Coluna {c} não encontrada na aba {ABA}. Colunas: {list(d.columns)}")
    d["_score"] = pd.to_numeric(d["SCORE"], errors="coerce")
    d["_linha"] = pd.to_numeric(d["LINHA_EXCEL"], errors="coerce")

    perfeito = d["_score"] >= SCORE_PERFEITO
    todos = perfeito.groupby(d["ID_GRUPO"]).transform("all")
    sel = d[todos].sort_values(["ID_GRUPO", "_linha"]).copy()

    n_grupos = sel["ID_GRUPO"].nunique()
    n_reg = len(sel)
    print(f"{n_grupos:,} grupos com todos os registros em SCORE {SCORE_PERFEITO} ({n_reg:,} registros)")

    # ---- resumo ----
    tam = sel.groupby("ID_GRUPO").size()
    faixas = tam.clip(upper=5).map(lambda x: str(x) if x < 5 else "5 ou mais")
    por_tam = (pd.DataFrame({"Registros por grupo": faixas, "g": 1, "r": tam})
               .groupby("Registros por grupo").agg(Grupos=("g", "sum"), Registros=("r", "sum"))
               .reindex(["2", "3", "4", "5 ou mais"]).fillna(0).astype(int).reset_index())
    por_tam.loc[len(por_tam)] = ["TOTAL", int(por_tam.Grupos.sum()), int(por_tam.Registros.sum())]

    linhas_sn = None
    if SN_AUTOMATICO and "SN" in sel.columns:
        sem = sel["SN"].fillna("").str.strip().str.upper().str.match(SN_AUTOMATICO)
        so_sn = sem.groupby(sel["ID_GRUPO"]).all()
        nomes = {True: "Todos os SN são automáticos (S/N)", False: "Algum SN é manual"}
        linhas_sn = (pd.DataFrame({"Tipo de SN no grupo": so_sn.map(nomes), "g": 1, "r": tam})
                     .groupby("Tipo de SN no grupo").agg(Grupos=("g", "sum"), Registros=("r", "sum"))
                     .reset_index())
        linhas_sn.loc[len(linhas_sn)] = ["TOTAL", int(linhas_sn.Grupos.sum()), int(linhas_sn.Registros.sum())]

    saida = Path(SAIDA) if SAIDA else caminho.with_name(caminho.stem + "_grupos_perfeitos.xlsx")
    sel = sel.drop(columns=["_score", "_linha"])
    print(f"Gravando {saida.name}...", flush=True)

    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    azul = PatternFill("solid", fgColor="1F3864")
    branco = Font(bold=True, color="FFFFFF")
    cinza = PatternFill("solid", fgColor="D9E2F3")      # grupos alternados
    branco_f = PatternFill("solid", fgColor="FFFFFF")
    with pd.ExcelWriter(saida, engine="openpyxl") as w:
        # ---- Resumo ----
        wb = w.book
        ws = wb.create_sheet("Resumo")
        ws["A1"] = f"Grupos em que todos os registros têm SCORE {SCORE_PERFEITO}"
        ws["A1"].font = Font(bold=True, size=14)
        ws["A2"] = f"Origem: {caminho.name}"
        ws["A4"], ws["B4"] = "Grupos", n_grupos
        ws["A5"], ws["B5"] = "Registros nesses grupos", n_reg
        ws["A6"], ws["B6"] = "Registros a manter (1 por grupo)", n_grupos
        ws["A7"], ws["B7"] = "Registros excedentes (se forem duplicatas)", n_reg - n_grupos
        for r in range(4, 8):
            ws[f"A{r}"].font = Font(bold=True)
            ws[f"B{r}"].number_format = "#,##0"
        linha = 9
        for titulo, tab in (("Por tamanho do grupo", por_tam), ("Por tipo de SN", linhas_sn)):
            if tab is None:
                continue
            ws.cell(linha, 1, titulo).font = Font(bold=True)
            linha += 1
            for j, nome in enumerate(tab.columns, 1):
                c = ws.cell(linha, j, nome)
                c.fill, c.font = azul, branco
                c.alignment = Alignment(horizontal="center")
            for _, row in tab.iterrows():
                linha += 1
                for j, v in enumerate(row, 1):
                    c = ws.cell(linha, j, v if j == 1 else int(v))
                    if j > 1:
                        c.number_format = "#,##0"
                    if row.iloc[0] == "TOTAL":
                        c.font = Font(bold=True)
            linha += 2
        ws.cell(linha, 1, "Atenção: SCORE perfeito em todos os registros indica cópias exatas; "
                          "confira uma amostra antes de eliminar. Em grupos formados só por S/N, "
                          "cada registro tem numeração própria e pode ser um item físico distinto.")
        ws.column_dimensions["A"].width = 46
        ws.column_dimensions["B"].width = 14
        ws.column_dimensions["C"].width = 14

        # ---- Dados ----
        sel.to_excel(w, sheet_name="Grupos_score_100", index=False)
        wd = w.sheets["Grupos_score_100"]
        for c in wd[1]:
            c.fill, c.font = azul, branco
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        wd.freeze_panes = "C2"
        wd.auto_filter.ref = f"A1:{get_column_letter(sel.shape[1])}{len(sel) + 1}"
        for i, col in enumerate(sel.columns, 1):
            larg = 14
            if col == "MOTIVO":
                larg = 30
            if col.upper().startswith("DESC") and col != "DESC_SETOR" and "%" not in col:
                larg = 60
            if col == "DESC_SETOR":
                larg = 28
            wd.column_dimensions[get_column_letter(i)].width = larg
        # Cada grupo: cor própria alternada + linha escura acima do primeiro registro.
        # Sem linhas de grade, para que só a divisão entre grupos apareça.
        wd.sheet_view.showGridLines = False
        linha_grupo = Border(top=Side(style="medium", color="1F3864"))
        alterna, anterior = False, None
        for r, g in enumerate(sel["ID_GRUPO"], 2):
            novo = g != anterior
            if novo:
                alterna, anterior = not alterna, g
            for c in wd[r]:
                c.fill = cinza if alterna else branco_f
                if novo:
                    c.border = linha_grupo
        wb.active = 0
        if "Sheet" in wb.sheetnames:
            del wb["Sheet"]
        wb.move_sheet("Resumo", offset=-wb.index(wb["Resumo"]))
    print("Pronto.")


if __name__ == "__main__":
    main()
