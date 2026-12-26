"""
exportador_excel.py
Exporta a Planilha do Cálculo Vencedor no formato exato escolhido:
  - Modo SisReN: apenas amostras válidas e variáveis ativas + Valor Unitário na ÚLTIMA coluna.
  - Modo SisDEA: inclui metadados de tipo de variável (Quantitativa/Dicotômica/Proxy/Dependente)
    compatíveis com importação no SisDEA / SisDEA WEB.
"""
import io
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


def _tipo_var_sisdea(nome: str, series) -> str:
    n_up = nome.upper()
    if "VALOR UNIT" in n_up:
        return "Dependente"
    if any(k in n_up for k in ("RENDA", "PGV", "SETOR")):
        return "Proxy"
    uniq = series.dropna().nunique()
    if uniq <= 2:
        return "Dicotômica"
    if any(k in n_up for k in ("PADR", "CONSERV", "LAZER", "VARANDA", "TOPOGRAF")):
        return "Qualitativa"
    return "Quantitativa"


def exportar_planilha_vencedora(resultado: dict, col_y: str) -> bytes:
    """Retorna bytes de um arquivo .xlsx pronto para download."""
    df_val = resultado["df_valido"]
    vars_ativas = resultado["vars_ativas"]
    modo = resultado["modo"]
    vencedor = resultado["vencedor"]
    diag = resultado["diagnosticos"]

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"Calculo_{modo}"
    ws.views.sheetView[0].showGridLines = True

    thin = Side(border_style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    sub_fill = PatternFill(start_color="EDF2F7", end_color="EDF2F7", fill_type="solid")
    vu_fill = PatternFill(start_color="7F4F24", end_color="7F4F24", fill_type="solid")
    zebra_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")

    font_hdr = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    font_sub = Font(name="Calibri", size=9, italic=True, color="334155")
    font_data = Font(name="Calibri", size=10, color="1E293B")

    # Garante Valor Unitário sempre na ÚLTIMA coluna
    cols_export = list(vars_ativas) + [col_y]
    # Inclui ID/Endereço apenas no Modo SisDEA (SisReN cola direto só colunas numéricas)
    if modo == "SisDEA":
        id_cols = [c for c in df_val.columns if any(k in c.upper() for k in ("ENDERE", "BAIRRO"))][:2]
        cols_export = id_cols + cols_export

    start_data_row = 2
    # Cabeçalho
    ws.row_dimensions[1].height = 28
    for ci, col in enumerate(cols_export, 1):
        c = ws.cell(row=1, column=ci, value=col.replace("\n", " "))
        c.font = font_hdr
        c.fill = vu_fill if col == col_y else hdr_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border
        ws.column_dimensions[get_column_letter(ci)].width = max(16, min(32, len(col) + 4))

    if modo == "SisDEA":
        start_data_row = 3
        ws.row_dimensions[2].height = 20
        for ci, col in enumerate(cols_export, 1):
            tipo = "Texto" if col not in vars_ativas and col != col_y else _tipo_var_sisdea(col, df_val[col])
            c = ws.cell(row=2, column=ci, value=tipo)
            c.font = font_sub
            c.fill = sub_fill
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = border

    # Dados
    for ri, (_, row) in enumerate(df_val.iterrows()):
        r_excel = start_data_row + ri
        ws.row_dimensions[r_excel].height = 20
        for ci, col in enumerate(cols_export, 1):
            val = row[col]
            c = ws.cell(row=r_excel, column=ci, value=float(val) if col in vars_ativas or col == col_y else str(val))
            c.font = font_data
            c.border = border
            if col == col_y:
                c.number_format = '#,##0.00'
                c.alignment = Alignment(horizontal="right", vertical="center")
            elif col in vars_ativas:
                c.number_format = '#,##0.00'
                c.alignment = Alignment(horizontal="right", vertical="center")
            else:
                c.alignment = Alignment(horizontal="left", vertical="center")
            if ri % 2 == 1:
                c.fill = zebra_fill

    # Aba 2: Resumo Estatístico + Defesa Acadêmica
    ws2 = wb.create_sheet(title="Defesa_Tecnica_NBR14653")
    ws2["A1"] = f"RELATÓRIO ECONOMÉTRICO — MODO {modo.upper()}"
    ws2["A1"].font = Font(name="Calibri", size=13, bold=True, color="1E293B")

    metrics = [
        ("Transformação Dependente (Y)", vencedor["transf_y"]),
        ("R² (Escala do Modelo)", round(vencedor["r2"], 4)),
        ("R² Ajustado", round(vencedor["r2_adj"], 4)),
        ("R² (Escala Original)", round(vencedor["r2_orig"], 4)),
        ("Critério AICc (Akaike Corrigido)", vencedor["aicc"]),
        ("F de Snedecor (p-valor %)", f"{vencedor['f_stat']:.2f} ({vencedor['f_pval_pct']:.4f}%)"),
        ("Significância Máxima dos Regressores (%)", round(vencedor["max_sig_pct"], 2)),
        ("FIV / VIF Máximo (Multicolinearidade)", diag["max_vif"]),
        ("Shapiro-Wilk p-valor (Normalidade)", diag["shapiro_p"]),
        ("Breusch-Pagan p-valor (Homocedasticidade)", diag["bp_p"]),
        ("Durbin-Watson (Autocorrelação)", diag["durbin_watson"]),
    ]
    for idx_m, (k_txt, v_txt) in enumerate(metrics, start=3):
        c1 = ws2.cell(row=idx_m, column=1, value=k_txt)
        c2 = ws2.cell(row=idx_m, column=2, value=v_txt)
        c1.font = Font(name="Calibri", size=10, bold=True)
        c2.font = Font(name="Calibri", size=10)
        c1.border = border
        c2.border = border

    ws2["A16"] = "TEXTO DE DEFESA TÉCNICA (COPIAR E COLAR NO LAUDO)"
    ws2["A16"].font = Font(name="Calibri", size=11, bold=True, color="1F4E78")
    ws2.merge_cells("A17:D36")
    c_def = ws2["A17"]
    c_def.value = resultado["defesa_texto"]
    c_def.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
    c_def.font = Font(name="Calibri", size=10)

    ws2.column_dimensions["A"].width = 44
    ws2.column_dimensions["B"].width = 28
    ws2.column_dimensions["C"].width = 24
    ws2.column_dimensions["D"].width = 24

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()
