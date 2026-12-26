"""
app.py — AvaliaPro • NBR 14.653 (Versão Beta Funcional v1.0)
Web App completo para Engenharia de Avaliações (CAIXA / SisReN / SisDEA).
"""
import io
import os
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import streamlit as st

from leitor_kml_pgv import (
    carregar_kml_ibge,
    consultar_ponto_kml,
    carregar_pgv_rio,
    consultar_pgv,
    distancia_haversine_m,
)
from motor_estatistico import rodar_simulacao_cientifica
from exportador_excel import exportar_planilha_vencedora
from integracao_ia import extrair_imovel_de_pdf_e_fotos


st.set_page_config(
    page_title="AvaliaPro • NBR 14.653 (SisReN / SisDEA)",
    page_icon="🏛️",
    layout="wide",
)

# --- CSS leve e profissional ---
st.markdown(
    .block-container { padding-top: 3.8rem; padding-bottom: 2rem; }
.stMetric { border: 1px solid rgba(148, 163, 184, 0.35); border-radius: 8px; padding: 10px 14px; }
    .block-container { padding-top: 1.4rem; padding-bottom: 2rem; }
    .stMetric { background: #f8fafc; border: 1px solid #e2e8f0; border-radius: 8px; padding: 10px 14px; }
    </style>
    """,
    unsafe_allow_html=True,
)

# --- Helper: Ler Planilha-Mãe (com cabeçalho na linha 4 ou linha 1) ---
def ler_planilha_mae(uploaded_file, sheet_name=None):
    xls = pd.ExcelFile(uploaded_file)
    aba = sheet_name if (sheet_name and sheet_name in xls.sheet_names) else xls.sheet_names[0]
    df_test = pd.read_excel(xls, sheet_name=aba, nrows=6, header=None)
    # Detecta automaticamente em qual linha está o cabeçalho ("ID" ou "Cidade" ou "Área")
    hdr_row = 0
    for r_idx in range(min(5, len(df_test))):
        row_vals = [str(x).upper() for x in df_test.iloc[r_idx].tolist()]
        if any("CIDADE" in v or "ENDERE" in v or "VALOR UNIT" in v for v in row_vals):
            hdr_row = r_idx
            break
    df = pd.read_excel(xls, sheet_name=aba, skiprows=hdr_row)
    df.columns = [str(c).replace("\n", " ").strip() for c in df.columns]
    # Remove linhas completamente vazias
    df = df.dropna(how="all").reset_index(drop=True)
    # Calcula Valor Unitário se a coluna veio vazia por fórmula não avaliada
    col_vt = next((c for c in df.columns if "VALOR TOTAL" in c.upper()), None)
    col_vu = next((c for c in df.columns if "VALOR UNIT" in c.upper()), None)
    col_area = next((c for c in df.columns if "ÁREA PRIVATIVA" in c.upper() or "AREA PRIVATIVA" in c.upper() or "ÁREA TERRENO" in c.upper()), None)
    if col_vu and col_vt and col_area:
        vu_num = pd.to_numeric(df[col_vu], errors="coerce")
        vt_num = pd.to_numeric(df[col_vt], errors="coerce")
        ar_num = pd.to_numeric(df[col_area], errors="coerce")
        df[col_vu] = vu_num.fillna(vt_num / ar_num.replace(0, np.nan))
    # Mantém apenas linhas que tenham Valor Unitário ou Endereço preenchido
    if col_vu:
        df = df[df[col_vu].notna()].reset_index(drop=True)
    return df, xls.sheet_names, aba


# ==============================================================================
# BARRA LATERAL (CONFIGURAÇÕES GLOBAIS + PADRÕES CAIXA)
# ==============================================================================
with st.sidebar:
    st.title("🏛️ AvaliaPro Beta")
    st.caption("Engenharia de Avaliações • ABNT NBR 14.653-2")

    modo_software = st.radio(
        "Software Alvo (Simulação e Exportação)",
        ["SisReN", "SisDEA"],
        horizontal=True,
        help="Ajusta transformações permitidas, diagnósticos em destaque e formato da planilha exportada.",
    )

    st.divider()
    secret_key = st.secrets.get("GEMINI_API_KEY", "") if hasattr(st, "secrets") else ""
    api_key = st.text_input(
        "🔑 Chave API Gemini (AI Studio)",
        value=secret_key or os.environ.get("GEMINI_API_KEY", ""),
        type="password",
        help="Usada apenas para ler PDFs de laudos, fotos e anúncios. Os cálculos estatísticos rodam em Python puro (custo zero).",
    )

    st.divider()
    with st.expander("📖 Consultar Padrões e Escalas (CAIXA / NBR)", expanded=False):
        st.markdown(
            """
            **Padrão de Acabamento (1 a 7 — Coletânea CAIXA)**
            - `1` Mínimo | `2` Baixo | `3` Normal/Baixo
            - `4` Normal | `5` Normal/Alto | `6` Alto | `7` Luxo

            **Estado de Conservação (1 a 6 — Coletânea CAIXA)**
            - `1` Demolição | `2` Ruim | `3` Reparos Importantes
            - `4` Reparos Simples | `5` Bom | `6` Novo / Reformado

            **Setor Urbano (1 a 5)**
            - `1` Baixo → `3` Médio Consolidado → `5` Alto Padrão

            **Varanda:** `0` Sem | `1` Comum | `2` Gourmet  
            **Infra Lazer:** `1` Sem | `2` Básica | `3` Básica + Piscina  
            **Oferta/Transação:** `0` Oferta | `1` Transação  
            **Regra Elevador:** `>4 pav. (MG)` ou `>5 pav. (RJ)` ⇒ `Elevador = 1`
            """
        )

# ==============================================================================
# ABAS PRINCIPAIS
# ==============================================================================
tab1, tab2, tab3, tab4 = st.tabs([
    "📊 1. Painel de Cálculo (NBR 14.653)",
    "🗺️ 2. KML IBGE & PGV (Enriquecimento)",
    "📂 3. Importar Laudos PDF & SisReN",
    "🔎 4. Extrator de Anúncios (IA)",
])

# ==============================================================================
# ABA 1 — PAINEL DE CÁLCULO
# ==============================================================================
with tab1:
    st.subheader(f"Motor Estatístico Científico — Modo {modo_software}")

    col_up1, col_up2 = st.columns([2, 1])
    with col_up1:
        arq_mae = st.file_uploader(
            "1) Suba a Planilha-Mãe (.xlsx)",
            type=["xlsx"],
            key="mae_calc",
        )
    with col_up2:
        tipologia_calc = st.selectbox("Tipologia", ["Apto", "Casa", "Lote", "Comercial"])

    if arq_mae is not None:
        df_base, abas, aba_usada = ler_planilha_mae(arq_mae, sheet_name=tipologia_calc if tipologia_calc in pd.ExcelFile(arq_mae).sheet_names else None)
        st.success(f"Base carregada ({aba_usada}): **{len(df_base)} amostras** válidas.")

        # Detecta coluna Valor Unitário e colunas numéricas candidatas
        col_vu = next((c for c in df_base.columns if "VALOR UNIT" in c.upper()), None)
        if not col_vu:
            st.error("Não encontrei a coluna 'Valor Unitário' na planilha.")
        else:
            # Filtro opcional de bairro (Camada 1 -> Camada 2)
            col_bairro = next((c for c in df_base.columns if c.upper() == "BAIRRO"), None)
            df_trab = df_base.copy()
            if col_bairro:
                bairros_disp = sorted(df_base[col_bairro].dropna().astype(str).unique().tolist())
                bairros_sel = st.multiselect(
                    "Filtrar Bairros (deixe vazio para usar todos da Zona/Planilha)",
                    options=bairros_disp,
                    default=[],
                )
                if bairros_sel:
                    df_trab = df_base[df_base[col_bairro].astype(str).isin(bairros_sel)].copy()
                    st.info(f"Filtro de bairro ativo: {len(df_trab)} amostras selecionadas.")

            # Identifica colunas numéricas candidatas (exclui ID, Lat, Lon, Valor Total, Valor Unitário)
            ignorar_keys = ("ID", "LATITUDE", "LONGITUDE", "VALOR TOTAL", "VALOR UNIT", "DATA")
            vars_candidatas = []
            for c in df_trab.columns:
                if any(k in c.upper() for k in ignorar_keys):
                    continue
                s_num = pd.to_numeric(df_trab[c], errors="coerce")
                if s_num.notna().sum() >= 3 and s_num.nunique() >= 2:
                    vars_candidatas.append(c)

            st.markdown("#### 2) Seleção de Variáveis Independentes")
            default_vars = [c for c in vars_candidatas if any(k in c.upper() for k in ("ÁREA PRIVATIVA TOTAL", "PADRÃO ACAB. UNIDADE", "PGV"))][:2]
            if not default_vars:
                default_vars = vars_candidatas[:2]

            vars_sel = st.multiselect(
                "Escolha as variáveis que entrarão no modelo (o robô valida micronumerosidade, FIV e significância ≤ 30%):",
                options=vars_candidatas,
                default=default_vars,
            )

            # Entrada do Avaliando
            st.markdown("#### 3) Dados do Imóvel Avaliando")
            modo_av = st.radio(
                "Como informar o Avaliando?",
                ["Preenchimento Manual", "Extrair de Laudo Rascunho (PDF + Fotos via IA)"],
                horizontal=True,
            )

            av_valores = {}
            if modo_av == "Extrair de Laudo Rascunho (PDF + Fotos via IA)":
                c_pdf, c_ft = st.columns(2)
                pdf_av = c_pdf.file_uploader("Laudo Rascunho (PDF)", type=["pdf"], key="pdf_av")
                fotos_av = c_ft.file_uploader("Fotos do Imóvel (opcional)", type=["jpg", "jpeg", "png"], accept_multiple_files=True, key="ft_av")
                if st.button("🤖 Ler Laudo Rascunho com Gemini"):
                    if not api_key:
                        st.warning("Informe sua Chave API do Gemini na barra lateral.")
                    elif not pdf_av and not fotos_av:
                        st.warning("Envie o PDF ou ao menos uma foto.")
                    else:
                        with st.spinner("Extraindo atributos do avaliando..."):
                            ft_list = [(f.read(), f.type) for f in (fotos_av or [])]
                            dados_ia = extrair_imovel_de_pdf_e_fotos(
                                api_key=api_key,
                                pdf_bytes=pdf_av.read() if pdf_av else None,
                                fotos_bytes=ft_list,
                            )
                            st.session_state["av_ia"] = dados_ia
                            st.json(dados_ia)

            cols_av = st.columns(min(4, max(1, len(vars_sel) + 1)))
            area_av_val = cols_av[0].number_input("Área Principal Avaliando (m²)", min_value=1.0, value=70.0, step=1.0)
            av_valores["AREA_PRINCIPAL"] = area_av_val
            for idx_v, v in enumerate(vars_sel):
                med_v = float(pd.to_numeric(df_trab[v], errors="coerce").median())
                av_valores[v] = cols_av[(idx_v + 1) % len(cols_av)].number_input(
                    f"{v}",
                    value=round(med_v, 2),
                    key=f"av_in_{v}",
                )

            c_val1, c_val2 = st.columns(2)
            val_compra_venda = c_val1.number_input("Valor Compra & Venda (R$ — opcional p/ prévia ±15%)", min_value=0.0, value=0.0, step=10000.0)
            val_financiado = c_val2.number_input("Valor Proposto a Financiar (R$ — opcional)", min_value=0.0, value=0.0, step=10000.0)

            st.divider()
            if st.button("🚀 Rodar Simulação Científica (Python / NBR 14.653-2)", type="primary", use_container_width=True):
                if not vars_sel:
                    st.error("Selecione ao menos 1 variável independente.")
                else:
                    with st.spinner("Testando transformações, AICc, FIV, Shapiro-Wilk, Breusch-Pagan, Cook e Moran's I..."):
                        res = rodar_simulacao_cientifica(
                            df_base=df_trab,
                            vars_x=vars_sel,
                            col_y=col_vu,
                            avaliando=av_valores,
                            modo=modo_software,
                        )
                    st.session_state["ultimo_resultado"] = res
                    st.session_state["ultimo_col_y"] = col_vu

            if "ultimo_resultado" in st.session_state:
                res = st.session_state["ultimo_resultado"]
                if not res["sucesso"]:
                    if res["erro"] == "MICRONUMEROSIDADE":
                        m = res["micro"]
                        st.error(
                            f"🚫 **Gatilho de Micronumerosidade (NBR 14.653-2):** "
                            f"Restaram apenas **n = {m['n_valido']}** amostras completas para **k = {m['k']}** variáveis "
                            f"(mínimo normativo: **3×(k+1) = {m['n_min_g1']}**)."
                        )
                        if m["var_gargalo"]:
                            st.warning(
                                f"💡 **Variável gargalo:** `{m['var_gargalo']}` está em branco em "
                                f"**{m['faltantes_por_var'][m['var_gargalo']]}** linha(s). "
                                f"Desative-a acima ou complete os dados em rosa claro na Planilha-Mãe."
                            )
                    else:
                        st.error("Não foi possível ajustar um modelo válido com esta combinação.")
                else:
                    venc = res["vencedor"]
                    diag = res["diagnosticos"]
                    av_p = res["avaliando_pred"]

                    if res.get("nota_interacao"):
                        st.info(res["nota_interacao"])

                    # KPIs Principais
                    k1, k2, k3, k4, k5 = st.columns(5)
                    k1.metric("R² (Modelo)", f"{venc['r2']:.4f}", f"Orig: {venc['r2_orig']:.4f}")
                    k2.metric("AICc (Akaike)", f"{venc['aicc']:.2f}", f"R² aj: {venc['r2_adj']:.4f}")
                    k3.metric("Sig. Máxima", f"{venc['max_sig_pct']:.2f}%", diag["g_reg"])
                    k4.metric("FIV Máximo", f"{diag['max_vif']:.2f}", "OK < 5" if diag["max_vif"] < 5 else "Atenção")
                    k5.metric("Amostra (n)", f"{res['micro']['n_valido']}", diag["g_dados"])

                    if av_p:
                        st.markdown("### 🎯 Resultado para o Imóvel Avaliando")
                        a1, a2, a3, a4 = st.columns(4)
                        a1.metric("Valor Unitário (Mediana)", f"R$ {av_p['vu_mediana']:,.2f}/m²")
                        a2.metric("Valor Total (Mediana)", f"R$ {av_p['valor_total_mediana']:,.2f}" if av_p["valor_total_mediana"] else "—")
                        a3.metric("Amplitude IC 80%", f"{av_p['amplitude_ic80_pct']:.2f}%", av_p["grau_precisao"])
                        a4.metric("Campo de Arbítrio (±15%)", f"R$ {av_p['arbitrio_inf']:,.0f} – {av_p['arbitrio_sup']:,.0f}")

                        if val_compra_venda > 0 and av_p["valor_total_mediana"]:
                            desvio_pct = ((val_compra_venda - av_p["valor_total_mediana"]) / av_p["valor_total_mediana"]) * 100.0
                            if abs(desvio_pct) <= 15:
                                st.success(f"✅ **Aderência Compra & Venda:** Dentro da faixa ({desvio_pct:+.1f}% vs. modelo).")
                            elif abs(desvio_pct) <= 25:
                                st.warning(f"⚠️ **Aderência Compra & Venda:** Levemente fora ({desvio_pct:+.1f}% vs. modelo).")
                            else:
                                st.error(f"🚨 **Aderência Compra & Venda:** Completamente fora ({desvio_pct:+.1f}% vs. modelo).")

                        if av_p["extrapolacoes"]:
                            st.warning("⚠️ **Alerta de Extrapolação:** " + " | ".join(av_p["extrapolacoes"]))

                    # Tabela de Coeficientes e Transformações
                    st.markdown("### 📐 Equação Vencedora e Coeficientes")
                    eq_rows = []
                    for v in res["vars_ativas"]:
                        eq_rows.append({
                            "Variável": v,
                            "Transformação": venc["transf_x"][v],
                            "Coeficiente (β)": round(float(venc["model"].params[v]), 6),
                            "Significância (%)": round(venc["pvals_pct"][v], 2),
                            "FIV / VIF": venc["vifs"][v],
                        })
                    st.dataframe(pd.DataFrame(eq_rows), use_container_width=True, hide_index=True)
                    st.caption(f"Variável Dependente: **{venc['transf_y']}** | Intercepto (β₀): **{float(venc['model'].params['const']):.6f}**")

                    # Semáforo Econométrico
                    st.markdown("### 🚦 Painel Semáforo — Pressupostos de Gauss-Markov & Espacial")
                    s1, s2, s3, s4 = st.columns(4)
                    s1.metric("Shapiro-Wilk (Normalidade)", f"p = {diag['shapiro_p']}", "Aprovado" if (diag["shapiro_p"] or 0) > 0.05 else "Atenção")
                    s2.metric("Breusch-Pagan (Homoced.)", f"p = {diag['bp_p']}", "Aprovado" if (diag["bp_p"] or 1) > 0.05 else "Atenção")
                    s3.metric("Durbin-Watson", f"{diag['durbin_watson']}", "OK (1.5–2.5)" if 1.5 <= diag["durbin_watson"] <= 2.5 else "Verificar")
                    if diag.get("moran"):
                        s4.metric("Moran's I (Espacial)", f"I = {diag['moran']['I']}", f"p = {diag['moran']['p_value']}")
                    else:
                        s4.metric("Moran's I (Espacial)", "N/D", "Sem Lat/Lon")

                    # Gráficos
                    g1, g2 = st.columns(2)
                    with g1:
                        fig1, ax1 = plt.subplots(figsize=(5.5, 3.6))
                        ax1.scatter(venc["y_raw"], venc["y_pred_orig"], alpha=0.85, color="#1F4E78")
                        mn = min(venc["y_raw"].min(), venc["y_pred_orig"].min())
                        mx = max(venc["y_raw"].max(), venc["y_pred_orig"].max())
                        ax1.plot([mn, mx], [mn, mx], "--", color="#B91C1C", linewidth=1.2)
                        ax1.set_title("Observado vs. Estimado (R$/m²)")
                        ax1.set_xlabel("Observado (R$/m²)")
                        ax1.set_ylabel("Estimado (R$/m²)")
                        ax1.grid(alpha=0.25)
                        st.pyplot(fig1)
                        plt.close(fig1)

                    with g2:
                        fig2, ax2 = plt.subplots(figsize=(5.5, 3.6))
                        x_idx = np.arange(1, len(diag["resid_stud"]) + 1)
                        ax2.scatter(x_idx, diag["resid_stud"], alpha=0.85, color="#2E5B4E")
                        ax2.axhline(2.0, color="#B91C1C", linestyle="--", linewidth=1)
                        ax2.axhline(-2.0, color="#B91C1C", linestyle="--", linewidth=1)
                        ax2.axhline(0.0, color="#64748B", linewidth=0.8)
                        ax2.set_title("Resíduos Studentizados (Limite ±2σ)")
                        ax2.set_xlabel("Amostra")
                        ax2.set_ylabel("Resíduo Studentizado")
                        ax2.grid(alpha=0.25)
                        st.pyplot(fig2)
                        plt.close(fig2)

                    # Defesa Acadêmica Incontestável
                    st.markdown("### 🎓 Defesa Técnica e Acadêmica (Pronta para o Laudo CAIXA)")
                    st.text_area("Copie e cole na justificativa metodológica do seu laudo:", value=res["defesa_texto"], height=260)

                    # Botão de Exportação
                    xlsx_bytes = exportar_planilha_vencedora(res, st.session_state["ultimo_col_y"])
                    st.download_button(
                        label=f"⬇️ Baixar Planilha do Cálculo Vencedor (Modo {modo_software})",
                        data=xlsx_bytes,
                        file_name=f"Calculo_Vencedor_{modo_software}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary",
                    )

# ==============================================================================
# ABA 2 — KML IBGE & PGV (ENRIQUECIMENTO AUTOMÁTICO)
# ==============================================================================
with tab2:
    st.subheader("Enriquecimento Automático com KML do IBGE e PGV Municipal")
    st.caption("Suporta automaticamente Padrão A (Censo 2022 com furos) e Padrão B (QGIS / Ipatinga).")

    c_k1, c_k2, c_k3 = st.columns(3)
    arq_kml = c_k1.file_uploader("Arquivo KML do IBGE (.kml)", type=["kml"])
    arq_pgv = c_k2.file_uploader("Planilha PGV Municipal (.xlsx — opcional)", type=["xlsx"])
    arq_plan_enr = c_k3.file_uploader("Planilha-Mãe para Enriquecer (.xlsx)", type=["xlsx"], key="enr_mae")

    st.markdown("##### Polo Valorizante (opcional — calcula distância automática em metros)")
    cp1, cp2 = st.columns(2)
    polo_lat = cp1.number_input("Latitude do Polo (padrão MG — editável)", value=-19.932000, format="%.6f")
    polo_lon = cp2.number_input("Longitude do Polo (padrão MG — editável)", value=-43.938000, format="%.6f")

    if st.button("⚡ Cruzar KML + PGV + Distância ao Polo", type="primary"):
        if not arq_plan_enr:
            st.warning("Envie a Planilha-Mãe para enriquecer.")
        else:
            df_e, _, aba_e = ler_planilha_mae(arq_plan_enr)
            setores = None
            if arq_kml:
                with st.spinner("Lendo polígonos do KML..."):
                    setores, fmt = carregar_kml_ibge(arq_kml)
                    st.success(f"KML carregado: **{len(setores)} setores** | Formato: **{fmt}**")
            df_pgv = None
            if arq_pgv:
                with st.spinner("Lendo tabela PGV..."):
                    df_pgv = carregar_pgv_rio(arq_pgv)
                    st.success(f"PGV carregada: **{len(df_pgv)} trechos de logradouros**.")

            col_lat = next((c for c in df_e.columns if "LATITUDE" in c.upper()), None)
            col_lon = next((c for c in df_e.columns if "LONGITUDE" in c.upper()), None)
            col_end = next((c for c in df_e.columns if "ENDERE" in c.upper()), None)
            col_bai = next((c for c in df_e.columns if c.upper() == "BAIRRO"), None)

            rendas, setores_cod, pgvs, dists = [], [], [], []
            for _, row in df_e.iterrows():
                lat = pd.to_numeric(row[col_lat], errors="coerce") if col_lat else np.nan
                lon = pd.to_numeric(row[col_lon], errors="coerce") if col_lon else np.nan
                if setores and pd.notna(lat) and pd.notna(lon):
                    s_hit = consultar_ponto_kml(float(lat), float(lon), setores)
                    rendas.append(s_hit["renda_media"] if s_hit else None)
                    setores_cod.append(s_hit["cd_setor"] if s_hit else "")
                else:
                    rendas.append(None)
                    setores_cod.append("")

                if df_pgv is not None and col_end:
                    p_hit = consultar_pgv(df_pgv, str(row[col_end]), str(row[col_bai]) if col_bai else "")
                    pgvs.append(p_hit["valor"] if p_hit else None)
                else:
                    pgvs.append(None)

                if pd.notna(lat) and pd.notna(lon):
                    dists.append(distancia_haversine_m(float(lat), float(lon), polo_lat, polo_lon))
                else:
                    dists.append(None)

            if setores:
                df_e["Renda_IBGE_KML_Auto"] = rendas
                df_e["CD_Setor_IBGE_Auto"] = setores_cod
            if df_pgv is not None:
                df_e["PGV_Prefeitura_Auto"] = pgvs
            df_e["Dist_Polo_Valoriz_m_Auto"] = dists

            st.dataframe(df_e.head(20), use_container_width=True)
            buf_out = io.BytesIO()
            df_e.to_excel(buf_out, index=False)
            st.download_button(
                "⬇️ Baixar Planilha Enriquecida (.xlsx)",
                data=buf_out.getvalue(),
                file_name="Planilha_Mae_Enriquecida.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )

# ==============================================================================
# ABA 3 — IMPORTAÇÃO EM LOTE (LAUDOS PDF + ASSISTENTE SISREN)
# ==============================================================================
with tab3:
    st.subheader("Importação em Lote de Laudos Prontos (PDF)")
    pdfs_lote = st.file_uploader(
        "Arraste vários laudos prontos em PDF (1 linha extraída por laudo — imóvel principal avaliado)",
        type=["pdf"],
        accept_multiple_files=True,
    )
    if st.button("🤖 Processar Lote de PDFs com Gemini", type="primary"):
        if not api_key:
            st.warning("Informe sua Chave API do Gemini na barra lateral.")
        elif not pdfs_lote:
            st.warning("Selecione ao menos um arquivo PDF.")
        else:
            registros = []
            prog = st.progress(0)
            for idx_p, pdf_f in enumerate(pdfs_lote):
                try:
                    d = extrair_imovel_de_pdf_e_fotos(api_key=api_key, pdf_bytes=pdf_f.read())
                    d["arquivo_origem"] = pdf_f.name
                    d["origem_dado"] = "Laudo Próprio"
                    registros.append(d)
                except Exception as exc:
                    registros.append({"arquivo_origem": pdf_f.name, "observacoes": f"Erro: {exc}"})
                prog.progress((idx_p + 1) / len(pdfs_lote))

            df_lote = pd.DataFrame(registros)
            st.success(f"{len(df_lote)} laudo(s) processado(s)!")
            st.dataframe(df_lote, use_container_width=True)
            buf_l = io.BytesIO()
            df_lote.to_excel(buf_l, index=False)
            st.download_button(
                "⬇️ Baixar Tabela Consolidada de Laudos (.xlsx)",
                data=buf_l.getvalue(),
                file_name="Laudos_Extraidos_Planilha_Mae.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )

    st.divider()
    st.subheader("Assistente 'Importar do SisReN' (Colagem sem Cabeçalho)")
    st.caption("Selecione a tabela inteira no SisReN, dê Ctrl+C e cole abaixo. O robô limpa formatos e permite nomear cada coluna.")
    texto_sisren = st.text_area("Cole aqui o bloco copiado do SisReN:", height=140)
    if texto_sisren.strip():
        try:
            df_raw = pd.read_csv(io.StringIO(texto_sisren.strip()), sep="\t", header=None, decimal=",")
            st.write(f"Detectadas **{df_raw.shape[0]} linhas** e **{df_raw.shape[1]} colunas**.")
            nomes_cols = []
            opcoes_padrao = [
                "Área Privativa (m²)", "Área Terreno (m²)", "Padrão Acab. Unidade", "Estado Conserv. Unidade",
                "Setor Urbano (1-5)", "Renda Média IBGE", "PGV Prefeitura", "Dormitórios", "Suítes",
                "Vagas Total", "Varanda (0-2)", "Andar", "Elevador (0/1)", "Infra Lazer (1-3)",
                "Idade Aparente", "Oferta/Transação (0/1)", "Valor Unitário (R$/m²)", "Outra / Ignorar"
            ]
            cols_map_ui = st.columns(min(4, df_raw.shape[1]))
            for ci in range(df_raw.shape[1]):
                default_idx = opcoes_padrao.index("Valor Unitário (R$/m²)") if ci == df_raw.shape[1] - 1 else min(ci, len(opcoes_padrao) - 1)
                escolha = cols_map_ui[ci % len(cols_map_ui)].selectbox(
                    f"Coluna {ci + 1}", opcoes_padrao, index=default_idx, key=f"sis_col_{ci}"
                )
                nomes_cols.append(escolha)
            df_raw.columns = nomes_cols
            st.dataframe(df_raw.head(10), use_container_width=True)
            buf_s = io.BytesIO()
            df_raw.to_excel(buf_s, index=False)
            st.download_button(
                "⬇️ Baixar Tabela Higienizada do SisReN (.xlsx)",
                data=buf_s.getvalue(),
                file_name="Importado_SisReN_Higienizado.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
        except Exception as e:
            st.error(f"Não consegui interpretar o bloco colado: {e}")

# ==============================================================================
# ABA 4 — EXTRATOR DE ANÚNCIOS WEB (TEXTO + FOTOS VIA IA)
# ==============================================================================
with tab4:
    st.subheader("Extrator Inteligente de Anúncios (Texto + Fotos)")
    st.caption("Cole o texto completo do anúncio e suba as fotos. O robô aplica a trava de rua, a regra de elevador (MG/RJ) e estima padrão/conservação.")

    txt_anuncio = st.text_area("Cole aqui o texto/descrição do anúncio e o link:", height=160)
    fotos_an = st.file_uploader("Fotos do anúncio (para estimativa de Padrão 1-7 e Conservação 1-6)", type=["jpg", "jpeg", "png"], accept_multiple_files=True)

    if st.button("✨ Estruturar Anúncio para Planilha-Mãe", type="primary"):
        if not api_key:
            st.warning("Informe sua Chave API do Gemini na barra lateral.")
        elif not txt_anuncio.strip():
            st.warning("Cole o texto do anúncio.")
        else:
            with st.spinner("Analisando anúncio e fotos com visão computacional..."):
                ft_list = [(f.read(), f.type) for f in (fotos_an or [])]
                dado = extrair_imovel_de_pdf_e_fotos(api_key=api_key, texto_extra=txt_anuncio, fotos_bytes=ft_list)
            if not dado.get("endereco"):
                st.error("🚫 **Trava de Endereço acionada:** Não foi possível confirmar o nome da rua. Anúncio descartado conforme diretriz CAIXA.")
            else:
                st.success("✅ Endereço confirmado! Linha estruturada pronta para a Planilha-Mãe:")
                st.dataframe(pd.DataFrame([dado]), use_container_width=True)
