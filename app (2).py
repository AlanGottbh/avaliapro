"""
app.py — AvaliaPro v2.0 • Fluxo Guiado NBR 14.653 (SisReN / SisDEA)
Interface passo a passo intuitiva para Engenharia de Avaliações (CAIXA).
"""
import io
import os
import json
import urllib.parse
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

# Suporte opcional ao Google Drive (não quebra o app se as libs não estiverem instaladas)
try:
    from google.oauth2 import service_account
    from googleapiclient.discovery import build
    from googleapiclient.http import MediaIoBaseDownload, MediaIoBaseUpload
    DRIVE_LIBS_OK = True
except Exception:
    DRIVE_LIBS_OK = False


st.set_page_config(
    page_title="AvaliaPro • NBR 14.653 (SisReN / SisDEA)",
    page_icon="🏛️",
    layout="wide",
)

# --- CSS limpo e moderno ---
st.markdown(
    """
    <style>
    .block-container { padding-top: 3.2rem; padding-bottom: 2.5rem; max-width: 1200px; }
    .stMetric { border: 1px solid rgba(148, 163, 184, 0.35); border-radius: 10px; padding: 10px 14px; }
    .hero-box {
        border: 1px solid rgba(148, 163, 184, 0.35);
        border-radius: 14px;
        padding: 2rem;
        text-align: center;
        margin-top: 1rem;
        margin-bottom: 1.5rem;
    }
    .step-pill {
        display: inline-block;
        padding: 6px 12px;
        border-radius: 20px;
        font-size: 0.85rem;
        font-weight: 600;
        margin-right: 6px;
        margin-bottom: 6px;
        border: 1px solid rgba(148, 163, 184, 0.35);
    }
    .step-active {
        background-color: #1F4E78;
        color: #FFFFFF;
        border-color: #1F4E78;
    }
    .step-done {
        background-color: rgba(34, 197, 94, 0.18);
        border-color: rgba(34, 197, 94, 0.55);
    }
    </style>
    """,
    unsafe_allow_html=True,
)


# ==============================================================================
# CONSTANTES E HELPERS
# ==============================================================================
COLUNAS_ID_SISREN = ["Endereço", "Complemento", "Bairro", "Informante", "Telefone"]
PASTA_DRIVE_PADRAO = "AvaliaPro_Bases"

ESCALAS_CAIXA_DESC = {
    "PADRAO": {
        1: "Mínimo", 2: "Baixo", 3: "Normal/Baixo", 4: "Normal",
        5: "Normal/Alto", 6: "Alto", 7: "Luxo",
    },
    "CONSERV": {
        1: "Demolição", 2: "Ruim", 3: "Reparos Importantes",
        4: "Reparos Simples", 5: "Bom", 6: "Novo / Reformado",
    },
    "SETOR": {
        1: "Baixo", 2: "Médio-Baixo", 3: "Médio Consolidado",
        4: "Médio-Alto", 5: "Alto Padrão",
    },
    "VARANDA": {0: "Sem varanda", 1: "Comum", 2: "Gourmet"},
    "LAZER": {1: "Sem lazer", 2: "Básica", 3: "Básica + Piscina"},
    "ELEVADOR": {0: "Sem elevador", 1: "Com elevador"},
    "OFERTA": {0: "Oferta", 1: "Transação"},
}

IGNORA_COLUNAS_VAR = (
    "ID", "DADO", "ENDERE", "COMPLEMENTO", "BAIRRO", "INFORMANTE", "TELEFONE",
    "FONE", "CONTATO", "LINK", "ORIGEM", "FONTE", "OBSERVA", "ARQUIVO", "CIDADE",
    "LATITUDE", "LONGITUDE", "VALOR TOTAL", "VALOR UNIT", "DATA", "CD_SETOR",
)


def _normalizar_num_ptbr(serie):
    """Converte strings numéricas no padrão PT-BR (ex: '3.002,78') para float."""
    if pd.api.types.is_numeric_dtype(serie):
        return pd.to_numeric(serie, errors="coerce")
    s = serie.astype(str).str.strip()
    tem_virg = s.str.contains(",", na=False)
    s_clean = s.where(~tem_virg, s.str.replace(".", "", regex=False).str.replace(",", ".", regex=False))
    s_clean = s_clean.str.replace("R$", "", regex=False).str.replace(" ", "", regex=False)
    return pd.to_numeric(s_clean, errors="coerce")


def _fmt_coef_ptbr(val):
    sinal = "+" if val >= 0 else "-"
    return f"{sinal}{abs(val):.10g}".replace(".", ",")


def _fmt_val_ptbr(val):
    if abs(val - round(val)) < 1e-6:
        return str(int(round(val)))
    return f"{val:.2f}".replace(".", ",")


def _fmt_var_transf(nome_var, transf_str):
    t = str(transf_str).lower().strip()
    if "ln" in t or "log" in t:
        return f"ln ({nome_var})"
    if "1/x" in t or "invers" in t or "-1" in t:
        return f"(1 / {nome_var})"
    if "²" in t or "^2" in t or "**2" in t or "quadr" in t:
        return f"{nome_var}²"
    if "³" in t or "^3" in t or "**3" in t:
        return f"{nome_var}³"
    if "sqrt" in t or "raiz" in t or "0.5" in t or "0,5" in t or "½" in t:
        return f"√({nome_var})"
    return nome_var


def _explicar_indice_variavel(nome_var, valor):
    nome_up = nome_var.upper()
    val_fmt = _fmt_val_ptbr(valor)
    val_int = int(round(valor)) if abs(valor - round(valor)) < 1e-6 else None

    if ("ÁREA" in nome_up or "AREA" in nome_up) and "RELA" not in nome_up:
        return f"{nome_var} {val_fmt}m²"

    mapa_chaves = [
        ("PADR", "PADRAO"),
        ("CONSERV", "CONSERV"),
        ("SETOR", "SETOR"),
        ("VARANDA", "VARANDA"),
        ("LAZER", "LAZER"),
        ("ELEVADOR", "ELEVADOR"),
        ("OFERTA", "OFERTA"),
        ("TRANSA", "OFERTA"),
    ]
    for trecho, chave in mapa_chaves:
        if trecho in nome_up and val_int is not None and val_int in ESCALAS_CAIXA_DESC[chave]:
            desc = ESCALAS_CAIXA_DESC[chave][val_int]
            return f"{nome_var} {val_int} ({desc})"

    return f"{nome_var} {val_fmt}"


def gerar_equacao_laudo_caixa(venc, vars_ativas, av_valores, obs_extra=""):
    """Gera a equação no formato exato exigido para colagem no laudo CAIXA/SisReN."""
    params = venc["model"].params
    beta0 = float(params["const"])
    termos = [_fmt_coef_ptbr(beta0)]
    for v in vars_ativas:
        b = float(params[v])
        var_fmt = _fmt_var_transf(v, venc["transf_x"].get(v, "x"))
        termos.append(f"{_fmt_coef_ptbr(b)} * {var_fmt}")

    expr = " ".join(termos)
    ty = str(venc.get("transf_y", "y")).lower().strip()
    if "ln" in ty or "log" in ty:
        eq_str = f"Valor unitário = e^( {expr} )"
    elif "1/y" in ty or "invers" in ty or "-1" in ty:
        eq_str = f"Valor unitário = 1 / ( {expr} )"
    elif "sqrt" in ty or "raiz" in ty or "0.5" in ty or "0,5" in ty:
        eq_str = f"Valor unitário = ( {expr} )²"
    elif "²" in ty or "^2" in ty or "**2" in ty or "quadr" in ty:
        eq_str = f"Valor unitário = √( {expr} )"
    else:
        eq_str = f"Valor unitário = {expr}"

    partes_sendo = []
    for v in vars_ativas:
        if v in av_valores and av_valores[v] is not None:
            partes_sendo.append(_explicar_indice_variavel(v, float(av_valores[v])))

    sendo_str = f" Sendo {', '.join(partes_sendo)}." if partes_sendo else ""
    obs_clean = obs_extra.strip()
    if obs_clean:
        sendo_str += f" {obs_clean}"

    return f"{eq_str}{sendo_str}"


def gerar_excel_padrao_sisren(df_origem, vars_ativas, col_y):
    """Exporta planilha na ordem exata: Endereço, Complemento, Bairro, Informante, Telefone, Variáveis, Valor Unitário."""
    df_out = pd.DataFrame(index=df_origem.index)
    mapa_id = {
        "Endereço": ("ENDERE",),
        "Complemento": ("COMPLEMENTO",),
        "Bairro": ("BAIRRO",),
        "Informante": ("INFORMANTE", "FONTE", "IMOBILI"),
        "Telefone": ("TELEFONE", "FONE", "CONTATO"),
    }
    for col_alvo, chaves in mapa_id.items():
        col_achada = next((c for c in df_origem.columns if any(k in c.upper() for k in chaves)), None)
        df_out[col_alvo] = df_origem[col_achada].values if col_achada else ""

    for v in vars_ativas:
        if v in df_origem.columns:
            df_out[v] = _normalizar_num_ptbr(df_origem[v]).values
    if col_y in df_origem.columns:
        df_out[col_y] = _normalizar_num_ptbr(df_origem[col_y]).values

    cols_num = [v for v in vars_ativas if v in df_out.columns] + ([col_y] if col_y in df_out.columns else [])
    df_out = df_out.dropna(subset=cols_num).reset_index(drop=True)

    buf = io.BytesIO()
    df_out.to_excel(buf, index=False)
    return buf.getvalue()


def ler_planilha_mae(file_or_bytes, sheet_name=None):
    """Lê Excel detectando automaticamente a linha de cabeçalho e calculando Valor Unitário se necessário."""
    xls = pd.ExcelFile(file_or_bytes)
    aba = sheet_name if (sheet_name and sheet_name in xls.sheet_names) else xls.sheet_names[0]
    df_test = pd.read_excel(xls, sheet_name=aba, nrows=6, header=None)
    hdr_row = 0
    for r_idx in range(min(5, len(df_test))):
        row_vals = [str(x).upper() for x in df_test.iloc[r_idx].tolist()]
        if any("CIDADE" in v or "ENDERE" in v or "VALOR UNIT" in v for v in row_vals):
            hdr_row = r_idx
            break
    df = pd.read_excel(xls, sheet_name=aba, skiprows=hdr_row)
    df.columns = [str(c).replace("\n", " ").strip() for c in df.columns]
    df = df.dropna(how="all").reset_index(drop=True)

    col_vt = next((c for c in df.columns if "VALOR TOTAL" in c.upper()), None)
    col_vu = next((c for c in df.columns if "VALOR UNIT" in c.upper()), None)
    col_area = next(
        (c for c in df.columns if any(k in c.upper() for k in ("ÁREA PRIVATIVA", "AREA PRIVATIVA", "ÁREA TOTAL", "AREA TOTAL", "ÁREA TERRENO", "AREA TERRENO"))),
        None,
    )
    if col_vu and col_vt and col_area:
        vu_num = _normalizar_num_ptbr(df[col_vu])
        vt_num = _normalizar_num_ptbr(df[col_vt])
        ar_num = _normalizar_num_ptbr(df[col_area])
        df[col_vu] = vu_num.fillna(vt_num / ar_num.replace(0, np.nan))
    elif col_vu:
        df[col_vu] = _normalizar_num_ptbr(df[col_vu])

    if col_vu:
        df = df[df[col_vu].notna()].reset_index(drop=True)
    return df, xls.sheet_names, aba


def sugerir_valor_avaliando_por_coluna(col_name, df_trab, dados_ia):
    """Tenta preencher o campo do avaliando com dados extraídos do rascunho; cai na mediana se não achar."""
    c_up = col_name.upper()
    if isinstance(dados_ia, dict):
        mapa_ia = [
            (("ÁREA PRIV", "AREA PRIV", "ÁREA TOTAL", "AREA TOTAL", "ÁREA CONSTR", "AREA CONSTR"), ["area_privativa", "area_total", "area_construida", "area"]),
            (("ÁREA TERR", "AREA TERR"), ["area_terreno"]),
            (("PADR",), ["padrao_acabamento", "padrao"]),
            (("CONSERV",), ["estado_conservacao", "conservacao"]),
            (("SETOR",), ["setor_urbano", "setor"]),
            (("DORMIT", "QUARTO"), ["dormitorios", "quartos"]),
            (("SUÍT", "SUIT"), ["suites"]),
            (("VAGA",), ["vagas", "total_vagas"]),
            (("VARANDA",), ["varanda"]),
            (("ANDAR",), ["andar"]),
            (("ELEVADOR",), ["elevador"]),
            (("LAZER",), ["infra_lazer", "lazer"]),
            (("IDADE",), ["idade_aparente", "idade"]),
        ]
        for chaves_col, chaves_ia in mapa_ia:
            if any(k in c_up for k in chaves_col):
                for ki in chaves_ia:
                    val = dados_ia.get(ki)
                    if val is not None:
                        try:
                            return float(str(val).replace(",", "."))
                        except Exception:
                            pass
    med = pd.to_numeric(_normalizar_num_ptbr(df_trab[col_name]), errors="coerce").median()
    return round(float(med), 2) if pd.notna(med) else 0.0


# ==============================================================================
# CONECTOR GOOGLE DRIVE (OPCIONAL VIA SERVICE ACCOUNT NOS SECRETS)
# ==============================================================================
def obter_servico_drive():
    """Retorna cliente do Google Drive se configurado em st.secrets['GCP_SERVICE_ACCOUNT']."""
    if not DRIVE_LIBS_OK:
        return None, "Bibliotecas do Google Drive ainda não instaladas no requirements.txt."
    if not hasattr(st, "secrets") or "GCP_SERVICE_ACCOUNT" not in st.secrets:
        return None, "Credencial GCP_SERVICE_ACCOUNT não configurada nos Secrets do Streamlit."
    try:
        raw_info = st.secrets["GCP_SERVICE_ACCOUNT"]
        info = dict(raw_info) if not isinstance(raw_info, str) else json.loads(raw_info)
        creds = service_account.Credentials.from_service_account_info(
            info, scopes=["https://www.googleapis.com/auth/drive"]
        )
        service = build("drive", "v3", credentials=creds, cache_discovery=False)
        return service, None
    except Exception as exc:
        return None, f"Erro ao autenticar no Drive: {exc}"


def drive_garantir_pasta(service, nome_pasta=PASTA_DRIVE_PADRAO, parent_id=None):
    """Encontra ou cria automaticamente a pasta do AvaliaPro no Google Drive."""
    q = f"mimeType='application/vnd.google-apps.folder' and name='{nome_pasta}' and trashed=false"
    if parent_id:
        q += f" and '{parent_id}' in parents"
    resp = service.files().list(q=q, fields="files(id, name)", pageSize=10).execute()
    arquivos = resp.get("files", [])
    if arquivos:
        return arquivos[0]["id"], False
    meta = {"name": nome_pasta, "mimeType": "application/vnd.google-apps.folder"}
    if parent_id:
        meta["parents"] = [parent_id]
    pasta = service.files().create(body=meta, fields="id").execute()
    return pasta["id"], True


def drive_listar_planilhas(service, folder_id):
    q = f"'{folder_id}' in parents and trashed=false and (name contains '.xlsx' or mimeType='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')"
    resp = service.files().list(q=q, fields="files(id, name, modifiedTime)", orderBy="modifiedTime desc", pageSize=50).execute()
    return resp.get("files", [])


def drive_baixar_bytes(service, file_id):
    req = service.files().get_media(fileId=file_id)
    buf = io.BytesIO()
    downloader = MediaIoBaseDownload(buf, req)
    done = False
    while not done:
        _, done = downloader.next_chunk()
    buf.seek(0)
    return buf


def drive_salvar_planilha(service, folder_id, nome_arquivo, df_para_salvar):
    buf = io.BytesIO()
    df_para_salvar.to_excel(buf, index=False)
    buf.seek(0)
    media = MediaIoBaseUpload(
        buf,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        resumable=True,
    )
    # Verifica se já existe para atualizar em vez de duplicar
    q = f"'{folder_id}' in parents and name='{nome_arquivo}' and trashed=false"
    existentes = service.files().list(q=q, fields="files(id)").execute().get("files", [])
    if existentes:
        fid = existentes[0]["id"]
        service.files().update(fileId=fid, media_body=media).execute()
        return fid, "atualizada"
    meta = {"name": nome_arquivo, "parents": [folder_id]}
    criado = service.files().create(body=meta, media_body=media, fields="id").execute()
    return criado["id"], "criada"


# ==============================================================================
# ESTADO INICIAL DO WIZARD (FLUXO GUIADO)
# ==============================================================================
def inicializar_estado():
    defaults = {
        "etapa": 0,  # 0=Início, 1=Software, 2=Avaliando, 3=Pesquisa, 4=Variáveis, 5=Resultado
        "modo_software": "SisReN",
        "modo_avaliando": None,  # "rascunho" ou "manual"
        "avaliando_meta": {
            "cidade": "",
            "bairro": "",
            "tipologia": "Casa",
            "area_principal": 100.0,
            "valor_compra_venda": 0.0,
            "valor_financiado": 0.0,
            "obs_equacao": "",
        },
        "dados_rascunho_ia": {},
        "df_pesquisa": None,
        "origem_pesquisa": "",
        "vars_selecionadas": [],
        "av_valores_vars": {},
        "ultimo_resultado": None,
        "ultimo_col_y": None,
        "ultimo_df_trab": None,
    }
    for k, v in defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v


def resetar_novo_calculo():
    st.session_state["etapa"] = 1
    st.session_state["modo_avaliando"] = None
    st.session_state["dados_rascunho_ia"] = {}
    st.session_state["df_pesquisa"] = None
    st.session_state["origem_pesquisa"] = ""
    st.session_state["vars_selecionadas"] = []
    st.session_state["av_valores_vars"] = {}
    st.session_state["ultimo_resultado"] = None
    st.session_state["ultimo_col_y"] = None
    st.session_state["ultimo_df_trab"] = None


inicializar_estado()


# ==============================================================================
# BARRA LATERAL LIMPA (SUPORTE RÁPIDO)
# ==============================================================================
with st.sidebar:
    st.title("🏛️ AvaliaPro")
    st.caption("Fluxo Guiado • ABNT NBR 14.653-2")

    if st.button("➕ Novo Cálculo", type="primary", use_container_width=True):
        resetar_novo_calculo()
        st.rerun()

    st.divider()
    secret_key = st.secrets.get("GEMINI_API_KEY", "") if hasattr(st, "secrets") else ""
    api_key = st.text_input(
        "🔑 Chave API Gemini",
        value=secret_key or os.environ.get("GEMINI_API_KEY", ""),
        type="password",
        help="Usada para ler rascunhos em PDF, fotos e anúncios. Os cálculos estatísticos rodam em Python puro.",
    )

    if st.session_state["etapa"] > 0:
        st.caption(f"Software ativo: **{st.session_state['modo_software']}**")
        if st.session_state["df_pesquisa"] is not None:
            st.caption(f"Base carregada: **{len(st.session_state['df_pesquisa'])} amostras**")

    st.divider()
    with st.expander("📖 Escalas Oficiais (CAIXA / NBR)", expanded=False):
        st.markdown(
            """
            **Padrão de Acabamento (1 a 7)**
            - `1` Mínimo | `2` Baixo | `3` Normal/Baixo
            - `4` Normal | `5` Normal/Alto | `6` Alto | `7` Luxo

            **Estado de Conservação (1 a 6)**
            - `1` Demolição | `2` Ruim | `3` Reparos Importantes
            - `4` Reparos Simples | `5` Bom | `6` Novo / Reformado

            **Setor Urbano (1 a 5)**
            - `1` Baixo → `3` Médio Consolidado → `5` Alto Padrão

            **Varanda:** `0` Sem | `1` Comum | `2` Gourmet  
            **Infra Lazer:** `1` Sem | `2` Básica | `3` Básica + Piscina  
            **Oferta/Transação:** `0` Oferta | `1` Transação  
            **Elevador:** `>4 pav. (MG)` ou `>5 pav. (RJ)` ⇒ `1`
            """
        )


# ==============================================================================
# BARRA DE PROGRESSO NO TOPO (QUANDO EM CÁLCULO)
# ==============================================================================
def mostrar_stepper(etapa_atual):
    nomes = [
        (1, "1. Software"),
        (2, "2. Imóvel Avaliando"),
        (3, "3. Base de Pesquisa"),
        (4, "4. Variáveis"),
        (5, "5. Resultado & Laudo"),
    ]
    pills_html = ""
    for num, label in nomes:
        if num == etapa_atual:
            cls = "step-pill step-active"
        elif num < etapa_atual:
            cls = "step-pill step-done"
            label = f"✓ {label}"
        else:
            cls = "step-pill"
        pills_html += f'<span class="{cls}">{label}</span>'
    st.markdown(pills_html, unsafe_allow_html=True)
    st.progress(etapa_atual / 5.0)


# ==============================================================================
# ETAPA 0 — TELA INICIAL INTUITIVA
# ==============================================================================
if st.session_state["etapa"] == 0:
    st.markdown(
        """
        <div class="hero-box">
            <h1>🏛️ AvaliaPro — Engenharia de Avaliações</h1>
            <p style="font-size: 1.08rem; opacity: 0.85;">
                Fluxo passo a passo para modelos estatísticos na <b>ABNT NBR 14.653-2</b>,
                pronto para <b>SisReN</b>, <b>SisDEA</b> e laudos padrão <b>CAIXA</b>.
            </p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    c_l, c_mid, c_r = st.columns([1, 2, 1])
    with c_mid:
        if st.button("➕ NOVO CÁLCULO", type="primary", use_container_width=True):
            resetar_novo_calculo()
            st.rerun()

    st.markdown("##### Como funciona (5 passos simples):")
    p1, p2, p3, p4, p5 = st.columns(5)
    p1.info("**1. Software**\nEscolha SisReN ou SisDEA.")
    p2.info("**2. Avaliando**\nSuba o rascunho ou digite os dados.")
    p3.info("**3. Pesquisa**\nUse sua base, Drive, novos dados ou complete.")
    p4.info("**4. Variáveis**\nMarque as variáveis do modelo.")
    p5.info("**5. Laudo**\nCopie a equação pronta e baixe o Excel.")


# ==============================================================================
# ETAPA 1 — ESCOLHA DO SOFTWARE (EM DESTAQUE)
# ==============================================================================
elif st.session_state["etapa"] == 1:
    mostrar_stepper(1)
    st.header("Etapa 1 — Onde você vai rodar ou entregar este cálculo?")
    st.caption("Escolha o software alvo em destaque. Isso ajusta automaticamente as transformações, diagnósticos e o arquivo Excel exportado.")

    c1, c2 = st.columns(2)
    with c1:
        st.markdown("### 📊 Cálculo em SisReN")
        st.write("Padrão CAIXA com exportação na ordem exata: *Endereço, Complemento, Bairro, Informante, Telefone, Variáveis e Valor Unitário*.")
        if st.button("🚀 Escolher Cálculo em SisReN", type="primary", use_container_width=True):
            st.session_state["modo_software"] = "SisReN"
            st.session_state["etapa"] = 2
            st.rerun()

    with c2:
        st.markdown("### 📐 Cálculo em SisDEA")
        st.write("Exportação preparada para importação no SisDEA com tipos de variáveis, estatísticas completas e diagnósticos NBR 14.653.")
        if st.button("📐 Escolher Cálculo em SisDEA", type="primary", use_container_width=True):
            st.session_state["modo_software"] = "SisDEA"
            st.session_state["etapa"] = 2
            st.rerun()


# ==============================================================================
# ETAPA 2 — IMÓVEL AVALIANDO (RASCUNHO OU PREENCHIMENTO MANUAL)
# ==============================================================================
elif st.session_state["etapa"] == 2:
    mostrar_stepper(2)
    st.header(f"Etapa 2 — Dados do Imóvel Avaliando ({st.session_state['modo_software']})")
    st.write("Você quer **adicionar o Laudo Rascunho** para o robô ler automaticamente ou **preencher as variáveis manualmente**?")

    b1, b2 = st.columns(2)
    if b1.button(
        "📄 Adicionar Laudo Rascunho (PDF / Fotos)",
        type="primary" if st.session_state["modo_avaliando"] == "rascunho" else "secondary",
        use_container_width=True,
    ):
        st.session_state["modo_avaliando"] = "rascunho"
        st.rerun()

    if b2.button(
        "✏️ Preencher Variáveis Manualmente",
        type="primary" if st.session_state["modo_avaliando"] == "manual" else "secondary",
        use_container_width=True,
    ):
        st.session_state["modo_avaliando"] = "manual"
        st.rerun()

    st.divider()

    if st.session_state["modo_avaliando"] == "rascunho":
        st.subheader("📄 Leitura Automática do Laudo Rascunho")
        c_pdf, c_ft = st.columns(2)
        pdf_av = c_pdf.file_uploader("Suba o Laudo Rascunho (PDF)", type=["pdf"], key="wiz_pdf_av")
        fotos_av = c_ft.file_uploader(
            "Fotos do imóvel (opcional — ajuda a estimar Padrão 1-7 e Conservação 1-6)",
            type=["jpg", "jpeg", "png"],
            accept_multiple_files=True,
            key="wiz_ft_av",
        )
        if st.button("🤖 Ler Rascunho com Gemini", type="primary"):
            if not api_key:
                st.warning("Informe sua Chave API Gemini na barra lateral esquerda.")
            elif not pdf_av and not fotos_av:
                st.warning("Envie o PDF do laudo rascunho ou ao menos uma foto.")
            else:
                with st.spinner("Lendo laudo rascunho e extraindo características do imóvel..."):
                    ft_list = [(f.read(), f.type) for f in (fotos_av or [])]
                    dados_ia = extrair_imovel_de_pdf_e_fotos(
                        api_key=api_key,
                        pdf_bytes=pdf_av.read() if pdf_av else None,
                        fotos_bytes=ft_list,
                    )
                    st.session_state["dados_rascunho_ia"] = dados_ia or {}
                    meta = st.session_state["avaliando_meta"]
                    if isinstance(dados_ia, dict):
                        if dados_ia.get("cidade"):
                            meta["cidade"] = str(dados_ia["cidade"])
                        if dados_ia.get("bairro"):
                            meta["bairro"] = str(dados_ia["bairro"])
                        for k_ar in ("area_privativa", "area_total", "area_construida", "area"):
                            if dados_ia.get(k_ar):
                                try:
                                    meta["area_principal"] = float(str(dados_ia[k_ar]).replace(",", "."))
                                    break
                                except Exception:
                                    pass
                        tip_ia = str(dados_ia.get("tipologia", "")).lower()
                        if "apto" in tip_ia or "apart" in tip_ia:
                            meta["tipologia"] = "Apto"
                        elif "casa" in tip_ia:
                            meta["tipologia"] = "Casa"
                        elif "lote" in tip_ia or "terr" in tip_ia:
                            meta["tipologia"] = "Lote"
                        elif "comerc" in tip_ia or "sala" in tip_ia or "loja" in tip_ia:
                            meta["tipologia"] = "Comercial"
                st.success("Rascunho lido com sucesso! Confira os dados abaixo.")

        if st.session_state["dados_rascunho_ia"]:
            with st.expander("🔍 Ver todos os campos extraídos do rascunho pela IA", expanded=False):
                st.json(st.session_state["dados_rascunho_ia"])

    if st.session_state["modo_avaliando"] in ("rascunho", "manual"):
        st.subheader("📝 Identificação do Imóvel Avaliando")
        meta = st.session_state["avaliando_meta"]
        c1, c2, c3, c4 = st.columns(4)
        meta["cidade"] = c1.text_input("Cidade", value=meta["cidade"], placeholder="Ex.: Santana do Paraíso")
        meta["bairro"] = c2.text_input("Bairro", value=meta["bairro"], placeholder="Ex.: Cidade Nova")
        tipos = ["Casa", "Apto", "Lote", "Comercial"]
        idx_tip = tipos.index(meta["tipologia"]) if meta["tipologia"] in tipos else 0
        meta["tipologia"] = c3.selectbox("Tipologia", tipos, index=idx_tip)
        meta["area_principal"] = c4.number_input("Área Principal (m²)", min_value=1.0, value=float(meta["area_principal"]), step=1.0)

        c5, c6 = st.columns(2)
        meta["valor_compra_venda"] = c5.number_input("Valor Compra & Venda (R$ — opcional)", min_value=0.0, value=float(meta["valor_compra_venda"]), step=10000.0)
        meta["valor_financiado"] = c6.number_input("Valor Proposto a Financiar (R$ — opcional)", min_value=0.0, value=float(meta["valor_financiado"]), step=10000.0)
        meta["obs_equacao"] = st.text_input(
            "Observação adicional para a equação no laudo (opcional)",
            value=meta["obs_equacao"],
            placeholder="Ex.: Vaga apresentada em outro edifício não constante na matrícula, não sendo computada no cálculo.",
        )

    st.divider()
    nav1, nav2 = st.columns([1, 1])
    if nav1.button("⬅️ Voltar", use_container_width=True):
        st.session_state["etapa"] = 1
        st.rerun()
    if nav2.button(
        "Avançar para Base de Pesquisa ➡️",
        type="primary",
        use_container_width=True,
        disabled=(st.session_state["modo_avaliando"] is None),
    ):
        st.session_state["etapa"] = 3
        st.rerun()


# ==============================================================================
# ETAPA 3 — BASE DE PESQUISA (DADOS EXISTENTES + DRIVE + BUSCAR + COMPLETAR)
# ==============================================================================
elif st.session_state["etapa"] == 3:
    mostrar_stepper(3)
    meta = st.session_state["avaliando_meta"]
    st.header("Etapa 3 — Base de Dados da Pesquisa de Mercado")
    st.caption(
        f"Imóvel: **{meta['tipologia']}** em **{meta['bairro'] or 'Bairro não informado'} — {meta['cidade'] or 'Cidade não informada'}** | "
        f"Software: **{st.session_state['modo_software']}**"
    )

    # ------------------------------------------------------------------
    # BLOCO A: O QUE O AVALIADOR JÁ TEM (DRIVE + EXCEL + SISREN + PDFs)
    # ------------------------------------------------------------------
    st.subheader("1️⃣ Carregar dados que você já tem (ou buscar Planilha-Mãe no Drive)")
    fonte_tab1, fonte_tab2, fonte_tab3, fonte_tab4 = st.tabs([
        "☁️ Planilha-Mãe no Drive",
        "📤 Subir Excel (.xlsx)",
        "📋 Colar do SisReN (Ctrl+C)",
        "📂 Importar Laudos Prontos (PDF)",
    ])

    with fonte_tab1:
        service, err_drive = obter_servico_drive()
        if service is None:
            st.info(
                f"☁️ **Integração automática com Google Drive (pasta `{PASTA_DRIVE_PADRAO}`):** {err_drive}\n\n"
                "Enquanto não conecta o Drive nos Secrets, você pode usar normalmente as abas **Subir Excel (.xlsx)** ou **Colar do SisReN** ao lado."
            )
            with st.expander("Como ativar a pasta automática do Drive no AvaliaPro (1 vez só)"):
                st.markdown(
                    f"""
                    1. No GitHub, adicione `google-api-python-client` e `google-auth` no arquivo `requirements.txt`.
                    2. Crie uma **Conta de Serviço** no Google Cloud (API do Google Drive ativada), baixe o JSON e compartilhe uma pasta do seu Drive (ou deixe o robô criar `{PASTA_DRIVE_PADRAO}`) com o e-mail da conta de serviço.
                    3. Nos **Secrets** do Streamlit Cloud, cole o JSON dentro de `[GCP_SERVICE_ACCOUNT]`.
                    """
                )
        else:
            parent_drive_id = st.secrets.get("DRIVE_FOLDER_ID", None) if hasattr(st, "secrets") else None
            folder_id, criada_agora = drive_garantir_pasta(service, PASTA_DRIVE_PADRAO, parent_id=parent_drive_id)
            if criada_agora:
                st.success(f"Pasta **`{PASTA_DRIVE_PADRAO}`** criada automaticamente no Google Drive!")
            arquivos_drive = drive_listar_planilhas(service, folder_id)
            if not arquivos_drive:
                st.warning(f"A pasta `{PASTA_DRIVE_PADRAO}` ainda não tem nenhuma Planilha-Mãe salva. Suba um Excel na aba ao lado e salve no Drive no final.")
            else:
                # Tenta destacar automaticamente a planilha da mesma cidade
                cidade_busca = (meta["cidade"] or "").strip().lower()
                sugerido_idx = 0
                for i, arq in enumerate(arquivos_drive):
                    if cidade_busca and cidade_busca in arq["name"].lower():
                        sugerido_idx = i
                        break
                nomes_arq = [a["name"] for a in arquivos_drive]
                escolha_drive = st.selectbox("Planilhas-Mãe encontradas na pasta do Drive:", nomes_arq, index=sugerido_idx)
                if st.button("📥 Carregar Planilha-Mãe do Drive", type="primary"):
                    arq_sel = next(a for a in arquivos_drive if a["name"] == escolha_drive)
                    with st.spinner(f"Baixando {escolha_drive} do Google Drive..."):
                        buf_d = drive_baixar_bytes(service, arq_sel["id"])
                        df_d, _, aba_d = ler_planilha_mae(buf_d, sheet_name=meta["tipologia"])
                        st.session_state["df_pesquisa"] = df_d
                        st.session_state["origem_pesquisa"] = f"Google Drive ({escolha_drive} • aba {aba_d})"
                    st.success(f"Carregadas **{len(df_d)} amostras** de `{escolha_drive}`!")

    with fonte_tab2:
        arq_xlsx = st.file_uploader("Envie sua planilha Excel (.xlsx)", type=["xlsx"], key="wiz_up_xlsx")
        if arq_xlsx is not None:
            xls_tmp = pd.ExcelFile(arq_xlsx)
            aba_padrao = meta["tipologia"] if meta["tipologia"] in xls_tmp.sheet_names else xls_tmp.sheet_names[0]
            aba_esc = st.selectbox("Aba da planilha:", xls_tmp.sheet_names, index=xls_tmp.sheet_names.index(aba_padrao))
            if st.button("✅ Usar esta planilha Excel", type="primary"):
                df_x, _, _ = ler_planilha_mae(arq_xlsx, sheet_name=aba_esc)
                st.session_state["df_pesquisa"] = df_x
                st.session_state["origem_pesquisa"] = f"Excel ({arq_xlsx.name} • aba {aba_esc})"
                st.success(f"Base carregada: **{len(df_x)} amostras** válidas!")

    with fonte_tab3:
        st.caption("No SisReN, selecione a tabela inteira, dê Ctrl+C e cole aqui. O robô já pré-configura Endereço → Telefone → Variáveis → Valor Unitário.")
        texto_sisren = st.text_area("Cole aqui o bloco copiado do SisReN:", height=130, key="wiz_sisren_txt")
        if texto_sisren.strip():
            try:
                df_raw = pd.read_csv(io.StringIO(texto_sisren.strip()), sep="\t", header=None, dtype=str)
                col0_sample = df_raw.iloc[:5, 0].astype(str).str.replace("*", "", regex=False).str.strip()
                tem_col_dado = col0_sample.str.isdigit().mean() >= 0.8
                if tem_col_dado:
                    ignorar_desab = st.checkbox("Remover linhas desabilitadas (com '*' na coluna Dado)", value=True, key="wiz_ign_ast")
                    if ignorar_desab:
                        df_raw = df_raw[~df_raw.iloc[:, 0].astype(str).str.contains("\*", regex=True, na=False)].reset_index(drop=True)

                opcoes_padrao = [
                    "Dado (Ignorar)", "Endereço", "Complemento", "Bairro", "Informante", "Telefone",
                    "Área Total (m²)", "Área Privativa (m²)", "Área Terreno (m²)", "Dormitórios",
                    "Estado de Conservação", "Padrão de Acabamento", "Setor Urbano",
                    "Relação Terreno/Construção", "Renda Censitária (IBGE)", "PGV Prefeitura",
                    "Suítes", "Total Geral de Vagas", "Varanda", "Andar", "Elevador",
                    "Infra Lazer", "Idade Aparente", "Oferta/Transação",
                    "Valor Unitário (R$/m²)", "Outra / Ignorar",
                ]
                cols_texto = {"Dado (Ignorar)", "Endereço", "Complemento", "Bairro", "Informante", "Telefone", "Outra / Ignorar"}
                offset = 1 if tem_col_dado else 0
                nomes_cols = []
                cols_map_ui = st.columns(min(4, df_raw.shape[1]))
                for ci in range(df_raw.shape[1]):
                    if tem_col_dado and ci == 0:
                        default_name = "Dado (Ignorar)"
                    elif ci == df_raw.shape[1] - 1:
                        default_name = "Valor Unitário (R$/m²)"
                    elif ci - offset < 5:
                        default_name = COLUNAS_ID_SISREN[ci - offset]
                    else:
                        idx_var = 6 + (ci - offset - 5)
                        default_name = opcoes_padrao[idx_var] if idx_var < len(opcoes_padrao) - 2 else "Outra / Ignorar"
                    default_idx = opcoes_padrao.index(default_name)
                    amostra_v = str(df_raw.iloc[0, ci])[:20] if len(df_raw) > 0 else ""
                    escolha = cols_map_ui[ci % len(cols_map_ui)].selectbox(
                        f"Col {ci + 1} ({amostra_v})", opcoes_padrao, index=default_idx, key=f"wiz_sis_c_{ci}"
                    )
                    nomes_cols.append(escolha)

                df_raw.columns = nomes_cols
                cols_manter = [c for c in df_raw.columns if c not in ("Dado (Ignorar)", "Outra / Ignorar")]
                df_limpo = df_raw[cols_manter].copy()
                for c in df_limpo.columns:
                    if c not in cols_texto:
                        df_limpo[c] = _normalizar_num_ptbr(df_limpo[c])

                if st.button("✅ Carregar esta tabela do SisReN", type="primary"):
                    st.session_state["df_pesquisa"] = df_limpo
                    st.session_state["origem_pesquisa"] = "Colagem direta do SisReN"
                    st.success(f"Tabela higienizada carregada com **{len(df_limpo)} amostras**!")
            except Exception as exc:
                st.error(f"Não consegui ler o texto colado: {exc}")

    with fonte_tab4:
        pdfs_lote = st.file_uploader("Suba laudos prontos em PDF para montar/somar à base", type=["pdf"], accept_multiple_files=True, key="wiz_pdfs_lote")
        if st.button("🤖 Extrair Laudos PDF com Gemini"):
            if not api_key:
                st.warning("Informe sua Chave API Gemini na barra lateral.")
            elif not pdfs_lote:
                st.warning("Selecione ao menos um PDF.")
            else:
                registros = []
                prog = st.progress(0)
                for i_p, pdf_f in enumerate(pdfs_lote):
                    try:
                        d = extrair_imovel_de_pdf_e_fotos(api_key=api_key, pdf_bytes=pdf_f.read())
                        d["Informante"] = "Laudo Próprio"
                        registros.append(d)
                    except Exception as exc:
                        registros.append({"Observação": f"Erro em {pdf_f.name}: {exc}"})
                    prog.progress((i_p + 1) / len(pdfs_lote))
                df_lote = pd.DataFrame(registros)
                if st.session_state["df_pesquisa"] is not None:
                    st.session_state["df_pesquisa"] = pd.concat([st.session_state["df_pesquisa"], df_lote], ignore_index=True)
                else:
                    st.session_state["df_pesquisa"] = df_lote
                st.session_state["origem_pesquisa"] = "Laudos PDF extraídos"
                st.success(f"{len(df_lote)} laudo(s) adicionado(s) à base!")

    # ------------------------------------------------------------------
    # BLOCO B E C: BUSCAR NOVOS DADOS + TENTAR COMPLETAR DADOS EXISTENTES
    # ------------------------------------------------------------------
    st.divider()
    col_acao1, col_acao2 = st.columns(2)

    with col_acao1:
        with st.expander("🔎 Buscar novos dados (Anúncios Web + IA)", expanded=False):
            termo_q = f"{meta['tipologia']} à venda {meta['bairro']} {meta['cidade']}".strip()
            q_url = urllib.parse.quote_plus(termo_q)
            st.markdown(
                f"**Atalhos de busca rápida para `{termo_q}`:**  \n"
                f"[🔍 Google](https://www.google.com/search?q={q_url}) · "
                f"[🏠 ZAP Imóveis](https://www.google.com/search?q=site:zapimoveis.com.br+{q_url}) · "
                f"[🏡 VivaReal](https://www.google.com/search?q=site:vivareal.com.br+{q_url}) · "
                f"[🟠 OLX](https://www.google.com/search?q=site:olx.com.br+{q_url})"
            )
            txt_an = st.text_area("Cole o texto/link de um anúncio encontrado:", height=110, key="wiz_an_txt")
            fotos_an = st.file_uploader("Fotos do anúncio (opcional)", type=["jpg", "jpeg", "png"], accept_multiple_files=True, key="wiz_an_ft")
            if st.button("➕ Extrair e Somar Anúncio à Base"):
                if not api_key:
                    st.warning("Informe sua Chave API Gemini na barra lateral.")
                elif not txt_an.strip():
                    st.warning("Cole o texto do anúncio.")
                else:
                    with st.spinner("Validando rua e extraindo variáveis do anúncio..."):
                        ft_list = [(f.read(), f.type) for f in (fotos_an or [])]
                        dado = extrair_imovel_de_pdf_e_fotos(api_key=api_key, texto_extra=txt_an, fotos_bytes=ft_list)
                    if not dado.get("endereco"):
                        st.error("🚫 Trava de Endereço: nome da rua não encontrado no anúncio.")
                    else:
                        nova_linha = pd.DataFrame([dado])
                        if st.session_state["df_pesquisa"] is not None:
                            st.session_state["df_pesquisa"] = pd.concat([st.session_state["df_pesquisa"], nova_linha], ignore_index=True)
                        else:
                            st.session_state["df_pesquisa"] = nova_linha
                        st.success("✅ Nova amostra adicionada à base de pesquisa!")

    with col_acao2:
        with st.expander("🧩 Tentar completar dados existentes (KML IBGE, PGV, Polo)", expanded=False):
            if st.session_state["df_pesquisa"] is None:
                st.info("Carregue uma base acima primeiro para completar os dados faltantes.")
            else:
                df_atual = st.session_state["df_pesquisa"]
                faltantes = df_atual.isna().sum()
                faltantes = faltantes[faltantes > 0]
                if len(faltantes) > 0:
                    st.warning("Colunas com células em branco: " + ", ".join([f"**{k}** ({v})" for k, v in faltantes.items()]))
                else:
                    st.success("Nenhuma célula vazia detectada na base atual.")

                arq_kml = st.file_uploader("KML do IBGE da cidade (.kml — opcional)", type=["kml"], key="wiz_kml")
                arq_pgv = st.file_uploader("Planilha PGV Municipal (.xlsx — opcional)", type=["xlsx"], key="wiz_pgv")
                cp1, cp2 = st.columns(2)
                polo_lat = cp1.number_input("Latitude Polo (opcional)", value=-19.932000, format="%.6f", key="wiz_plat")
                polo_lon = cp2.number_input("Longitude Polo (opcional)", value=-43.938000, format="%.6f", key="wiz_plon")

                if st.button("⚡ Enriquecer Base Agora"):
                    df_e = df_atual.copy()
                    setores = None
                    if arq_kml:
                        setores, fmt = carregar_kml_ibge(arq_kml)
                        st.caption(f"KML carregado: {len(setores)} setores ({fmt}).")
                    df_pgv = carregar_pgv_rio(arq_pgv) if arq_pgv else None

                    col_lat = next((c for c in df_e.columns if "LATITUDE" in c.upper()), None)
                    col_lon = next((c for c in df_e.columns if "LONGITUDE" in c.upper()), None)
                    col_end = next((c for c in df_e.columns if "ENDERE" in c.upper()), None)
                    col_bai = next((c for c in df_e.columns if c.upper() == "BAIRRO"), None)

                    rendas, pgvs, dists = [], [], []
                    for _, row in df_e.iterrows():
                        lat = pd.to_numeric(row[col_lat], errors="coerce") if col_lat else np.nan
                        lon = pd.to_numeric(row[col_lon], errors="coerce") if col_lon else np.nan
                        if setores and pd.notna(lat) and pd.notna(lon):
                            s_hit = consultar_ponto_kml(float(lat), float(lon), setores)
                            rendas.append(s_hit["renda_media"] if s_hit else None)
                        else:
                            rendas.append(None)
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
                        df_e["Renda Censitária (IBGE)"] = rendas
                    if df_pgv is not None:
                        df_e["PGV Prefeitura"] = pgvs
                    if col_lat and col_lon:
                        df_e["Distância ao Polo (m)"] = dists

                    st.session_state["df_pesquisa"] = df_e
                    st.success("Base enriquecida automaticamente!")
                    st.rerun()

    # ------------------------------------------------------------------
    # PRÉVIA EDITÁVEL DA BASE ATUAL
    # ------------------------------------------------------------------
    if st.session_state["df_pesquisa"] is not None:
        st.divider()
        st.subheader(f"📋 Base Ativa ({len(st.session_state['df_pesquisa'])} amostras) — {st.session_state['origem_pesquisa']}")
        st.caption("Você pode editar ou completar qualquer célula diretamente na tabela abaixo antes de avançar.")
        df_editado = st.data_editor(
            st.session_state["df_pesquisa"],
            num_rows="dynamic",
            use_container_width=True,
            key="wiz_editor_base",
        )
        st.session_state["df_pesquisa"] = df_editado

    st.divider()
    nav1, nav2 = st.columns([1, 1])
    if nav1.button("⬅️ Voltar", use_container_width=True):
        st.session_state["etapa"] = 2
        st.rerun()
    if nav2.button(
        "Avançar para Escolha das Variáveis ➡️",
        type="primary",
        use_container_width=True,
        disabled=(st.session_state["df_pesquisa"] is None or len(st.session_state["df_pesquisa"]) == 0),
    ):
        st.session_state["etapa"] = 4
        st.rerun()


# ==============================================================================
# ETAPA 4 — ESCOLHA DAS VARIÁVEIS E CONFERÊNCIA DO AVALIANDO
# ==============================================================================
elif st.session_state["etapa"] == 4:
    mostrar_stepper(4)
    meta = st.session_state["avaliando_meta"]
    df_base = st.session_state["df_pesquisa"].copy()

    st.header("Etapa 4 — Escolha as Variáveis do Modelo")

    col_vu = next((c for c in df_base.columns if "VALOR UNIT" in c.upper()), None)
    if not col_vu:
        st.error("Não encontrei uma coluna de **Valor Unitário** na sua base. Volte na Etapa 3 e verifique o nome da coluna.")
        if st.button("⬅️ Voltar para Base de Pesquisa"):
            st.session_state["etapa"] = 3
            st.rerun()
    else:
        # Filtro opcional de bairros
        col_bairro = next((c for c in df_base.columns if c.upper() == "BAIRRO"), None)
        df_trab = df_base.copy()
        if col_bairro:
            bairros_disp = sorted(df_base[col_bairro].dropna().astype(str).unique().tolist())
            bairros_sel = st.multiselect(
                "Filtrar Bairros da Pesquisa (deixe vazio para usar todos):",
                options=bairros_disp,
                default=[],
            )
            if bairros_sel:
                df_trab = df_base[df_base[col_bairro].astype(str).isin(bairros_sel)].copy()

        # Colunas numéricas candidatas
        vars_candidatas = []
        for c in df_trab.columns:
            if any(k in c.upper() for k in IGNORA_COLUNAS_VAR):
                continue
            s_num = _normalizar_num_ptbr(df_trab[c])
            if s_num.notna().sum() >= 3 and s_num.nunique() >= 2:
                df_trab[c] = s_num
                vars_candidatas.append(c)
        df_trab[col_vu] = _normalizar_num_ptbr(df_trab[col_vu])

        default_vars = [v for v in st.session_state["vars_selecionadas"] if v in vars_candidatas]
        if not default_vars:
            default_vars = vars_candidatas[: min(3, len(vars_candidatas))]

        vars_sel = st.multiselect(
            "Selecione as variáveis independentes que você quer usar no cálculo:",
            options=vars_candidatas,
            default=default_vars,
        )
        st.session_state["vars_selecionadas"] = vars_sel

        # Termômetro de Micronumerosidade ao vivo
        if vars_sel:
            n_comp = int(df_trab[vars_sel + [col_vu]].dropna().shape[0])
            n_min = 3 * (len(vars_sel) + 1)
            if n_comp >= n_min:
                st.success(f"✅ **Micronumerosidade OK:** {n_comp} amostras completas para {len(vars_sel)} variável(is) (mínimo NBR: {n_min}).")
            else:
                st.error(f"🚫 **Atenção à Micronumerosidade:** {n_comp} amostras completas para {len(vars_sel)} variáveis (mínimo NBR: {n_min}). Reduza variáveis ou complete dados na Etapa 3.")

        # Valores do Avaliando para cada variável escolhida
        st.subheader("🎯 Valores do Imóvel Avaliando nas Variáveis Escolhidas")
        st.caption("Se você subiu o Laudo Rascunho na Etapa 2, os valores encontrados já vêm pré-preenchidos. Confira ou ajuste:")
        av_valores = {"AREA_PRINCIPAL": float(meta["area_principal"])}
        if vars_sel:
            cols_av = st.columns(min(4, len(vars_sel)))
            for idx_v, v in enumerate(vars_sel):
                val_sug = sugerir_valor_avaliando_por_coluna(v, df_trab, st.session_state["dados_rascunho_ia"])
                av_valores[v] = cols_av[idx_v % len(cols_av)].number_input(
                    f"{v}",
                    value=float(val_sug),
                    key=f"wiz_av_{v}",
                )

        st.divider()
        nav1, nav2 = st.columns([1, 2])
        if nav1.button("⬅️ Voltar", use_container_width=True):
            st.session_state["etapa"] = 3
            st.rerun()
        if nav2.button("🚀 RODAR CÁLCULO CIENTÍFICO (NBR 14.653-2)", type="primary", use_container_width=True):
            if not vars_sel:
                st.error("Selecione ao menos 1 variável independente.")
            else:
                with st.spinner("Testando transformações, AICc, FIV, Shapiro-Wilk, Breusch-Pagan, Cook e Moran's I..."):
                    res = rodar_simulacao_cientifica(
                        df_base=df_trab,
                        vars_x=vars_sel,
                        col_y=col_vu,
                        avaliando=av_valores,
                        modo=st.session_state["modo_software"],
                    )
                st.session_state["ultimo_resultado"] = res
                st.session_state["ultimo_col_y"] = col_vu
                st.session_state["ultimo_df_trab"] = df_trab.copy()
                st.session_state["av_valores_vars"] = dict(av_valores)
                st.session_state["etapa"] = 5
                st.rerun()


# ==============================================================================
# ETAPA 5 — RESULTADO FINAL, EQUAÇÃO PRONTA E ENTREGA
# ==============================================================================
elif st.session_state["etapa"] == 5:
    mostrar_stepper(5)
    res = st.session_state["ultimo_resultado"]
    meta = st.session_state["avaliando_meta"]
    modo_sw = st.session_state["modo_software"]

    st.header(f"Etapa 5 — Resultado do Cálculo ({modo_sw})")

    if not res or not res.get("sucesso"):
        if res and res.get("erro") == "MICRONUMEROSIDADE":
            m = res["micro"]
            st.error(
                f"🚫 **Gatilho de Micronumerosidade (NBR 14.653-2):** "
                f"Restaram apenas **n = {m['n_valido']}** amostras completas para **k = {m['k']}** variáveis "
                f"(mínimo normativo: **3×(k+1) = {m['n_min_g1']}**)."
            )
            if m.get("var_gargalo"):
                st.warning(f"💡 **Variável gargalo:** `{m['var_gargalo']}` tem células em branco. Volte na Etapa 4 para desativá-la ou na Etapa 3 para completar.")
        else:
            st.error("Não foi possível ajustar um modelo estatístico válido com esta combinação de variáveis.")
        if st.button("⬅️ Voltar e Ajustar Variáveis", type="primary"):
            st.session_state["etapa"] = 4
            st.rerun()
    else:
        venc = res["vencedor"]
        diag = res["diagnosticos"]
        av_p = res["avaliando_pred"]

        if res.get("nota_interacao"):
            st.info(res["nota_interacao"])

        # KPIs
        k1, k2, k3, k4, k5 = st.columns(5)
        k1.metric("R² (Modelo)", f"{venc['r2']:.4f}", f"Orig: {venc['r2_orig']:.4f}")
        k2.metric("AICc (Akaike)", f"{venc['aicc']:.2f}", f"R² aj: {venc['r2_adj']:.4f}")
        k3.metric("Sig. Máxima", f"{venc['max_sig_pct']:.2f}%", diag["g_reg"])
        k4.metric("FIV Máximo", f"{diag['max_vif']:.2f}", "OK < 5" if diag["max_vif"] < 5 else "Atenção")
        k5.metric("Amostra (n)", f"{res['micro']['n_valido']}", diag["g_dados"])

        if av_p:
            st.subheader("🎯 Valor Estimado para o Avaliando")
            a1, a2, a3, a4 = st.columns(4)
            a1.metric("Valor Unitário (Mediana)", f"R$ {av_p['vu_mediana']:,.2f}/m²")
            a2.metric("Valor Total (Mediana)", f"R$ {av_p['valor_total_mediana']:,.2f}" if av_p["valor_total_mediana"] else "—")
            a3.metric("Amplitude IC 80%", f"{av_p['amplitude_ic80_pct']:.2f}%", av_p["grau_precisao"])
            a4.metric("Campo de Arbítrio (±15%)", f"R$ {av_p['arbitrio_inf']:,.0f} – {av_p['arbitrio_sup']:,.0f}")

            v_cv = float(meta.get("valor_compra_venda", 0.0))
            if v_cv > 0 and av_p["valor_total_mediana"]:
                desvio_pct = ((v_cv - av_p["valor_total_mediana"]) / av_p["valor_total_mediana"]) * 100.0
                if abs(desvio_pct) <= 15:
                    st.success(f"✅ **Aderência Compra & Venda:** Dentro da faixa ({desvio_pct:+.1f}% vs. modelo).")
                elif abs(desvio_pct) <= 25:
                    st.warning(f"⚠️ **Aderência Compra & Venda:** Levemente fora ({desvio_pct:+.1f}% vs. modelo).")
                else:
                    st.error(f"🚨 **Aderência Compra & Venda:** Fora da faixa ({desvio_pct:+.1f}% vs. modelo).")

            if av_p["extrapolacoes"]:
                st.warning("⚠️ **Alerta de Extrapolação:** " + " | ".join(av_p["extrapolacoes"]))

        # Equação Pronta para Laudo CAIXA / Emergência
        eq_laudo = gerar_equacao_laudo_caixa(
            venc=venc,
            vars_ativas=res["vars_ativas"],
            av_valores=st.session_state["av_valores_vars"],
            obs_extra=meta.get("obs_equacao", ""),
        )
        st.subheader("📋 Equação Pronta para Colar no Laudo (Padrão CAIXA / SisReN)")
        st.text_area("Copie e cole direto no laudo:", value=eq_laudo, height=115, key="wiz_eq_final")

        # Tabela de coeficientes
        with st.expander("📐 Ver Tabela de Coeficientes, Transformações e Semáforo Econométrico", expanded=True):
            eq_rows = [
                {
                    "Variável": v,
                    "Transformação": venc["transf_x"][v],
                    "Coeficiente (β)": round(float(venc["model"].params[v]), 6),
                    "Significância (%)": round(venc["pvals_pct"][v], 2),
                    "FIV / VIF": venc["vifs"][v],
                }
                for v in res["vars_ativas"]
            ]
            st.dataframe(pd.DataFrame(eq_rows), use_container_width=True, hide_index=True)
            st.caption(f"Variável Dependente: **{venc['transf_y']}** | Intercepto (β₀): **{float(venc['model'].params['const']):.6f}**")

            s1, s2, s3, s4 = st.columns(4)
            s1.metric("Shapiro-Wilk", f"p = {diag['shapiro_p']}", "OK" if (diag["shapiro_p"] or 0) > 0.05 else "Atenção")
            s2.metric("Breusch-Pagan", f"p = {diag['bp_p']}", "OK" if (diag["bp_p"] or 1) > 0.05 else "Atenção")
            s3.metric("Durbin-Watson", f"{diag['durbin_watson']}", "OK" if 1.5 <= diag["durbin_watson"] <= 2.5 else "Verificar")
            if diag.get("moran"):
                s4.metric("Moran's I", f"I = {diag['moran']['I']}", f"p = {diag['moran']['p_value']}")
            else:
                s4.metric("Moran's I", "N/D", "Sem Lat/Lon")

        # Gráficos
        g1, g2 = st.columns(2)
        with g1:
            fig1, ax1 = plt.subplots(figsize=(5.5, 3.4))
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
            fig2, ax2 = plt.subplots(figsize=(5.5, 3.4))
            x_idx = np.arange(1, len(diag["resid_stud"]) + 1)
            ax2.scatter(x_idx, diag["resid_stud"], alpha=0.85, color="#2E5B4E")
            ax2.axhline(2.0, color="#B91C1C", linestyle="--", linewidth=1)
            ax2.axhline(-2.0, color="#B91C1C", linestyle="--", linewidth=1)
            ax2.axhline(0.0, color="#64748B", linewidth=0.8)
            ax2.set_title("Resíduos Studentizados (±2σ)")
            ax2.set_xlabel("Amostra")
            ax2.set_ylabel("Resíduo")
            ax2.grid(alpha=0.25)
            st.pyplot(fig2)
            plt.close(fig2)

        with st.expander("🎓 Defesa Técnica e Acadêmica (Pronta para o Laudo CAIXA)", expanded=False):
            st.text_area("Justificativa metodológica:", value=res["defesa_texto"], height=240, key="wiz_defesa")

        # Downloads e Salvamento no Drive
        st.divider()
        st.subheader("⬇️ Exportar e Salvar")
        c_e1, c_e2, c_e3 = st.columns(3)

        xlsx_sisren = gerar_excel_padrao_sisren(
            st.session_state["ultimo_df_trab"],
            res["vars_ativas"],
            st.session_state["ultimo_col_y"],
        )
        c_e1.download_button(
            "⬇️ Baixar Padrão SisReN (.xlsx)",
            data=xlsx_sisren,
            file_name=f"Padrao_SisReN_{meta['cidade'] or 'Modelo'}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True,
        )

        xlsx_comp = exportar_planilha_vencedora(res, st.session_state["ultimo_col_y"])
        c_e2.download_button(
            f"⬇️ Baixar Cálculo Completo ({modo_sw})",
            data=xlsx_comp,
            file_name=f"Calculo_Vencedor_{modo_sw}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

        service_save, _ = obter_servico_drive()
        if service_save is not None:
            nome_padrao_mae = f"Planilha_Mae_{(meta['cidade'] or 'Base').replace(' ', '_')}_{meta['tipologia']}.xlsx"
            if c_e3.button("☁️ Salvar Planilha-Mãe no Drive", use_container_width=True):
                parent_id = st.secrets.get("DRIVE_FOLDER_ID", None) if hasattr(st, "secrets") else None
                fid_pasta, _ = drive_garantir_pasta(service_save, PASTA_DRIVE_PADRAO, parent_id=parent_id)
                _, acao = drive_salvar_planilha(service_save, fid_pasta, nome_padrao_mae, st.session_state["df_pesquisa"])
                st.success(f"Planilha `{nome_padrao_mae}` {acao} na pasta `{PASTA_DRIVE_PADRAO}` do Drive!")
        else:
            buf_mae = io.BytesIO()
            st.session_state["df_pesquisa"].to_excel(buf_mae, index=False)
            c_e3.download_button(
                "💾 Baixar Planilha-Mãe Atualizada (.xlsx)",
                data=buf_mae.getvalue(),
                file_name=f"Planilha_Mae_{(meta['cidade'] or 'Base').replace(' ', '_')}_{meta['tipologia']}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )

        st.divider()
        b_voltar, b_novo = st.columns(2)
        if b_voltar.button("⬅️ Testar Outras Variáveis", use_container_width=True):
            st.session_state["etapa"] = 4
            st.rerun()
        if b_novo.button("➕ Iniciar Novo Cálculo", type="primary", use_container_width=True):
            resetar_novo_calculo()
            st.rerun()
